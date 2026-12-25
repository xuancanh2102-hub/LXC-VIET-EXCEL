"""Patch app.py with robust CSV encoding and delimiter handling."""
from pathlib import Path

p = Path("app.py")
source = p.read_text(encoding="utf-8")

marker = 'if __name__ == "__main__":'
compact_marker = "if __name__=='__main__':"
patch = r'''
# LXC CSV compatibility: normalize UTF encodings and common separators.
def _lxc_csv_decode(raw):
    """Decode common Excel CSV encodings, checking longer BOMs first."""
    if raw.startswith((b"\x00\x00\xfe\xff", b"\xff\xfe\x00\x00")):
        return raw.decode("utf-32")
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig")
    for encoding in ("utf-8", "cp1258", "cp1252"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


def _lxc_csv_parse(raw):
    """Return (rows, detected_encoding, detected_delimiter) without losing quoted newlines."""
    import csv
    import io
    import unicodedata
    text = unicodedata.normalize("NFC", _lxc_csv_decode(raw))
    delimiter = _lxc_csv_delimiter(text)
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter))
    return rows, ("utf-32" if raw.startswith((b"\x00\x00\xfe\xff", b"\xff\xfe\x00\x00")) else
                  "utf-16" if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else
                  "utf-8-sig" if raw.startswith(b"\xef\xbb\xbf") else "auto"), delimiter


def _lxc_csv_delimiter(text):
    import csv
    import io
    try:
        return csv.Sniffer().sniff(text[:65536], delimiters=",;\\t|").delimiter
    except csv.Error:
        scores = {}
        for delimiter in (",", ";", "\\t", "|"):
            try:
                rows = list(csv.reader(io.StringIO(text[:65536]), delimiter=delimiter))
                widths = [len(row) for row in rows[:30]]
                multi = [width for width in widths if width > 1]
                scores[delimiter] = (len(multi), len(set(multi)) == 1, max(multi or [0]))
            except csv.Error:
                scores[delimiter] = (0, False, 0)
        return max(scores, key=lambda key: scores[key])


_lxc_original_open_file = SpreadsheetApp.open_file


def _lxc_open_file_csv_compatible(self, *args, **kwargs):
    import csv
    import os
    import tempfile
    from pathlib import Path
    supplied = args[0] if args else kwargs.get("path", kwargs.get("file_path"))
    if supplied is None:
        return _lxc_original_open_file(self, *args, **kwargs)
    source_path = Path(supplied)
    if source_path.suffix.lower() != ".csv" or not source_path.is_file():
        return _lxc_original_open_file(self, *args, **kwargs)
    rows, _encoding, _delimiter = _lxc_csv_parse(source_path.read_bytes())
    fd, normalized_path = tempfile.mkstemp(prefix="lxc_csv_", suffix=".csv")
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as stream:
            csv.writer(stream, delimiter=",", lineterminator="\\n").writerows(rows)
        call_args = (normalized_path,) + tuple(args[1:]) if args else ()
        call_kwargs = dict(kwargs)
        if not args:
            if "path" in call_kwargs:
                call_kwargs["path"] = normalized_path
            elif "file_path" in call_kwargs:
                call_kwargs["file_path"] = normalized_path
            else:
                call_args = (normalized_path,)
        result = _lxc_original_open_file(self, *call_args, **call_kwargs)
        if hasattr(self, "path"):
            self.path = str(source_path)
        return result
    finally:
        try:
            os.remove(normalized_path)
        except OSError:
            pass


SpreadsheetApp.open_file = _lxc_open_file_csv_compatible
'''
patch = patch.replace("\\\\", "\\")
if "_lxc_open_file_csv_compatible" not in source:
    insertion = source.find(marker)
    if insertion < 0:
        insertion = source.find(compact_marker)
    if insertion < 0:
        source += "\n" + patch
    else:
        source = source[:insertion] + patch + "\n" + source[insertion:]
    p.write_text(source, encoding="utf-8")
    print("LXC CSV compatibility patch applied")
else:
    print("LXC CSV compatibility patch already present")
