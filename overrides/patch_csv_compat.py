"""CSV compatibility adapter for the embedded LXC spreadsheet application.

Normalizes delimited text input before delegating to the existing workbook loader.
Supports UTF-8 (with/without BOM), UTF-16 BOM, Windows-1258, Windows-1252,
and common comma/semicolon/tab/pipe separators without changing the original file.
"""
import csv
import io
import os
import tempfile
from pathlib import Path

import app


def _decode_csv_bytes(raw):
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


def _detect_delimiter(text):
    sample = text[:65536]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        return dialect.delimiter
    except csv.Error:
        # Deterministic fallback: select the separator with the most
        # consistent multi-column rows; never split on punctuation inside quotes.
        scores = {}
        for delimiter in (",", ";", "\t", "|"):
            try:
                rows = list(csv.reader(io.StringIO(sample), delimiter=delimiter))
                widths = [len(row) for row in rows[:30]]
                multi = [w for w in widths if w > 1]
                scores[delimiter] = (len(multi), len(set(multi)) == 1, max(multi or [0]))
            except csv.Error:
                scores[delimiter] = (0, False, 0)
        return max(scores, key=lambda d: scores[d])


_original_open_file = app.SpreadsheetApp.open_file


def _open_file_csv_compatible(self, *args, **kwargs):
    supplied = args[0] if args else kwargs.get("path", kwargs.get("file_path"))
    if supplied is None:
        return _original_open_file(self, *args, **kwargs)
    source = Path(supplied)
    if source.suffix.lower() != ".csv" or not source.is_file():
        return _original_open_file(self, *args, **kwargs)

    raw = source.read_bytes()
    text = _decode_csv_bytes(raw)
    delimiter = _detect_delimiter(text)
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter))
    fd, normalized_name = tempfile.mkstemp(prefix="lxc_csv_", suffix=".csv")
    try:
        with os.fdopen(fd, "w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=",", lineterminator="\n")
            writer.writerows(rows)
        new_args = (normalized_name,) + tuple(args[1:]) if args else args
        new_kwargs = dict(kwargs)
        if not args:
            if "path" in new_kwargs:
                new_kwargs["path"] = normalized_name
            elif "file_path" in new_kwargs:
                new_kwargs["file_path"] = normalized_name
            else:
                new_args = (normalized_name,)
        result = _original_open_file(self, *new_args, **new_kwargs)
        # Keep the user's actual path; the normalized temporary copy is internal.
        if hasattr(self, "path"):
            self.path = str(source)
        return result
    finally:
        try:
            os.remove(normalized_name)
        except OSError:
            pass


app.SpreadsheetApp.open_file = _open_file_csv_compatible
print("LXC CSV encoding and delimiter compatibility adapter applied")
