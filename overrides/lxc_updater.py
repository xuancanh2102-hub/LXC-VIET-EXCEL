"""Secure, opt-in in-app updater for LXC VIET EXCEL."""
from __future__ import annotations
import hashlib, json, os, re, tempfile, urllib.request, urllib.error
from pathlib import Path

REPOSITORY = "xuancanh2102-hub/LXC-VIET-EXCEL"
LATEST_RELEASE_API = f"https://api.github.com/repos/{REPOSITORY}/releases/latest"
INSTALLER_ASSET = "LXC_VIET_EXCEL_Complete_Setup_x64.exe"
MAX_DOWNLOAD_BYTES = 1024 * 1024 * 1024

def version_key(value: str) -> tuple[int, ...]:
    match = re.fullmatch(r"v?(\d+(?:\.\d+){1,3})", str(value).strip(), re.I)
    if not match:
        raise ValueError(f"Unsupported LXC version: {value!r}")
    return tuple(int(part) for part in match.group(1).split("."))

def get_latest_release(current_version: str, opener=None) -> dict | None:
    current = version_key(current_version)
    request = urllib.request.Request(LATEST_RELEASE_API, headers={
        "Accept": "application/vnd.github+json", "User-Agent": "LXC-VIET-EXCEL-Updater",
        "X-GitHub-Api-Version": "2022-11-28"})
    try:
        with (opener or urllib.request.urlopen)(request, timeout=20) as response:
            payload = json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        # A repository with no published stable Release returns 404 here.
        # Treat it as "no update published", not as a network failure.
        if exc.code == 404:
            return None
        raise
    if payload.get("draft") or payload.get("prerelease"):
        return None
    tag = payload.get("tag_name", "")
    if version_key(tag) <= current:
        return None
    asset = next((item for item in payload.get("assets", [])
                  if item.get("name") == INSTALLER_ASSET), None)
    if not asset:
        raise RuntimeError("Bản phát hành mới chưa có bộ cài LXC chuẩn.")
    digest = str(asset.get("digest") or "").lower()
    if not re.fullmatch(r"sha256:[0-9a-f]{64}", digest):
        raise RuntimeError("GitHub chưa cung cấp SHA-256 cho bộ cài; đã chặn cập nhật để bảo vệ máy tính.")
    url = asset.get("browser_download_url", "")
    if not (url.startswith("https://github.com/") or url.startswith("https://objects.githubusercontent.com/")):
        raise RuntimeError("Địa chỉ tải bộ cài không hợp lệ.")
    return {"version": tag.lstrip("v"), "name": payload.get("name") or f"LXC VIET EXCEL {tag}",
            "body": payload.get("body") or "", "url": url,
            "sha256": digest.split(":", 1)[1], "size": int(asset.get("size") or 0)}

def download_release(release: dict, destination_dir, opener=None, progress=None) -> Path:
    expected = str(release.get("sha256", "")).lower()
    if not re.fullmatch(r"[0-9a-f]{64}", expected):
        raise ValueError("Release SHA-256 is missing or malformed.")
    url = str(release.get("url", ""))
    if not (url.startswith("https://github.com/") or url.startswith("https://objects.githubusercontent.com/")):
        raise ValueError("Installer URL must use an approved HTTPS GitHub host.")
    folder = Path(destination_dir)
    folder.mkdir(parents=True, exist_ok=True)
    final_path = folder / f"LXC-VIET-EXCEL-Setup-{release['version']}.exe"
    fd, temp_name = tempfile.mkstemp(prefix="lxc-update-", suffix=".part", dir=str(folder))
    os.close(fd)
    digest, received = hashlib.sha256(), 0
    try:
        request = urllib.request.Request(url, headers={"User-Agent": "LXC-VIET-EXCEL-Updater"})
        with (opener or urllib.request.urlopen)(request, timeout=60) as response, open(temp_name, "wb") as output:
            while True:
                chunk = response.read(1024 * 1024)
                if not chunk: break
                received += len(chunk)
                if received > MAX_DOWNLOAD_BYTES:
                    raise RuntimeError("Bộ cài vượt quá giới hạn kích thước an toàn.")
                output.write(chunk); digest.update(chunk)
                if progress: progress(received, int(release.get("size") or 0))
        if received == 0 or digest.hexdigest() != expected:
            raise RuntimeError("SHA-256 bộ cài không khớp; tệp tải xuống đã bị từ chối.")
        os.replace(temp_name, final_path)
        return final_path
    except Exception:
        try: os.unlink(temp_name)
        except OSError: pass
        raise

def backup_installation(install_dir, backup_root, keep=2) -> Path:
    """Snapshot installed program files before an in-place upgrade.

    User workbooks are stored outside the application directory and are never
    moved or rewritten by this function.
    """
    import datetime, shutil
    source = Path(install_dir).resolve()
    root = Path(backup_root).resolve()
    if not source.is_dir():
        raise FileNotFoundError(f"Installed application folder not found: {source}")
    if root == source or source in root.parents:
        raise ValueError("Backup folder must be outside the application folder.")
    root.mkdir(parents=True, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    destination = root / f"before-update-{stamp}"
    def ignore(folder, names):
        ignored = {n for n in names if n in {"__pycache__", "Updates", "Temp"} or n.endswith((".log", ".tmp"))}
        return ignored
    shutil.copytree(source, destination, ignore=ignore)
    manifest = {"source": str(source), "backup": str(destination),
                "created": stamp, "purpose": "pre-update application rollback"}
    (destination / "lxc-backup-manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    backups = sorted(root.glob("before-update-*"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in backups[max(1, int(keep)):]:
        shutil.rmtree(old, ignore_errors=True)
    return destination

