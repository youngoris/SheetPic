"""In-app 1-click updater with proxy fallback, SHA256 verification, and atomic self-replace."""
from dataclasses import dataclass
import hashlib
import json
import os
import platform
import re
import shutil
import stat
import subprocess
import sys
import tempfile
import urllib.request

from .lazy import requests
from .version import APP_VERSION, GITHUB_URL, is_newer_version

GITHUB_API_LATEST_URL = "https://api.github.com/repos/youngoris/SheetPic/releases/latest"
RAW_VERSION_URL = "https://raw.githubusercontent.com/youngoris/SheetPic/main/sheetpic.py"
GITHUB_PROXIES = (
    "https://ghfast.top/",
    "https://gh-proxy.com/",
)
RELEASES_LATEST_URL = GITHUB_URL + "/releases/latest"
CHECKSUM_ASSET_NAME = "SHA256SUMS.txt"
DEFAULT_UA = "SheetPic-Updater"


class UpdateError(Exception):
    """Raised when checking, downloading, verifying, or applying an update fails."""


@dataclass
class UpdateInfo:
    version: str
    tag: str
    release_url: str
    asset_name: str = ""
    asset_url: str = ""
    checksum_url: str = ""
    release_notes: str = ""
    prefer_proxy: bool = False


@dataclass
class InstallTarget:
    kind: str  # "macos_app" | "windows_exe" | "source" | "readonly"
    target_path: str = ""
    can_replace: bool = False


def expected_asset_name(system=None):
    sys_name = system or platform.system()
    if sys_name == "Darwin":
        return "SheetPic-macOS-ARM64.dmg"
    if sys_name == "Windows":
        return "SheetPic-Windows-x64.exe"
    return None


def build_release_download_url(tag, filename):
    clean_tag = tag if str(tag).startswith("v") else f"v{tag}"
    return f"{GITHUB_URL}/releases/download/{clean_tag}/{filename}"


def candidate_download_urls(direct_url, prefer_proxy=False):
    """Return ordered list of direct + mirror URLs for resilient downloads."""
    if not direct_url:
        return []
    proxies = [proxy + direct_url for proxy in GITHUB_PROXIES]
    if prefer_proxy:
        return proxies + [direct_url]
    return [direct_url] + proxies


def _fetch_text(url, timeout=6):
    req = urllib.request.Request(url, headers={"User-Agent": DEFAULT_UA})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read().decode("utf-8", errors="ignore")


def check_for_update(current_version=APP_VERSION, system=None, timeout=6, fetch_text_fn=None):
    """Check GitHub Releases (with China proxy fallback) for a newer release.

    Returns `UpdateInfo` if a newer version is available, `None` if already up to date,
    or raises `UpdateError` if all sources fail.
    """
    fetcher = fetch_text_fn or _fetch_text
    asset_name = expected_asset_name(system)
    remote_ver = None
    tag = None
    release_url = RELEASES_LATEST_URL
    asset_url = ""
    checksum_url = ""
    release_notes = ""
    prefer_proxy = False

    # Source 1: GitHub Releases API (returns exact asset download URLs + notes)
    try:
        text = fetcher(GITHUB_API_LATEST_URL, timeout)
        data = json.loads(text)
        raw_tag = str(data.get("tag_name", "")).strip()
        ver = raw_tag.lstrip("vV").strip()
        if ver:
            remote_ver = ver
            tag = raw_tag if raw_tag.startswith(("v", "V")) else f"v{ver}"
            release_url = data.get("html_url") or RELEASES_LATEST_URL
            release_notes = (data.get("body") or "").strip()
            for asset in data.get("assets") or []:
                name = asset.get("name", "")
                dl = asset.get("browser_download_url", "")
                if asset_name and name == asset_name and dl:
                    asset_url = dl
                elif name == CHECKSUM_ASSET_NAME and dl:
                    checksum_url = dl
    except Exception:
        pass

    # Source 2: Raw version file via domestic mirror proxy (fallback when GitHub API is unreachable)
    if remote_ver is None:
        for proxy in GITHUB_PROXIES:
            try:
                text = fetcher(proxy + RAW_VERSION_URL, max(timeout, 8))
                m = re.search(r'APP_VERSION\s*=\s*"([^"]+)"', text)
                if m:
                    remote_ver = m.group(1).strip()
                    tag = f"v{remote_ver}"
                    prefer_proxy = True
                    break
            except Exception:
                continue

    if remote_ver is None:
        raise UpdateError("Could not reach update servers")

    if not is_newer_version(remote_ver, current_version):
        return None

    if asset_name and not asset_url:
        asset_url = build_release_download_url(tag, asset_name)
    if not checksum_url:
        checksum_url = build_release_download_url(tag, CHECKSUM_ASSET_NAME)

    return UpdateInfo(
        version=remote_ver,
        tag=tag,
        release_url=release_url,
        asset_name=asset_name or "",
        asset_url=asset_url,
        checksum_url=checksum_url,
        release_notes=release_notes,
        prefer_proxy=prefer_proxy,
    )


def parse_sha256sums(text, asset_name):
    """Parse standard `sha256sum` text and return lowercase hex digest for `asset_name`."""
    if not text or not asset_name:
        return None
    target = os.path.basename(asset_name)
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        m = re.match(r"^([0-9a-fA-F]{64})\s+\*?(.+)$", line)
        if not m:
            continue
        digest, fname = m.group(1).lower(), os.path.basename(m.group(2).strip())
        if fname == target:
            return digest
    return None


def compute_file_sha256(file_path):
    h = hashlib.sha256()
    with open(file_path, "rb") as f:
        while True:
            chunk = f.read(65536)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest().lower()


def validate_installer_file(file_path, asset_name, expected_sha256=None):
    """Validate downloaded installer binary header & optional SHA256 checksum."""
    if not os.path.isfile(file_path) or os.path.getsize(file_path) == 0:
        return False, "Downloaded file is empty"

    with open(file_path, "rb") as f:
        head = f.read(512)

    lower_head = head.lstrip().lower()
    if lower_head.startswith((b"<!doctype html", b"<html", b"<head", b"<body", b"<?xml")):
        return False, "Server returned HTML instead of installer binary"

    lower_name = (asset_name or os.path.basename(file_path)).lower()
    if lower_name.endswith(".exe") and not head.startswith(b"MZ"):
        return False, "Invalid Windows executable header"

    if expected_sha256:
        actual = compute_file_sha256(file_path)
        if actual != expected_sha256.lower():
            return False, f"SHA256 mismatch (expected {expected_sha256[:12]}..., got {actual[:12]}...)"

    return True, "OK"


def fetch_expected_sha256(checksum_url, asset_name, prefer_proxy=False, timeout=8, fetch_text_fn=None):
    """Best-effort fetch of SHA256SUMS.txt; returns None if release has no checksum asset."""
    if not checksum_url or not asset_name:
        return None
    fetcher = fetch_text_fn or _fetch_text
    for url in candidate_download_urls(checksum_url, prefer_proxy=prefer_proxy):
        try:
            text = fetcher(url, timeout)
            digest = parse_sha256sums(text, asset_name)
            if digest:
                return digest
        except Exception:
            continue
    return None


def download_update_asset(
    info: UpdateInfo,
    work_dir=None,
    progress_cb=None,
    cancel_event=None,
    timeout=(8, 45),
    fetch_text_fn=None,
):
    """Download the platform installer with mirror fallback + SHA256 validation.

    Returns `(work_dir, downloaded_file_path)`.
    """
    if not info.asset_url or not info.asset_name:
        raise UpdateError("No downloadable installer available for this platform")

    expected_sha256 = fetch_expected_sha256(
        info.checksum_url,
        info.asset_name,
        prefer_proxy=info.prefer_proxy,
        fetch_text_fn=fetch_text_fn,
    )

    created_dir = work_dir is None
    target_dir = work_dir or tempfile.mkdtemp(prefix="sheetpic_update_")
    os.makedirs(target_dir, exist_ok=True)
    final_path = os.path.join(target_dir, info.asset_name)
    part_path = final_path + ".part"

    last_error = "Download failed"
    urls = candidate_download_urls(info.asset_url, prefer_proxy=info.prefer_proxy)

    for url in urls:
        if cancel_event is not None and cancel_event.is_set():
            if created_dir:
                shutil.rmtree(target_dir, ignore_errors=True)
            raise UpdateError("Cancelled")

        response = None
        try:
            if os.path.exists(part_path):
                os.remove(part_path)
            response = requests.get(
                url,
                headers={"User-Agent": DEFAULT_UA},
                timeout=timeout,
                stream=True,
                allow_redirects=True,
            )
            if response.status_code != 200:
                last_error = f"HTTP {response.status_code}"
                continue

            try:
                total = int(str(response.headers.get("Content-Length", "0")).strip() or 0)
            except (ValueError, TypeError):
                total = 0

            downloaded = 0
            with open(part_path, "wb") as f:
                if hasattr(response, "iter_content"):
                    for chunk in response.iter_content(32768):
                        if cancel_event is not None and cancel_event.is_set():
                            raise UpdateError("Cancelled")
                        if not chunk:
                            continue
                        f.write(chunk)
                        downloaded += len(chunk)
                        if progress_cb:
                            progress_cb(downloaded, total)
                else:
                    data = response.content or b""
                    f.write(data)
                    downloaded = len(data)
                    if progress_cb:
                        progress_cb(downloaded, total or downloaded)

            valid, reason = validate_installer_file(part_path, info.asset_name, expected_sha256)
            if not valid:
                last_error = reason
                try:
                    os.remove(part_path)
                except OSError:
                    pass
                continue

            os.replace(part_path, final_path)
            return target_dir, final_path
        except UpdateError:
            if created_dir:
                shutil.rmtree(target_dir, ignore_errors=True)
            raise
        except Exception as exc:
            last_error = f"{type(exc).__name__}: {exc}"
            try:
                if os.path.exists(part_path):
                    os.remove(part_path)
            except OSError:
                pass
        finally:
            close_fn = getattr(response, "close", None)
            if callable(close_fn):
                try:
                    close_fn()
                except Exception:
                    pass

    if created_dir:
        shutil.rmtree(target_dir, ignore_errors=True)
    raise UpdateError(last_error)


def _find_enclosing_macos_app(executable_path):
    """Locate enclosing `.app` bundle from `.../SheetPic.app/Contents/MacOS/SheetPic`."""
    cur = os.path.abspath(executable_path)
    while cur and cur != os.path.dirname(cur):
        if cur.endswith(".app") and os.path.isdir(cur):
            return cur
        cur = os.path.dirname(cur)
    return None


def _dir_is_writable(path):
    try:
        return os.path.isdir(path) and os.access(path, os.W_OK)
    except OSError:
        return False


def detect_install_target(system=None, executable=None, frozen=None):
    """Determine whether the current running app supports automatic in-place replacement."""
    sys_name = system or platform.system()
    is_frozen = getattr(sys, "frozen", False) if frozen is None else bool(frozen)
    exe = os.path.abspath(executable or sys.executable)

    if not is_frozen:
        return InstallTarget(kind="source", target_path=exe, can_replace=False)

    if sys_name == "Darwin":
        app_path = _find_enclosing_macos_app(exe)
        if not app_path:
            return InstallTarget(kind="readonly", target_path=exe, can_replace=False)
        parent = os.path.dirname(app_path)
        # Running directly from a mounted read-only DMG (/Volumes/...) -> target /Applications if writable
        if app_path.startswith("/Volumes/") and not _dir_is_writable(parent):
            apps_dir = "/Applications"
            if _dir_is_writable(apps_dir):
                return InstallTarget(
                    kind="macos_app",
                    target_path=os.path.join(apps_dir, os.path.basename(app_path)),
                    can_replace=True,
                )
            return InstallTarget(kind="readonly", target_path=app_path, can_replace=False)
        if _dir_is_writable(parent):
            return InstallTarget(kind="macos_app", target_path=app_path, can_replace=True)
        return InstallTarget(kind="readonly", target_path=app_path, can_replace=False)

    if sys_name == "Windows":
        parent = os.path.dirname(exe)
        if _dir_is_writable(parent):
            return InstallTarget(kind="windows_exe", target_path=exe, can_replace=True)
        return InstallTarget(kind="readonly", target_path=exe, can_replace=False)

    return InstallTarget(kind="readonly", target_path=exe, can_replace=False)


def build_macos_update_script():
    return """#!/bin/sh
set -u
PID="$1"
DMG="$2"
TARGET_APP="$3"
MOUNT_DIR="$4"
WORK_DIR="$5"

i=0
while kill -0 "$PID" 2>/dev/null && [ "$i" -lt 60 ]; do
    sleep 0.5
    i=$((i + 1))
done

mkdir -p "$MOUNT_DIR"
if ! hdiutil attach -nobrowse -quiet -mountpoint "$MOUNT_DIR" "$DMG"; then
    open "$DMG"
    exit 1
fi

SRC_APP="$MOUNT_DIR/SheetPic.app"
if [ ! -d "$SRC_APP" ]; then
    SRC_APP=$(find "$MOUNT_DIR" -maxdepth 2 -name "*.app" -print -quit)
fi
if [ -z "$SRC_APP" ] || [ ! -d "$SRC_APP" ]; then
    hdiutil detach "$MOUNT_DIR" -quiet || true
    open "$DMG"
    exit 1
fi

BACKUP_APP="${TARGET_APP}.old_backup"
STAGE_APP="${TARGET_APP}.new_stage"
rm -rf "$BACKUP_APP" "$STAGE_APP"

if ditto "$SRC_APP" "$STAGE_APP"; then
    xattr -dr com.apple.quarantine "$STAGE_APP" 2>/dev/null || true
    if [ -d "$TARGET_APP" ]; then
        mv "$TARGET_APP" "$BACKUP_APP"
    fi
    if mv "$STAGE_APP" "$TARGET_APP"; then
        rm -rf "$BACKUP_APP"
    else
        if [ -d "$BACKUP_APP" ]; then
            mv "$BACKUP_APP" "$TARGET_APP"
        fi
    fi
else
    rm -rf "$STAGE_APP"
fi

hdiutil detach "$MOUNT_DIR" -quiet || hdiutil detach "$MOUNT_DIR" -force -quiet || true
open "$TARGET_APP"
rm -rf "$WORK_DIR"
"""


def build_windows_update_script():
    return """@echo off
chcp 65001 >nul
set "PID=%~1"
set "NEW_EXE=%~2"
set "TARGET_EXE=%~3"
set "WORK_DIR=%~4"
set "BACKUP_EXE=%TARGET_EXE%.old_backup"

set /a COUNT=0
:waitloop
tasklist /FI "PID eq %PID%" 2>nul | find "%PID%" >nul
if not errorlevel 1 (
    if %COUNT% GEQ 60 goto replace
    set /a COUNT+=1
    ping -n 2 127.0.0.1 >nul
    goto waitloop
)

:replace
ping -n 2 127.0.0.1 >nul
if exist "%BACKUP_EXE%" del /F /Q "%BACKUP_EXE%" >nul 2>&1
if exist "%TARGET_EXE%" move /Y "%TARGET_EXE%" "%BACKUP_EXE%" >nul 2>&1
move /Y "%NEW_EXE%" "%TARGET_EXE%" >nul 2>&1
if errorlevel 1 (
    if exist "%BACKUP_EXE%" move /Y "%BACKUP_EXE%" "%TARGET_EXE%" >nul 2>&1
    start "" explorer /select,"%NEW_EXE%"
    exit /b 1
)
if exist "%BACKUP_EXE%" del /F /Q "%BACKUP_EXE%" >nul 2>&1
start "" "%TARGET_EXE%"
(goto) 2>nul & rmdir /S /Q "%WORK_DIR%"
"""


def launch_self_update(installer_path, work_dir, target: InstallTarget, pid=None):
    """Spawn a detached helper process to replace the app and relaunch it.

    Returns `"restarting"` when self-replace helper was launched, or `"opened"`
    when falling back to opening the downloaded installer manually.
    """
    current_pid = str(pid if pid is not None else os.getpid())

    if target.can_replace and target.kind == "macos_app":
        script_path = os.path.join(work_dir, "apply_update.sh")
        mount_dir = os.path.join(work_dir, "dmg_mount")
        with open(script_path, "w", encoding="utf-8") as f:
            f.write(build_macos_update_script())
        os.chmod(script_path, stat.S_IRUSR | stat.S_IWUSR | stat.S_IXUSR)
        subprocess.Popen(
            ["/bin/sh", script_path, current_pid, installer_path, target.target_path, mount_dir, work_dir],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            start_new_session=True,
        )
        return "restarting"

    if target.can_replace and target.kind == "windows_exe":
        script_path = os.path.join(work_dir, "apply_update.bat")
        with open(script_path, "w", encoding="utf-8", newline="\r\n") as f:
            f.write(build_windows_update_script())
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
        subprocess.Popen(
            ["cmd.exe", "/c", script_path, current_pid, installer_path, target.target_path, work_dir],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=creationflags,
        )
        return "restarting"

    # Fallback (source mode or read-only directory): open installer/folder for user
    if platform.system() == "Darwin":
        subprocess.Popen(["open", installer_path], stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    elif platform.system() == "Windows":
        subprocess.Popen(["explorer", f"/select,{installer_path}"], stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        subprocess.Popen(["xdg-open", os.path.dirname(installer_path)], stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return "opened"
