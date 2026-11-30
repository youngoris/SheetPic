"""Unit tests for the cross-platform 1-click in-app updater."""
import hashlib
import json
import os
import sys
import threading
from types import SimpleNamespace

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import sheetpic
from sheetpic_core.updater import (
    InstallTarget,
    UpdateError,
    UpdateInfo,
    build_macos_update_script,
    build_windows_update_script,
    candidate_download_urls,
    check_for_update,
    detect_install_target,
    download_update_asset,
    launch_self_update,
    parse_sha256sums,
    validate_installer_file,
)


def test_check_for_update_via_github_api():
    api_payload = json.dumps({
        "tag_name": "v1.0.50",
        "html_url": "https://github.com/youngoris/SheetPic/releases/tag/v1.0.50",
        "body": "Bug fixes",
        "assets": [
            {
                "name": "SheetPic-macOS-ARM64.dmg",
                "browser_download_url": "https://github.com/youngoris/SheetPic/releases/download/v1.0.50/SheetPic-macOS-ARM64.dmg",
            },
            {
                "name": "SHA256SUMS.txt",
                "browser_download_url": "https://github.com/youngoris/SheetPic/releases/download/v1.0.50/SHA256SUMS.txt",
            },
        ],
    })

    info = check_for_update(
        current_version="1.0.46",
        system="Darwin",
        fetch_text_fn=lambda url, _t: api_payload,
    )
    assert info is not None
    assert info.version == "1.0.50"
    assert info.asset_name == "SheetPic-macOS-ARM64.dmg"
    assert info.asset_url.endswith("/v1.0.50/SheetPic-macOS-ARM64.dmg")
    assert info.checksum_url.endswith("/v1.0.50/SHA256SUMS.txt")
    assert info.prefer_proxy is False

    # Already up to date -> returns None
    same = check_for_update(
        current_version="1.0.50",
        system="Darwin",
        fetch_text_fn=lambda url, _t: api_payload,
    )
    assert same is None


def test_check_for_update_falls_back_to_china_proxy():
    calls = []

    def fake_fetch(url, _timeout):
        calls.append(url)
        if "api.github.com" in url:
            raise OSError("Blocked")
        return 'APP_VERSION = "1.0.51"\n'

    info = check_for_update(current_version="1.0.46", system="Windows", fetch_text_fn=fake_fetch)
    assert info is not None
    assert info.version == "1.0.51"
    assert info.prefer_proxy is True
    assert info.asset_name == "SheetPic-Windows-x64.exe"
    assert info.asset_url.endswith("/v1.0.51/SheetPic-Windows-x64.exe")
    # Proxy preference puts mirrors ahead of direct GitHub URL
    urls = candidate_download_urls(info.asset_url, prefer_proxy=info.prefer_proxy)
    assert urls[0].startswith("https://ghfast.top/")


def test_parse_sha256sums_and_validate_installer_file(tmp_path):
    valid_exe = b"MZ" + b"\x90" * 1024
    exe_sha = hashlib.sha256(valid_exe).hexdigest()
    sums = f"{exe_sha}  SheetPic-Windows-x64.exe\n{'0'*64} *SheetPic-macOS-ARM64.dmg\n"

    assert parse_sha256sums(sums, "SheetPic-Windows-x64.exe") == exe_sha
    assert parse_sha256sums(sums, "SheetPic-macOS-ARM64.dmg") == "0" * 64
    assert parse_sha256sums(sums, "missing.bin") is None

    p_ok = tmp_path / "SheetPic-Windows-x64.exe"
    p_ok.write_bytes(valid_exe)
    assert validate_installer_file(str(p_ok), "SheetPic-Windows-x64.exe", exe_sha) == (True, "OK")

    # Wrong SHA256 rejected
    ok_bad_sha, reason_sha = validate_installer_file(str(p_ok), "SheetPic-Windows-x64.exe", "a" * 64)
    assert ok_bad_sha is False and "SHA256" in reason_sha

    # HTML error page rejected
    p_html = tmp_path / "bad.dmg"
    p_html.write_bytes(b"<!DOCTYPE html><html><body>502 Bad Gateway</body></html>")
    ok_html, reason_html = validate_installer_file(str(p_html), "SheetPic-macOS-ARM64.dmg")
    assert ok_html is False and "HTML" in reason_html

    # Windows exe without MZ magic header rejected
    p_nomz = tmp_path / "nomz.exe"
    p_nomz.write_bytes(b"NOT_A_PE_BINARY")
    ok_mz, _ = validate_installer_file(str(p_nomz), "SheetPic-Windows-x64.exe")
    assert ok_mz is False


def test_download_update_asset_falls_back_across_mirrors_and_verifies_sha256(tmp_path, monkeypatch):
    valid_exe = b"MZ" + b"payload-bytes" * 100
    exe_sha = hashlib.sha256(valid_exe).hexdigest()
    checksum_text = f"{exe_sha}  SheetPic-Windows-x64.exe\n"
    requested = []
    progress_events = []

    def fake_get(url, **_kwargs):
        requested.append(url)
        if len(requested) == 1:
            # First source returns 503
            return SimpleNamespace(status_code=503, headers={}, content=b"Unavailable")
        if len(requested) == 2:
            # Second source returns broken HTML proxy page -> must reject and move to next mirror!
            return SimpleNamespace(status_code=200, headers={}, content=b"<html>Blocked</html>")

        class _GoodResp:
            status_code = 200
            headers = {"Content-Length": str(len(valid_exe))}

            def iter_content(self, _size):
                mid = len(valid_exe) // 2
                yield valid_exe[:mid]
                yield valid_exe[mid:]

            def close(self):
                pass

        return _GoodResp()

    monkeypatch.setattr(sheetpic.requests, "get", fake_get)

    info = UpdateInfo(
        version="1.0.50",
        tag="v1.0.50",
        release_url="https://github.com/youngoris/SheetPic/releases/tag/v1.0.50",
        asset_name="SheetPic-Windows-x64.exe",
        asset_url="https://github.com/youngoris/SheetPic/releases/download/v1.0.50/SheetPic-Windows-x64.exe",
        checksum_url="https://github.com/youngoris/SheetPic/releases/download/v1.0.50/SHA256SUMS.txt",
        prefer_proxy=False,
    )

    work_dir, path = download_update_asset(
        info,
        work_dir=str(tmp_path / "dl"),
        progress_cb=lambda cur, tot: progress_events.append((cur, tot)),
        fetch_text_fn=lambda _u, _t: checksum_text,
    )

    assert len(requested) == 3
    assert os.path.exists(path)
    assert open(path, "rb").read() == valid_exe
    assert progress_events[-1] == (len(valid_exe), len(valid_exe))

    # Pre-cancelled download aborts cleanly
    cancel = threading.Event()
    cancel.set()
    with pytest.raises(UpdateError, match="Cancelled"):
        download_update_asset(info, cancel_event=cancel, fetch_text_fn=lambda _u, _t: checksum_text)


def test_detect_install_target_and_launch_self_update_scripts(tmp_path, monkeypatch):
    # Source mode -> cannot replace
    src_target = detect_install_target(system="Darwin", executable="/usr/bin/python3", frozen=False)
    assert src_target.kind == "source" and src_target.can_replace is False

    # macOS frozen .app inside writable temp dir
    fake_app = tmp_path / "SheetPic.app"
    fake_exe = fake_app / "Contents" / "MacOS" / "SheetPic"
    fake_exe.parent.mkdir(parents=True)
    fake_exe.write_bytes(b"bin")
    mac_target = detect_install_target(system="Darwin", executable=str(fake_exe), frozen=True)
    assert mac_target.kind == "macos_app"
    assert mac_target.can_replace is True
    assert mac_target.target_path == str(fake_app)

    # Windows frozen .exe inside writable temp dir
    fake_win_exe = tmp_path / "SheetPic.exe"
    fake_win_exe.write_bytes(b"MZ")
    win_target = detect_install_target(system="Windows", executable=str(fake_win_exe), frozen=True)
    assert win_target.kind == "windows_exe"
    assert win_target.can_replace is True
    assert win_target.target_path == str(fake_win_exe)

    # Verify detached launcher invocation without actually running scripts
    spawned = []
    monkeypatch.setattr("sheetpic_core.updater.subprocess.Popen", lambda cmd, **kw: spawned.append((cmd, kw)))

    work_mac = tmp_path / "work_mac"
    work_mac.mkdir()
    action_mac = launch_self_update(str(tmp_path / "new.dmg"), str(work_mac), mac_target, pid=12345)
    assert action_mac == "restarting"
    assert (work_mac / "apply_update.sh").exists()
    assert spawned[-1][0][0] == "/bin/sh"
    assert "ditto" in build_macos_update_script()
    assert "com.apple.quarantine" in build_macos_update_script()

    work_win = tmp_path / "work_win"
    work_win.mkdir()
    action_win = launch_self_update(str(tmp_path / "new.exe"), str(work_win), win_target, pid=12345)
    assert action_win == "restarting"
    assert (work_win / "apply_update.bat").exists()
    assert spawned[-1][0][0] == "cmd.exe"
    assert "chcp 65001" in build_windows_update_script()
