"""Comprehensive tests covering Stage 1 bug fixes, Stage 2 performance/reliability, and Stage 3 architecture/UX."""
import csv
from io import BytesIO
import json
import os
import re
import sqlite3
import sys
import threading
from types import SimpleNamespace

import openpyxl
import pandas as pd
from PIL import Image as PILImage
import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import build as build_script
import sheetpic
from sheetpic_core.cli import run_cli
from sheetpic_core.downloader import (
    DiskImageCache,
    ImageDownloader,
    parse_content_length,
)
from sheetpic_core.engines.embed import EmbedConfig, EmbedEngine
from sheetpic_core.engines.extract import (
    ExtractConfig,
    ExtractEngine,
    sanitize_filename_base,
    scan_existing_stems,
)
from sheetpic_core.export import export_failures_csv
from sheetpic_core.i18n import LANG_MAP
from sheetpic_core.image_ops import detect_image_extension, is_likely_non_image_payload
from sheetpic_core.storage import SettingsStore, UrlLibraryStore, atomic_write_json
from sheetpic_core.table_loader import load_sheet_from_workbook, load_table_file
from sheetpic_core.version import APP_VERSION as CORE_VERSION, is_newer_version, parse_version


def _make_png_bytes(size=(40, 20), color="red"):
    buf = BytesIO()
    PILImage.new("RGB", size, color).save(buf, format="PNG")
    return buf.getvalue()


def _make_jpg_bytes(size=(40, 20), color="blue"):
    buf = BytesIO()
    PILImage.new("RGB", size, color).save(buf, format="JPEG")
    return buf.getvalue()


# ==========================================
# Version sync & SemVer comparison
# ==========================================

def test_versions_are_in_sync_across_all_sources():
    assert sheetpic.APP_VERSION == CORE_VERSION
    with open(os.path.join(ROOT, "pyproject.toml"), "r", encoding="utf-8") as f:
        m = re.search(r'^version\s*=\s*"([^"]+)"', f.read(), flags=re.MULTILINE)
    assert m is not None
    assert m.group(1) == sheetpic.APP_VERSION


def test_version_comparison_handles_prereleases_safely():
    assert is_newer_version("1.0.47", "1.0.46") is True
    assert is_newer_version("1.0.46", "1.0.46") is False
    assert is_newer_version("1.1.0-beta.1", "1.0.46") is True
    assert is_newer_version("1.1.0", "1.1.0-beta.1") is True
    assert is_newer_version("1.1.0-rc.1", "1.1.0-beta.2") is True
    assert is_newer_version("invalid-tag", "1.0.46") is False
    assert parse_version("v2.0.0-alpha.1") is not None


# ==========================================
# Stage 1: Critical Bug Fixes
# ==========================================

def test_extract_preserves_signed_url_and_normalizes_float_barcode_and_nan(tmp_path, monkeypatch):
    signed_url = "https://cdn.example.com/img.png!200x200?width=300&Signature=abc%2Fdef"
    resized_url = "https://cdn.example.com/item.png?width=300&object=7"
    cleaned_url = "https://cdn.example.com/item.png?object=7"
    png_bytes = _make_png_bytes()
    requested = []

    def fake_get(url, **_kwargs):
        requested.append(url)
        if url == cleaned_url:
            # Force fallback to original table URL in Extract mode!
            return SimpleNamespace(status_code=403, headers={}, content=b"Forbidden")
        return SimpleNamespace(
            status_code=200,
            headers={"Content-Type": "image/png; charset=utf-8", "Content-Length": str(len(png_bytes))},
            content=png_bytes,
        )

    monkeypatch.setattr(sheetpic.requests, "get", fake_get)

    df = pd.DataFrame({
        "条码": [690001.0, float("nan")],
        "图片": [signed_url, resized_url],
    })
    engine = ExtractEngine(translations=LANG_MAP["zh"])
    res = engine.run(ExtractConfig(
        df=df,
        file_path="Clipboard",
        dest_dir=str(tmp_path),
        idx_code=0,
        target_cols=[{"idx": 1, "count": 2, "type": "url"}],
        translations=LANG_MAP["zh"],
    ))

    assert res.success == 2
    assert res.fail == 0
    assert signed_url in requested
    assert cleaned_url in requested and resized_url in requested
    # Float barcode 690001.0 -> 690001.png (NOT 6900010.png!)
    assert (tmp_path / "Clipboard_Img" / "690001.png").exists()
    # NaN barcode -> Row_2.png (NOT nan.png!)
    assert (tmp_path / "Clipboard_Img" / "Row_2.png").exists()


def test_sanitize_filename_base_edge_cases():
    assert sanitize_filename_base(690001.0, 1) == "690001"
    assert sanitize_filename_base("690001.00", 1) == "690001"
    assert sanitize_filename_base(float("nan"), 3) == "Row_3"
    assert sanitize_filename_base(None, 4) == "Row_4"
    assert sanitize_filename_base("SKU/01*A", 5) == "SKU01A"


def test_extract_rejects_http_200_html_anti_hotlink_page(tmp_path, monkeypatch):
    def fake_get(url, **_kwargs):
        return SimpleNamespace(
            status_code=200,
            headers={"Content-Type": "text/html; charset=utf-8", "Content-Length": "bad-int"},
            content=b"<!DOCTYPE html><html><body>403 Forbidden</body></html>",
        )

    monkeypatch.setattr(sheetpic.requests, "get", fake_get)
    dl = ImageDownloader(translations=LANG_MAP["zh"], backoff_base=0.0)
    ok, msg = dl.download_extract_file("https://cdn.example.com/pic.jpg", "SKU1", str(tmp_path))
    assert ok is False
    assert "图片格式错误" in msg
    assert not any(tmp_path.iterdir())


def test_image_extension_and_content_length_helpers():
    assert parse_content_length("1024") == 1024
    assert parse_content_length("") == 0
    assert parse_content_length("not-a-number") == 0
    assert parse_content_length(None) == 0

    assert detect_image_extension(_make_png_bytes(), content_type="application/octet-stream") == ".png"
    assert detect_image_extension(_make_jpg_bytes(), content_type="image/jpeg; charset=utf-8") == ".jpg"
    assert detect_image_extension(b"RIFF\x00\x00\x00\x00WEBP", content_type="") == ".webp"
    assert detect_image_extension(b"", content_type="image/png; charset=utf-8") == ".png"
    assert is_likely_non_image_payload(b"<html>denied</html>", "text/html") is True
    assert is_likely_non_image_payload(_make_png_bytes(), "image/png") is False


def test_embed_write_original_targets_selected_sheet_and_keeps_max_column_width(tmp_path):
    src_path = tmp_path / "multi.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Summary"
    ws1.append(["Title", "Value"])
    ws1.append(["Total", 100])

    ws2 = wb.create_sheet("Products")
    ws2.append(["条码", "链接"])
    ws2.append(["WIDE1", "https://cdn.example.com/wide.png"])
    ws2.append(["TALL1", "https://cdn.example.com/tall.png"])
    wb.save(src_path)
    wb.close()

    loaded = load_table_file(str(src_path), sheet_name="Products")
    assert loaded.selected_sheet == "Products"
    loaded.wb.close()

    wide_bytes = _make_png_bytes((300, 100), "red")   # ratio 3.0 -> needs wide column
    tall_bytes = _make_png_bytes((100, 300), "blue")  # ratio 0.33 -> narrow column

    def fake_dl(url, _max_dim=None, _bg_mode=None):
        if "wide" in url:
            return True, BytesIO(wide_bytes)
        return True, BytesIO(tall_bytes)

    engine = EmbedEngine(translations=LANG_MAP["zh"], download_fn=fake_dl)
    res = engine.run(EmbedConfig(
        df=loaded.df,
        file_path=str(src_path),
        dest_dir=str(tmp_path),
        header_row=loaded.header_row,
        sheet_name="Products",
        sku_col_idx=0,
        url_col_idx=1,
        row_height_pt=60.0,
        write_original=True,
        translations=LANG_MAP["zh"],
    ))

    assert res.error is None
    assert res.success == 2
    assert res.fail == 0

    out_wb = openpyxl.load_workbook(res.out_file)
    try:
        # Sheet 1 must remain untouched!
        assert out_wb["Summary"]["A1"].value == "Title"
        assert len(out_wb["Summary"]._images) == 0

        # Sheet 2 must contain the inserted image column + both images!
        out_ws2 = out_wb["Products"]
        assert out_ws2["B1"].value == "图片"
        assert len(out_ws2._images) == 2
        # Row height must reflect configured 60pt
        assert out_ws2.row_dimensions[2].height == 60.0
        assert out_ws2.row_dimensions[3].height == 60.0
        # Column width must reflect the WIDE image (ratio 3.0 -> ~35), NOT overwritten down to 12 by TALL1!
        assert out_ws2.column_dimensions["B"].width > 30
    finally:
        out_wb.close()


# ==========================================
# Stage 2: Performance, Hyperlinks, Dedup Cache & Packaging
# ==========================================

def test_single_pass_xlsx_loader_and_hyperlink_extraction(tmp_path, monkeypatch):
    xlsx_path = tmp_path / "links.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "SheetA"
    ws.append(["商品报表", None, None])
    ws.append(["条码", "商品名称", "主图"])
    ws.append(["S001", "玻璃杯", "查看图片"])
    ws["C3"].hyperlink = "https://cdn.example.com/cup.png"
    ws2 = wb.create_sheet("SheetB")
    ws2.append(["条码", "主图"])
    ws2.append(["S002", "https://cdn.example.com/plate.png"])
    wb.save(xlsx_path)
    wb.close()

    # Ensure pd.read_excel is NOT called for .xlsx (single-pass openpyxl parsing!)
    def forbid_read_excel(*_args, **_kwargs):
        raise AssertionError("pd.read_excel should not be called for .xlsx!")

    monkeypatch.setattr(sheetpic.pd, "read_excel", forbid_read_excel)

    loaded = load_table_file(str(xlsx_path))
    try:
        assert loaded.header_row == 1
        assert loaded.sheet_names == ["SheetA", "SheetB"]
        assert list(loaded.df.columns) == ["条码", "商品名称", "主图"]
        # Cell text preserved, hyperlink captured separately
        assert loaded.df.iloc[0, 2] == "查看图片"
        assert loaded.cell_hyperlinks == {(0, 2): "https://cdn.example.com/cup.png"}

        # Switch sheet without re-opening disk file
        loaded_b = load_sheet_from_workbook(loaded.wb, str(xlsx_path), "SheetB")
        assert loaded_b.header_row == 0
        assert loaded_b.df.iloc[0, 0] == "S002"
    finally:
        loaded.wb.close()

    # Extract using hyperlink-only column
    downloaded = []
    engine = ExtractEngine(
        translations=LANG_MAP["zh"],
        download_fn=lambda url, base, out_dir: (downloaded.append((url, base)) or True, "OK"),
    )
    res = engine.run(ExtractConfig(
        df=loaded.df,
        file_path=str(xlsx_path),
        dest_dir=str(tmp_path),
        idx_code=0,
        target_cols=[{"idx": 2, "count": 1, "type": "url"}],
        header_row=loaded.header_row,
        cell_hyperlinks=loaded.cell_hyperlinks,
        translations=LANG_MAP["zh"],
    ))
    assert res.success == 1
    assert downloaded == [("https://cdn.example.com/cup.png", "S001")]


def test_scan_existing_stems_removes_zero_byte_files_in_one_pass(tmp_path):
    (tmp_path / "good.jpg").write_bytes(b"123")
    (tmp_path / "zero.jpg").write_bytes(b"")
    (tmp_path / "partial.jpg.part").write_bytes(b"abc")

    stems = scan_existing_stems(str(tmp_path))
    assert stems == {"good"}
    assert not (tmp_path / "zero.jpg").exists()


def test_embed_deduplicates_identical_urls_and_retries_failed_rows_in_place(tmp_path):
    png_bytes = _make_png_bytes((30, 30), "green")
    calls = []
    fail_second = {"flag": True}

    def fake_dl(url, _max_dim=None, _bg_mode=None):
        calls.append(url)
        if url.endswith("flaky.png") and fail_second["flag"]:
            return False, "HTTP 503"
        return True, BytesIO(png_bytes)

    df = pd.DataFrame({
        "条码": ["A1", "A2", "A3", "B1"],
        "链接": [
            "https://cdn.example.com/same.png",
            "https://cdn.example.com/same.png",
            "https://cdn.example.com/same.png",
            "https://cdn.example.com/flaky.png",
        ],
    })

    engine = EmbedEngine(translations=LANG_MAP["zh"], download_fn=fake_dl)
    res = engine.run(EmbedConfig(
        df=df,
        file_path="Clipboard",
        dest_dir=str(tmp_path),
        sku_col_idx=0,
        url_col_idx=1,
        translations=LANG_MAP["zh"],
    ))

    # 3 rows with same.png must only trigger ONE download!
    assert calls.count("https://cdn.example.com/same.png") == 1
    assert res.success == 3
    assert res.fail == 1
    assert res.retry_context is not None
    assert len(res.retry_context["failed_rows"]) == 1

    # Now flaky.png recovers -> retry only the failed row in place!
    fail_second["flag"] = False
    retry_res = engine.run_retry(res.retry_context)
    assert retry_res.error is None
    assert retry_res.success == 1
    assert retry_res.fail == 0
    assert retry_res.retry_context is None

    out_wb = openpyxl.load_workbook(res.out_file)
    try:
        ws = out_wb.active
        # Error marker cleared and 4 total images now embedded!
        assert ws["B5"].value is None
        assert len(ws._images) == 4
    finally:
        out_wb.close()


def test_downloader_retries_transient_503_and_respects_cancel_event(tmp_path, monkeypatch):
    png_bytes = _make_png_bytes()
    attempts = {"n": 0}

    def fake_get(url, **_kwargs):
        attempts["n"] += 1
        if attempts["n"] == 1:
            return SimpleNamespace(status_code=503, headers={}, content=b"Busy")
        return SimpleNamespace(status_code=200, headers={"Content-Type": "image/png"}, content=png_bytes)

    monkeypatch.setattr(sheetpic.requests, "get", fake_get)
    dl = ImageDownloader(translations=LANG_MAP["zh"], backoff_base=0.0)
    ok, _buf = dl.download_embed_bytes("https://cdn.example.com/retry.png")
    assert ok is True
    assert attempts["n"] == 2

    # Pre-cancelled event returns Stopped immediately without making HTTP call
    cancel = threading.Event()
    cancel.set()
    dl2 = ImageDownloader(translations=LANG_MAP["zh"], cancel_event=cancel, backoff_base=0.0)
    ok2, msg2 = dl2.download_embed_bytes("https://cdn.example.com/never.png")
    assert ok2 is False
    assert msg2 == "Stopped"
    assert attempts["n"] == 2


def test_disk_image_cache_fetches_once_under_concurrency():
    cache = DiskImageCache()
    calls = {"n": 0}
    lock = threading.Lock()
    png = _make_png_bytes()

    def slow_fetch():
        with lock:
            calls["n"] += 1
        return True, BytesIO(png)

    try:
        threads = []
        outputs = []

        def worker():
            outputs.append(cache.get_or_fetch(("https://x/1.png", 500, "white"), slow_fetch))

        for _ in range(8):
            t = threading.Thread(target=worker)
            t.start()
            threads.append(t)
        for t in threads:
            t.join()

        assert calls["n"] == 1
        assert len(outputs) == 8
        assert all(ok and os.path.exists(p) for ok, p in outputs)
        cache_dir = cache.dir_path
    finally:
        cache.cleanup()
    assert not os.path.exists(cache_dir)


def test_build_py_unified_flags_for_macos_and_windows():
    mac_cmd = build_script.build_pyinstaller_cmd("Darwin", python_executable="python3", icon_exists=True)
    win_cmd = build_script.build_pyinstaller_cmd("Windows", python_executable="python", icon_exists=True)

    for cmd in (mac_cmd, win_cmd):
        assert "--collect-all" in cmd
        assert "tkinterdnd2" in cmd
        assert "--collect-submodules" in cmd
        assert "sheetpic_core" in cmd
        assert "xlrd" in cmd
        assert "lxml.etree" in cmd
        assert "--exclude-module" in cmd
        assert "pytest" in cmd

    assert "--onedir" in mac_cmd
    assert "--icon=icon.icns" in mac_cmd
    assert "--onefile" in win_cmd
    assert "--icon=icon.ico" in win_cmd
    assert "--add-data" in win_cmd


# ==========================================
# Stage 3: SQLite URL Library, Failure CSV Export, CLI & Live UI
# ==========================================

def test_sqlite_url_library_migrates_legacy_and_deduplicates_records(tmp_path):
    legacy_path = tmp_path / ".sheetpic_config"
    db_path = tmp_path / "url_library.db"
    settings_path = tmp_path / "settings.json"

    atomic_write_json(str(legacy_path), {
        "lang": "en",
        "url_library": {
            "S001": "https://cdn.example.com/1.jpg",
            "690001": "https://cdn.example.com/1.jpg",
        },
        "url_library_records": {
            "S001": {"商品名称": "杯子", "品牌": "瑞美家"},
            "690001": {"商品名称": "杯子", "品牌": "瑞美家"},
        },
        "url_library_fields": ["商品名称", "品牌"],
        "url_library_selected_fields": ["商品名称"],
    })

    settings = SettingsStore(settings_path=str(settings_path), legacy_path=str(legacy_path))
    assert settings.get("lang") == "en"

    store = UrlLibraryStore(db_path=str(db_path), legacy_path=str(legacy_path))
    migrated = store.migrate_from_legacy_if_needed(
        sheetpic._normalize_lookup_code,
        sheetpic._extract_http_url,
        sheetpic._normalize_library_field_name,
        sheetpic._json_safe_value,
    )
    assert migrated is True

    lib, recs, fields, selected = store.load_all()
    assert lib == {
        "S001": "https://cdn.example.com/1.jpg",
        "690001": "https://cdn.example.com/1.jpg",
    }
    assert recs["S001"] == {"商品名称": "杯子", "品牌": "瑞美家"}
    assert fields == ["商品名称", "品牌"]
    assert selected == ["商品名称"]

    # Both alias codes point to a SINGLE deduplicated row in `items`!
    conn = sqlite3.connect(str(db_path))
    try:
        assert conn.execute("SELECT COUNT(*) FROM items").fetchone()[0] == 1
        assert conn.execute("SELECT COUNT(*) FROM codes").fetchone()[0] == 2
    finally:
        conn.close()

    # Fast selected-fields-only update
    store.save_selected_fields(["商品名称", "品牌"])
    _, _, _, new_selected = store.load_all()
    assert new_selected == ["商品名称", "品牌"]

    # Clear must NOT resurrect legacy data on next startup
    store.clear()
    migrated_again = store.migrate_from_legacy_if_needed(
        sheetpic._normalize_lookup_code,
        sheetpic._extract_http_url,
        sheetpic._normalize_library_field_name,
        sheetpic._json_safe_value,
    )
    assert migrated_again is False
    lib_after, _, _, _ = store.load_all()
    assert lib_after == {}


def test_export_failures_csv_utf8_sig(tmp_path):
    csv_path = tmp_path / "failed.csv"
    failures = [
        SimpleNamespace(excel_row=3, code="A002", url="https://x/2.png", reason="HTTP 403"),
    ]
    count = export_failures_csv(str(csv_path), failures, LANG_MAP["zh"])
    assert count == 1
    raw = csv_path.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")  # UTF-8 BOM for Excel
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    assert rows[0] == ["Excel行号", "SKU/文件名", "图片URL", "失败原因"]
    assert rows[1] == ["3", "A002", "https://x/2.png", "HTTP 403"]


def test_headless_cli_extract_and_embed_end_to_end(tmp_path, monkeypatch):
    png_bytes = _make_png_bytes((50, 50), "purple")
    src = tmp_path / "cli_items.xlsx"
    pd.DataFrame({
        "条码": ["CLI01", "CLI02"],
        "链接": ["https://cdn.example.com/ok.png", "https://cdn.example.com/missing.png"],
    }).to_excel(src, index=False)

    def fake_get(url, **_kwargs):
        if "missing" in url:
            return SimpleNamespace(status_code=404, headers={}, content=b"Not Found")
        return SimpleNamespace(status_code=200, headers={"Content-Type": "image/png"}, content=png_bytes)

    monkeypatch.setattr(sheetpic.requests, "get", fake_get)

    extract_fail_csv = tmp_path / "extract_fail.csv"
    rc1 = run_cli([
        "--extract", str(src),
        "-o", str(tmp_path / "out_ext"),
        "--lang", "zh",
        "--export-failed", str(extract_fail_csv),
    ])
    assert rc1 == 0
    assert (tmp_path / "out_ext" / "cli_items_Img" / "CLI01.png").exists()
    assert extract_fail_csv.exists()

    embed_fail_csv = tmp_path / "embed_fail.csv"
    rc2 = run_cli([
        "--embed", str(src),
        "-o", str(tmp_path / "out_emb"),
        "--row-height", "55",
        "--lang", "en",
        "--export-failed", str(embed_fail_csv),
    ])
    assert rc2 == 0
    emb_out = tmp_path / "out_emb" / "cli_items_Embedded.xlsx"
    assert emb_out.exists()
    assert embed_fail_csv.exists()
    wb = openpyxl.load_workbook(emb_out)
    try:
        assert len(wb.active._images) == 1
        assert wb.active.row_dimensions[2].height == 55.0
    finally:
        wb.close()


def test_gui_window_auto_fits_content_without_clipping_and_scrolls_on_short_screen(tmp_path, monkeypatch):
    import tkinter as tk
    from sheetpic_core.ui.app import SheetPicApp, create_root

    try:
        root = create_root()
    except (tk.TclError, RuntimeError):
        pytest.skip("No GUI display available in headless environment")

    app = None
    try:
        app = SheetPicApp(
            root,
            settings_store=SettingsStore(str(tmp_path / "settings.json"), legacy_path=None),
            library_store=UrlLibraryStore(str(tmp_path / "lib.db"), legacy_path=None),
        )

        def collect_clipped(widget, out):
            if not widget.winfo_ismapped():
                return
            wx = widget.winfo_rootx() - root.winfo_rootx()
            wy = widget.winfo_rooty() - root.winfo_rooty()
            ww = widget.winfo_width()
            wh = widget.winfo_height()
            win_w = root.winfo_width()
            win_h = root.winfo_height()
            if wx + ww > win_w + 1 or wy + wh > win_h + 1:
                out.append((str(widget), widget.winfo_class(), (wx, wy, ww, wh), (win_w, win_h)))
            if widget.winfo_class() in ("Label", "Radiobutton", "Checkbutton", "TButton") and ww + 2 < widget.winfo_reqwidth():
                out.append((str(widget), widget.winfo_class(), ww, widget.winfo_reqwidth()))
            for child in widget.winfo_children():
                collect_clipped(child, out)

        for lang in ("zh", "en"):
            if app.lang != lang:
                app.switch_lang(lang)
            for tab_idx in (0, 1):
                app.notebook.select(tab_idx)
                root.update()
                req_w = app._main_container.winfo_reqwidth()
                req_h = app._main_container.winfo_reqheight()
                assert root.winfo_width() >= req_w
                assert root.winfo_height() >= req_h or app._vscroll_visible
                if not app._vscroll_visible:
                    clipped = []
                    collect_clipped(app._main_container, clipped)
                    assert clipped == []

        # Simulate a short 720px screen: window clamps safely and enables vertical scrollbar
        monkeypatch.setattr(root, "winfo_screenheight", lambda: 720)
        app._fit_window_to_content(center=False)
        root.update()
        assert root.winfo_height() <= 720 - 96 + 2
        assert app._vscroll_visible is True
    finally:
        if app is not None:
            app.on_closing()
        else:
            try:
                root.destroy()
            except Exception:
                pass

