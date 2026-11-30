"""Regression coverage for image URL fallback and visible embed failures."""
import os
import socket
import sys
from io import BytesIO
from types import SimpleNamespace

import openpyxl
import pandas as pd
import pytest
import requests
from PIL import Image

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import sheetpic


@pytest.fixture
def app():
    instance = sheetpic.SheetPicApp.__new__(sheetpic.SheetPicApp)
    instance.T = sheetpic.LANG_MAP['zh']
    instance.is_running = True
    instance.logs = []
    instance.log = instance.logs.append
    instance.root = SimpleNamespace(after=lambda _delay, fn, *args: fn(*args))
    return instance


@pytest.mark.parametrize(('url', 'expected'), [
    ('https://images.example/p.jpg?width=300&object=42%2F7&download=1#img',
     'https://images.example/p.jpg?object=42%2F7&download=1#img'),
    ('https://images.example/p.jpg?x-oss-process=image/resize,w_300&object=42',
     'https://images.example/p.jpg?object=42'),
    ('https://images.example/p.jpg?imageView2/2/w/200&object=42',
     'https://images.example/p.jpg?object=42'),
    ('https://images.example/p.jpg!200x200?width=300&height=200',
     'https://images.example/p.jpg'),
    ('https://images.example/p.jpg?12345', 'https://images.example/p.jpg'),
])
def test_clean_url_preserves_other_parameters(app, url, expected):
    assert app.clean_url(url) == expected


@pytest.mark.parametrize('query', [
    'width=300&Signature=a%2Fb%3D',
    'x-oss-process=image/resize,w_300&OSSAccessKeyId=key&Signature=a%2Fb',
    'width=300&X-Amz-Signature=abc',
    'width=300&token=abc',
    'width=300&q-sign-algorithm=sha1&q-signature=abc',
    'width=300&X-Goog-Signature=abc',
])
def test_clean_url_preserves_signed_url_exactly(app, query):
    url = 'https://images.example/p.jpg!200x200?' + query
    assert app.clean_url(url) == url


def image_response():
    payload = BytesIO()
    Image.new('RGB', (30, 20), 'red').save(payload, format='PNG')
    return SimpleNamespace(status_code=200, content=payload.getvalue(), headers={})


@pytest.mark.parametrize('failed_response', [
    SimpleNamespace(status_code=403, content=b'Forbidden', headers={}),
    SimpleNamespace(status_code=200, content=b'<html>Access denied</html>', headers={}),
])
def test_download_falls_back_to_original_url(app, monkeypatch, failed_response):
    original = 'https://images.example/p.png?width=300&object=42'
    cleaned = 'https://images.example/p.png?object=42'
    calls = []

    def get(url, **kwargs):
        calls.append(url)
        return failed_response if url == cleaned else image_response()

    monkeypatch.setattr(sheetpic.requests, 'get', get)
    ok, result = app.download_to_bytesio(original)

    assert ok
    assert calls == [cleaned, original]
    assert Image.open(result).format == 'JPEG'
    assert app.T['log_embed_url_fallback'].format(original[:80]) in app.logs


def test_download_fallback_returns_original_error_when_both_fail(app, monkeypatch):
    original = 'https://images.example/p.png?width=300&object=42'
    cleaned = 'https://images.example/p.png?object=42'
    calls = []

    def get(url, **kwargs):
        calls.append(url)
        return SimpleNamespace(status_code=403, content=b'Forbidden', headers={})

    monkeypatch.setattr(sheetpic.requests, 'get', get)
    ok, reason = app.download_to_bytesio(original)

    assert not ok
    assert calls == [cleaned, original]
    assert 'HTTP 403' in reason
    assert reason.count(original[:50]) == 1


def test_download_handles_malformed_url_value_error(app):
    ok, reason = app.download_to_bytesio('http://[bad/p.png')
    assert not ok
    assert '[无效URL]' in reason


def test_extract_skips_malformed_url_without_crashing(app, tmp_path, monkeypatch):
    class Widget:
        def __init__(self):
            self.options = {}

        def config(self, **kwargs):
            self.options.update(kwargs)

    value = lambda v: SimpleNamespace(get=lambda: v)
    app.file_path = 'Clipboard'
    app.wb = None
    app.ws = None
    app.header_row = 0
    app.df = pd.DataFrame({
        '条码': ['BAD01', 'OK01'],
        '链接': ['http://[bad/p.png', 'https://images.example/ok.png'],
    })
    app.sorted_img_cols = [{'idx': 1, 'type': 'url'}]
    app.entry_dest = value(str(tmp_path))
    app.combo_code = value('条码 (A)')
    app.combo_img = value('★')
    app.progress = {}
    app.lbl_status = Widget()
    app.btn_run = Widget()
    app.btn_stop = Widget()
    app.btn_retry = Widget()
    app._get_extract_image_options = lambda: {}
    app._open_folder = lambda _path: None
    downloaded = []
    app.download_url = lambda url, base, out_dir, *_args: (downloaded.append((url, base)) or True, 'OK')
    monkeypatch.setattr(sheetpic.messagebox, 'showinfo', lambda *_args, **_kwargs: None)

    app.run_extract_process()

    assert downloaded == [('https://images.example/ok.png', 'OK01')]
    assert any('[无效URL]' in line and 'BAD01' in line for line in app.logs)
    assert app.lbl_status.options['text'] == 'Done'


def test_download_uses_signed_url_unchanged(app, monkeypatch):
    url = 'https://images.example/p.png?width=300&Signature=a%2Fb'
    calls = []

    def get(request_url, **kwargs):
        calls.append(request_url)
        return image_response()

    monkeypatch.setattr(sheetpic.requests, 'get', get)
    assert app.download_to_bytesio(url)[0]
    assert calls == [url]


def test_download_reports_dns_cause_without_hiding_it_behind_url(app, monkeypatch):
    def get(url, **kwargs):
        try:
            raise socket.gaierror(-2, 'Name or service not known')
        except socket.gaierror as cause:
            raise requests.exceptions.ConnectionError('Max retries exceeded: ' + url) from cause

    monkeypatch.setattr(sheetpic.requests, 'get', get)
    ok, reason = app.download_to_bytesio('https://images.example/' + 'a' * 300)
    assert not ok
    assert 'gaierror' in reason
    assert 'Name or service not known' in reason


def test_download_retries_timeout_then_succeeds(app, monkeypatch):
    calls = []

    def get(url, **kwargs):
        calls.append(url)
        if len(calls) == 1:
            raise requests.exceptions.Timeout()
        return image_response()

    monkeypatch.setattr(sheetpic.requests, 'get', get)
    assert app.download_to_bytesio('https://images.example/p.png')[0]
    assert len(calls) == 2


def test_embed_reports_row_and_stage_and_marks_all_failed(app, tmp_path):
    class Widget:
        def __init__(self):
            self.options = {}

        def config(self, **kwargs):
            self.options.update(kwargs)

    value = lambda v: SimpleNamespace(get=lambda: v)
    app.file_path = 'Clipboard'
    app.header_row = 0
    app.df = pd.DataFrame({
        '链接': ['https://images.example/1.png', 'https://images.example/2.png', None],
        '条码': ['A001', 'A002', 'A003'],
    })
    app.embed_url_col_idx = 0
    app.embed_sku_col_idx = 1
    app.entry_dest = value(str(tmp_path))
    app.entry_max_dim = value('500')
    app.var_original = value(True)
    app.var_write_original = value(False)
    app.progress = {}
    app.lbl_status = Widget()
    app.btn_run = Widget()
    app.btn_stop = Widget()

    def download(url, *args):
        if url.endswith('1.png'):
            return False, 'HTTP 403 Forbidden'
        return True, BytesIO(b'invalid image buffer')

    app.download_to_bytesio = download
    app.run_embed_process()

    assert any('Excel第 2 行' in line and 'A001' in line and 'HTTP 403' in line
               for line in app.logs)
    assert any('Excel第 3 行' in line and 'A002' in line and '[嵌入失败]' in line
               for line in app.logs)
    assert any('Excel第 4 行' in line and 'A003' in line and '[无URL]' in line
               for line in app.logs)
    assert app.lbl_status.options['text'] == app.T['embed_status_failed']
    assert any('嵌入成功: 0' in line and '失败: 3' in line for line in app.logs)
    wb = openpyxl.load_workbook(tmp_path / 'Clipboard_Embedded.xlsx')
    try:
        assert wb.active['C2'].value == app.T['msg_dl_fail']
        assert '[嵌入失败]' in wb.active['C3'].value
        assert wb.active['C4'].value == app.T['msg_dl_skip']
    finally:
        wb.close()
    assert not any('[无效URL]' in line for line in app.logs)


def test_embed_partial_failure_progress_empty_sku_and_invalid_url(app, tmp_path, monkeypatch):
    class Widget:
        def __init__(self):
            self.options = {}
            self.texts = []

        def config(self, **kwargs):
            self.options.update(kwargs)
            if 'text' in kwargs:
                self.texts.append(kwargs['text'])

    class Progress(dict):
        def __init__(self):
            super().__init__()
            self.values = []

        def __setitem__(self, key, val):
            super().__setitem__(key, val)
            if key == 'value':
                self.values.append(val)

    value = lambda v: SimpleNamespace(get=lambda: v)
    app.file_path = 'Clipboard'
    app.header_row = 0
    app.df = pd.DataFrame({
        '链接': [
            'https://images.example/ok.png',
            'https://images.example/403.png',
            'not-a-url',
            None,
        ],
        '条码': ['A001', 'A002', 'A003', None],
    })
    app.embed_url_col_idx = 0
    app.embed_sku_col_idx = 1
    app.entry_dest = value(str(tmp_path))
    app.entry_max_dim = value('500')
    app.var_original = value(True)
    app.var_write_original = value(False)
    app.progress = Progress()
    app.lbl_status = Widget()
    app.btn_run = Widget()
    app.btn_stop = Widget()
    app._open_folder = lambda _path: None
    dialog_titles = []
    monkeypatch.setattr(
        sheetpic.messagebox,
        'showinfo',
        lambda title, _msg: dialog_titles.append(title),
    )

    def get(url, **kwargs):
        if url.endswith('ok.png'):
            return image_response()
        return SimpleNamespace(status_code=403, content=b'Forbidden', headers={})

    monkeypatch.setattr(sheetpic.requests, 'get', get)
    app.run_embed_process()

    # Progress must never jump backward from total to 1 between download and embed phases.
    assert app.progress.values == sorted(app.progress.values)
    assert app.lbl_status.options['text'] == app.T['embed_status_partial']
    assert dialog_titles == [app.T['embed_status_partial']]

    # Row 3 (HTTP 403): no duplicated ❌ icon or duplicated URL.
    row3_logs = [line for line in app.logs if 'Excel第 3 行' in line]
    assert len(row3_logs) == 1
    assert 'A002' in row3_logs[0] and 'HTTP 403' in row3_logs[0]
    assert row3_logs[0].count('❌') == 1
    assert row3_logs[0].count('https://images.example/403.png') == 1

    # Row 4 (invalid URL): logged once with real Excel row and marked [无效URL].
    invalid_logs = [line for line in app.logs if 'not-a-url' in line]
    assert len(invalid_logs) == 1
    assert 'Excel第 4 行' in invalid_logs[0] and 'A003' in invalid_logs[0]

    # Row 5 (blank SKU & None URL): SKU falls back to '-', marked [无URL].
    assert any('Excel第 5 行' in line and '(SKU/ID: -)' in line and '[无URL]' in line
               for line in app.logs)

    wb = openpyxl.load_workbook(tmp_path / 'Clipboard_Embedded.xlsx')
    try:
        assert wb.active['C3'].value == app.T['msg_dl_fail']
        assert wb.active['C4'].value == app.T['msg_dl_invalid']
        assert wb.active['C5'].value == app.T['msg_dl_skip']
    finally:
        wb.close()
