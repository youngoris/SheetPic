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
    assert app.T['log_embed_url_fallback'] in app.logs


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
