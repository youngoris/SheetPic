"""Unified HTTP image downloader with Session pooling, URL fallback, streaming limits, and dedup cache."""
from io import BytesIO
import os
import re
import tempfile
import threading
import time
from urllib.parse import unquote, urlsplit, urlunsplit

from .image_ops import (
    EMBED_BG_WHITE,
    EXTRACT_BG_ORIGINAL,
    EXTRACT_SHAPE_ORIGINAL,
    _extract_options_require_processing,
    _prepare_embed_image_bytes,
    _prepare_extract_image_bytes,
    detect_image_extension,
    is_likely_non_image_payload,
)
from .lazy import PILImage, requests

MAX_FILE_SIZE = 50 * 1024 * 1024  # 50MB
EXTRACT_TIMEOUT_RETRIES = 2
EMBED_TIMEOUT_RETRIES = 1
TRANSIENT_HTTP_STATUSES = {429, 500, 502, 503, 504}
DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
}

_SIGNED_KEYS = {
    'signature', 'sig', 'sign', 'token', 'auth', 'authorization',
    'auth_key', 'ossaccesskeyid', 'accesskeyid', 'policy',
    'q-signature', 'q-sign-algorithm', 'q-ak', 'q-sign-time',
}
_RESIZE_KEYS = {
    'width', 'height', 'w', 'h', 'size', 'resize', 'quality',
    'format', 'x-oss-process',
}


def clean_url(url, log_cb=None):
    """Strip CDN thumbnail resize parameters while preserving signed URLs & other params."""
    original = url
    parts = urlsplit(url)
    query_parts = parts.query.split('&') if parts.query else []
    keys = {unquote(part.split('=', 1)[0]).lower() for part in query_parts}
    if keys & _SIGNED_KEYS or any(
        key.startswith(('x-amz-', 'x-oss-', 'x-goog-', 'q-sign')) and key != 'x-oss-process'
        for key in keys
    ):
        return original

    kept_query = []
    for part in query_parts:
        key = unquote(part.split('=', 1)[0]).lower()
        if key in _RESIZE_KEYS or key.startswith('imageview2/'):
            continue
        if len(query_parts) == 1 and part.isdigit():
            continue
        kept_query.append(part)

    cleaned = urlunsplit((
        parts.scheme,
        parts.netloc,
        re.sub(r'!\d+x\d+', '', parts.path),
        '&'.join(kept_query),
        parts.fragment,
    ))
    if cleaned != original and log_cb:
        log_cb(f"URL clean: {original[:60]}... -> {cleaned[:60]}...")
    return cleaned


def parse_content_length(header_val):
    """Safely parse Content-Length header without raising ValueError on malformed values."""
    if header_val is None:
        return 0
    try:
        val = int(str(header_val).strip())
        return val if val > 0 else 0
    except (ValueError, TypeError):
        return 0


def extract_deepest_exception(exc):
    """Walk chained exceptions to surface DNS/proxy/socket root cause."""
    cause = exc
    seen = set()
    while id(cause) not in seen:
        seen.add(id(cause))
        nested = getattr(cause, 'reason', None) or cause.__cause__ or cause.__context__
        if not isinstance(nested, BaseException):
            break
        cause = nested
    return f"{type(cause).__name__}: {cause}"


def remove_file_quietly(path):
    if not path:
        return
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def write_file_atomic(path, data):
    """Write bytes atomically via `.part` temp file + os.replace."""
    temp_path = path + ".part"
    remove_file_quietly(temp_path)
    try:
        with open(temp_path, "wb") as f:
            f.write(data)
        os.replace(temp_path, path)
        return True
    except OSError:
        remove_file_quietly(temp_path)
        return False


def _requests_get_is_patched():
    """Return True when tests have monkeypatched requests.get or sheetpic.requests.get."""
    if 'get' in requests.__dict__:
        return True
    mod = requests._module
    if mod is not None:
        api = getattr(mod, 'api', None)
        if api is not None and getattr(mod, 'get', None) is not getattr(api, 'get', None):
            return True
    return False


class DiskImageCache:
    """Thread-safe disk-backed deduplication cache for processed Embed images.

    Avoids both duplicate downloads for repeated URLs and high RAM peaks when
    embedding thousands of rows.
    """

    def __init__(self):
        self._temp_dir = tempfile.TemporaryDirectory(prefix="sheetpic_cache_")
        self._lock = threading.Lock()
        self._entries = {}  # key -> (ok, path_or_error)
        self._inflight = {}  # key -> threading.Event
        self._counter = 0

    @property
    def dir_path(self):
        return self._temp_dir.name

    def get_or_fetch(self, key, fetcher):
        """Fetch once per unique key; concurrent callers wait for the single fetch."""
        with self._lock:
            if key in self._entries:
                return self._entries[key]
            event = self._inflight.get(key)
            if event is None:
                event = threading.Event()
                self._inflight[key] = event
                owner = True
            else:
                owner = False

        if not owner:
            event.wait()
            with self._lock:
                return self._entries.get(key, (False, "Stopped"))

        try:
            ok, payload = fetcher()
            if ok:
                if isinstance(payload, BytesIO):
                    raw = payload.getvalue()
                elif isinstance(payload, (bytes, bytearray)):
                    raw = bytes(payload)
                elif isinstance(payload, str) and os.path.exists(payload):
                    result = (True, payload)
                    with self._lock:
                        self._entries[key] = result
                    return result
                else:
                    result = (True, payload)
                    with self._lock:
                        self._entries[key] = result
                    return result

                ext = detect_image_extension(raw, default=".jpg")
                with self._lock:
                    self._counter += 1
                    idx = self._counter
                file_path = os.path.join(self._temp_dir.name, f"img_{idx}{ext}")
                with open(file_path, "wb") as f:
                    f.write(raw)
                result = (True, file_path)
            else:
                result = (False, payload)

            with self._lock:
                self._entries[key] = result
            return result
        finally:
            with self._lock:
                ev = self._inflight.pop(key, None)
            if ev is not None:
                ev.set()

    def cleanup(self):
        try:
            self._temp_dir.cleanup()
        except Exception:
            pass


class ImageDownloader:
    """Pooled, cancellation-aware HTTP image downloader for Extract & Embed."""

    def __init__(
        self,
        translations,
        is_running_fn=None,
        cancel_event=None,
        log_cb=None,
        max_file_size=MAX_FILE_SIZE,
        timeout=10,
        pool_size=16,
        backoff_base=0.2,
    ):
        self.T = translations
        self._is_running_fn = is_running_fn
        self._cancel_event = cancel_event
        self._log_cb = log_cb
        self.max_file_size = max_file_size
        self.timeout = timeout
        self.pool_size = pool_size
        self.backoff_base = backoff_base
        self._session = None
        self._session_lock = threading.Lock()

    def is_running(self):
        if self._cancel_event is not None and self._cancel_event.is_set():
            return False
        if self._is_running_fn is not None:
            return bool(self._is_running_fn())
        return True

    def _sleep_backoff(self, attempt):
        if self.backoff_base <= 0:
            return
        delay = self.backoff_base * (2 ** attempt)
        if self._cancel_event is not None:
            self._cancel_event.wait(delay)
        else:
            time.sleep(delay)

    def _get_session(self):
        if self._session is None:
            with self._session_lock:
                if self._session is None:
                    sess = requests.Session()
                    try:
                        from requests.adapters import HTTPAdapter
                        adapter = HTTPAdapter(
                            pool_connections=self.pool_size,
                            pool_maxsize=self.pool_size,
                        )
                        sess.mount("http://", adapter)
                        sess.mount("https://", adapter)
                    except Exception:
                        pass
                    self._session = sess
        return self._session

    def close(self):
        with self._session_lock:
            if self._session is not None:
                try:
                    self._session.close()
                except Exception:
                    pass
                self._session = None

    def _http_get(self, url, stream=True):
        kwargs = {
            "headers": DEFAULT_HEADERS,
            "timeout": self.timeout,
        }
        if stream:
            kwargs["stream"] = True
        if _requests_get_is_patched():
            return requests.get(url, **kwargs)
        return self._get_session().get(url, **kwargs)

    def _read_response_bytes(self, response, label):
        cl = parse_content_length(response.headers.get("Content-Length"))
        if cl > self.max_file_size:
            return False, self.T['msg_too_large'].format(label, cl // 1024 // 1024), None

        if hasattr(response, "iter_content"):
            chunks = []
            written = 0
            for chunk in response.iter_content(8192):
                if not self.is_running():
                    return False, "Stopped", None
                if not chunk:
                    continue
                written += len(chunk)
                if written > self.max_file_size:
                    return False, self.T['msg_too_large'].format(label, written // 1024 // 1024), None
                chunks.append(chunk)
            data = b"".join(chunks)
        else:
            data = response.content or b""
            if len(data) > self.max_file_size:
                return False, self.T['msg_too_large'].format(label, len(data) // 1024 // 1024), None

        return True, "OK", data

    def _fetch_bytes_once(self, url, label, max_retries=2, require_valid_image=False):
        """Fetch raw image bytes for a single URL with retries and streaming limits."""
        if not self.is_running():
            return False, "Stopped", None, None

        for attempt in range(max_retries + 1):
            if not self.is_running():
                return False, "Stopped", None, None
            response = None
            try:
                response = self._http_get(url, stream=True)
                if not self.is_running():
                    return False, "Stopped", None, None

                status = response.status_code
                if status == 200:
                    ct = (response.headers.get("Content-Type") or "").lower()
                    ok, msg, data = self._read_response_bytes(response, label)
                    if not ok:
                        return False, msg, None, ct
                    if not data:
                        if attempt < max_retries:
                            self._sleep_backoff(attempt)
                            continue
                        return False, self.T['msg_err'].format(label, "Empty download"), None, ct
                    if is_likely_non_image_payload(data, ct):
                        return False, self.T['msg_bad_image'].format(label, f"Non-image response ({ct or 'unknown'})"), None, ct
                    return True, "OK", data, ct
                if status == 404:
                    return False, self.T['msg_404'].format(label), None, None
                if status in TRANSIENT_HTTP_STATUSES and attempt < max_retries:
                    self._sleep_backoff(attempt)
                    continue
                return False, self.T['msg_err'].format(label, f"HTTP {status}"), None, None
            except requests.exceptions.Timeout:
                if attempt < max_retries:
                    self._sleep_backoff(attempt)
                    continue
                return False, self.T['msg_timeout'].format(label), None, None
            except requests.exceptions.SSLError as e:
                return False, self.T['msg_ssl_err'].format(label, str(e)[:80]), None, None
            except requests.exceptions.ConnectionError as e:
                detail = extract_deepest_exception(e)
                return False, self.T['msg_conn_err'].format(label, detail[:240]), None, None
            except Exception as e:
                if attempt == 0 and max_retries > 0:
                    self._sleep_backoff(attempt)
                    continue
                return False, self.T['msg_err'].format(label, f"{type(e).__name__}: {str(e)[:60]}"), None, None
            finally:
                close_fn = getattr(response, "close", None)
                if callable(close_fn):
                    try:
                        close_fn()
                    except Exception:
                        pass

        return False, self.T['msg_err'].format(label, "Max retries exceeded"), None, None

    def save_processed_extract_image(self, image_data, filename_base, out_dir, options):
        """Decode image bytes, apply extract background/shape transforms, and write atomically."""
        try:
            pil_img = PILImage.open(BytesIO(image_data))
            pil_img.load()
            buf, ext = _prepare_extract_image_bytes(
                pil_img,
                bg_mode=options.get('bg_mode', EXTRACT_BG_ORIGINAL),
                shape=options.get('shape', EXTRACT_SHAPE_ORIGINAL),
                add_border=bool(options.get('add_border')),
            )
        except Exception as e:
            return False, self.T['msg_bad_image'].format(filename_base, str(e)[:60])

        path = os.path.join(out_dir, filename_base + ext)
        if not write_file_atomic(path, buf.getvalue()):
            return False, self.T['msg_err'].format(filename_base, "Could not write file")
        return True, "OK"

    def download_extract_file(self, url, filename_base, out_dir, extract_options=None):
        """Download URL to `out_dir/filename_base.<ext>` with URL fallback & atomic write."""
        if not self.is_running():
            return False, "Stopped"

        original_url = url
        try:
            cleaned_url = clean_url(original_url, log_cb=self._log_cb)
        except ValueError as e:
            return False, self.T['msg_invalid_url'].format(filename_base, str(e))

        candidates = list(dict.fromkeys((cleaned_url, original_url)))
        process_image = _extract_options_require_processing(extract_options)
        last_msg = self.T['msg_err'].format(filename_base, "Download failed")

        for index, candidate in enumerate(candidates):
            if not self.is_running():
                return False, "Stopped"
            ok, msg, data, ct = self._fetch_bytes_once(
                candidate,
                label=filename_base,
                max_retries=EXTRACT_TIMEOUT_RETRIES,
            )
            if ok:
                if process_image:
                    ok_save, save_msg = self.save_processed_extract_image(
                        data, filename_base, out_dir, extract_options
                    )
                    if ok_save:
                        return True, "OK"
                    last_msg = save_msg
                else:
                    ext = detect_image_extension(data, content_type=ct, default=".jpg")
                    path = os.path.join(out_dir, filename_base + ext)
                    if write_file_atomic(path, data):
                        return True, "OK"
                    return False, self.T['msg_err'].format(filename_base, "Could not write file")
            else:
                if not self.is_running():
                    return False, "Stopped"
                last_msg = msg

            if index + 1 < len(candidates) and self._log_cb:
                self._log_cb(self.T.get('log_extract_url_fallback', self.T['log_embed_url_fallback']))

        return False, last_msg

    def download_embed_bytes(self, url, max_dim=None, bg_mode=EMBED_BG_WHITE):
        """Download URL with signed-URL protection & fallback, returning processed BytesIO."""
        if not self.is_running():
            return False, "Stopped"

        original_url = url
        try:
            cleaned_url = clean_url(original_url, log_cb=self._log_cb)
        except ValueError as e:
            return False, self.T['msg_invalid_url'].format(original_url[:50], str(e))

        candidates = list(dict.fromkeys((cleaned_url, original_url)))
        last_result = self.T['msg_err'].format(original_url[:50], "Download failed")

        for index, candidate in enumerate(candidates):
            if not self.is_running():
                return False, "Stopped"
            ok, msg, data, _ct = self._fetch_bytes_once(
                candidate,
                label=candidate[:50],
                max_retries=EMBED_TIMEOUT_RETRIES,
            )
            if ok:
                try:
                    pil_img = PILImage.open(BytesIO(data))
                    pil_img.load()
                    return True, _prepare_embed_image_bytes(pil_img, max_dim, bg_mode)
                except Exception as e:
                    last_result = self.T['msg_bad_image'].format(candidate[:50], str(e)[:60])
            else:
                if not self.is_running():
                    return False, "Stopped"
                last_result = msg

            if index + 1 < len(candidates) and self._log_cb:
                self._log_cb(self.T['log_embed_url_fallback'].format(original_url[:80]))

        return False, last_result
