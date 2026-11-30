"""Atomic settings persistence and SQLite-backed URL library storage."""
import json
import os
import sqlite3
import threading

URL_LIBRARY_CONFIG_KEY = "url_library"
URL_LIBRARY_RECORDS_CONFIG_KEY = "url_library_records"
URL_LIBRARY_FIELDS_CONFIG_KEY = "url_library_fields"
URL_LIBRARY_SELECTED_FIELDS_CONFIG_KEY = "url_library_selected_fields"

DEFAULT_DATA_DIR = os.path.join(os.path.expanduser("~"), ".sheetpic")
DEFAULT_SETTINGS_PATH = os.path.join(DEFAULT_DATA_DIR, "settings.json")
DEFAULT_LIBRARY_DB_PATH = os.path.join(DEFAULT_DATA_DIR, "url_library.db")
LEGACY_CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".sheetpic_config")


def atomic_write_json(path, data):
    """Write JSON atomically via temp file + os.replace to prevent corruption."""
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    tmp_path = f"{path}.{os.getpid()}.{threading.get_ident()}.tmp"
    try:
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
            f.flush()
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        os.replace(tmp_path, path)
    except Exception:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass
        raise


def load_json_file(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}


class SettingsStore:
    """Lightweight user preference storage separated from the URL library."""

    def __init__(self, settings_path=DEFAULT_SETTINGS_PATH, legacy_path=LEGACY_CONFIG_PATH):
        self.settings_path = settings_path
        self.legacy_path = legacy_path
        self._cache = None

    def load(self):
        if self._cache is not None:
            return dict(self._cache)
        cfg = load_json_file(self.settings_path)
        if not cfg and self.legacy_path and os.path.exists(self.legacy_path):
            legacy = load_json_file(self.legacy_path)
            if "lang" in legacy:
                cfg["lang"] = legacy["lang"]
                try:
                    atomic_write_json(self.settings_path, cfg)
                except OSError:
                    pass
        self._cache = dict(cfg)
        return dict(cfg)

    def get(self, key, default=None):
        return self.load().get(key, default)

    def set(self, key, value):
        cfg = self.load()
        cfg[key] = value
        self._cache = dict(cfg)
        atomic_write_json(self.settings_path, cfg)


class UrlLibraryStore:
    """SQLite-backed SKU/barcode -> image URL & product fields repository.

    Stores each product record once in `items` and maps multiple codes (SKU,
    barcode, product ID) via `codes(code -> item_id)` to avoid record
    duplication and make incremental updates & field-selection changes O(1).
    """

    def __init__(self, db_path=DEFAULT_LIBRARY_DB_PATH, legacy_path=LEGACY_CONFIG_PATH):
        self.db_path = db_path
        self.legacy_path = legacy_path
        self._lock = threading.Lock()
        self._ensure_schema()

    def _connect(self):
        parent = os.path.dirname(os.path.abspath(self.db_path))
        if parent:
            os.makedirs(parent, exist_ok=True)
        conn = sqlite3.connect(self.db_path)
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def _ensure_schema(self):
        with self._lock:
            with self._connect() as conn:
                conn.executescript(
                    """
                    CREATE TABLE IF NOT EXISTS items (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        url TEXT NOT NULL,
                        fields_json TEXT NOT NULL
                    );
                    CREATE TABLE IF NOT EXISTS codes (
                        code TEXT PRIMARY KEY,
                        item_id INTEGER NOT NULL,
                        FOREIGN KEY (item_id) REFERENCES items(id) ON DELETE CASCADE
                    );
                    CREATE INDEX IF NOT EXISTS idx_codes_item_id ON codes(item_id);
                    CREATE TABLE IF NOT EXISTS meta (
                        key TEXT PRIMARY KEY,
                        value TEXT NOT NULL
                    );
                    """
                )

    def migrate_from_legacy_if_needed(self, normalize_code, extract_url, normalize_field, json_safe):
        """One-time migration from legacy ~/.sheetpic_config JSON file."""
        if not self.legacy_path or not os.path.exists(self.legacy_path):
            return False
        with self._lock:
            with self._connect() as conn:
                row = conn.execute(
                    "SELECT value FROM meta WHERE key = 'migrated_legacy'"
                ).fetchone()
                if row is not None:
                    return False
                existing_count = conn.execute("SELECT COUNT(*) FROM codes").fetchone()[0]
                if existing_count > 0:
                    conn.execute(
                        "INSERT OR REPLACE INTO meta(key, value) VALUES ('migrated_legacy', '1')"
                    )
                    return False

        legacy = load_json_file(self.legacy_path)
        raw_lib = legacy.get(URL_LIBRARY_CONFIG_KEY, {})
        raw_records = legacy.get(URL_LIBRARY_RECORDS_CONFIG_KEY, {})
        raw_fields = legacy.get(URL_LIBRARY_FIELDS_CONFIG_KEY, [])
        raw_selected = legacy.get(URL_LIBRARY_SELECTED_FIELDS_CONFIG_KEY, [])

        url_library = {}
        if isinstance(raw_lib, dict):
            for code, url in raw_lib.items():
                key = normalize_code(code)
                clean_url = extract_url(url)
                if key and clean_url:
                    url_library[key] = clean_url

        records = {}
        if isinstance(raw_records, dict):
            for code, rec in raw_records.items():
                key = normalize_code(code)
                if not key or not isinstance(rec, dict):
                    continue
                clean_rec = {}
                for field, val in rec.items():
                    fname = normalize_field(field)
                    if fname:
                        clean_rec[fname] = json_safe(val)
                if clean_rec:
                    records[key] = clean_rec

        fields = []
        seen_fields = set()
        if isinstance(raw_fields, list):
            for field in raw_fields:
                fname = normalize_field(field)
                if fname and fname not in seen_fields:
                    fields.append(fname)
                    seen_fields.add(fname)

        selected = []
        seen_selected = set()
        if isinstance(raw_selected, list):
            for field in raw_selected:
                fname = normalize_field(field)
                if fname and fname not in seen_selected and (not seen_fields or fname in seen_fields):
                    selected.append(fname)
                    seen_selected.add(fname)

        if url_library or fields:
            self.replace_all(url_library, records, fields, selected)

        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('migrated_legacy', '1')"
                )
        return bool(url_library)

    def load_all(self):
        """Return (url_library, records, field_names, selected_fields) in one DB read."""
        with self._lock:
            with self._connect() as conn:
                url_library = {}
                records = {}
                item_cache = {}
                rows = conn.execute(
                    """
                    SELECT c.code, i.id, i.url, i.fields_json
                    FROM codes c
                    JOIN items i ON c.item_id = i.id
                    """
                ).fetchall()
                for code, item_id, url, fields_json in rows:
                    url_library[code] = url
                    if item_id not in item_cache:
                        try:
                            parsed = json.loads(fields_json) if fields_json else {}
                            item_cache[item_id] = parsed if isinstance(parsed, dict) else {}
                        except json.JSONDecodeError:
                            item_cache[item_id] = {}
                    rec = item_cache[item_id]
                    if rec:
                        records[code] = rec

                meta_rows = dict(
                    conn.execute(
                        "SELECT key, value FROM meta WHERE key IN ('field_names', 'selected_fields')"
                    ).fetchall()
                )
                field_names = self._decode_list(meta_rows.get("field_names"))
                selected_fields = self._decode_list(meta_rows.get("selected_fields"))
                if field_names:
                    allowed = set(field_names)
                    selected_fields = [f for f in selected_fields if f in allowed]
                return url_library, records, field_names, selected_fields

    def upsert_entries(self, entries, field_names, selected_fields):
        """Upsert a batch of `(codes_list, url, record_dict)` entries atomically."""
        with self._lock:
            with self._connect() as conn:
                cur = conn.cursor()
                for row_codes, url, record in entries:
                    if not row_codes or not url:
                        continue
                    fields_json = json.dumps(record or {}, ensure_ascii=False)
                    cur.execute(
                        "INSERT INTO items(url, fields_json) VALUES (?, ?)",
                        (url, fields_json),
                    )
                    item_id = cur.lastrowid
                    cur.executemany(
                        "INSERT OR REPLACE INTO codes(code, item_id) VALUES (?, ?)",
                        [(code, item_id) for code in row_codes],
                    )
                cur.execute(
                    "DELETE FROM items WHERE id NOT IN (SELECT DISTINCT item_id FROM codes)"
                )
                cur.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('field_names', ?)",
                    (json.dumps(list(field_names), ensure_ascii=False),),
                )
                cur.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('selected_fields', ?)",
                    (json.dumps(list(selected_fields), ensure_ascii=False),),
                )

    def replace_all(self, url_library, records, field_names, selected_fields):
        """Replace all entries cleanly (deduplicating identical (url, record) payloads)."""
        grouped = {}
        for code, url in (url_library or {}).items():
            rec = (records or {}).get(code, {})
            key = (url, json.dumps(rec, ensure_ascii=False, sort_keys=True))
            grouped.setdefault(key, []).append((code, rec))

        with self._lock:
            with self._connect() as conn:
                cur = conn.cursor()
                cur.execute("DELETE FROM codes")
                cur.execute("DELETE FROM items")
                for (url, fields_json), members in grouped.items():
                    cur.execute(
                        "INSERT INTO items(url, fields_json) VALUES (?, ?)",
                        (url, fields_json),
                    )
                    item_id = cur.lastrowid
                    cur.executemany(
                        "INSERT OR REPLACE INTO codes(code, item_id) VALUES (?, ?)",
                        [(code, item_id) for code, _ in members],
                    )
                cur.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('field_names', ?)",
                    (json.dumps(list(field_names or []), ensure_ascii=False),),
                )
                cur.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('selected_fields', ?)",
                    (json.dumps(list(selected_fields or []), ensure_ascii=False),),
                )

    def save_selected_fields(self, selected_fields):
        """Fast O(1) update of selected URL library fields without rewriting items."""
        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('selected_fields', ?)",
                    (json.dumps(list(selected_fields or []), ensure_ascii=False),),
                )

    def clear(self):
        with self._lock:
            with self._connect() as conn:
                conn.execute("DELETE FROM codes")
                conn.execute("DELETE FROM items")
                conn.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('field_names', '[]')"
                )
                conn.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('selected_fields', '[]')"
                )
                conn.execute(
                    "INSERT OR REPLACE INTO meta(key, value) VALUES ('migrated_legacy', '1')"
                )

    @staticmethod
    def _decode_list(raw):
        if not raw:
            return []
        try:
            val = json.loads(raw)
            return val if isinstance(val, list) else []
        except json.JSONDecodeError:
            return []
