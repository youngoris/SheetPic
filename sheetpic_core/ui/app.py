"""Main desktop Tkinter application controller (`SheetPicApp`)."""
import datetime
import json
import os
import platform
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
import urllib.request
import webbrowser

from ..downloader import (
    MAX_FILE_SIZE,
    ImageDownloader,
    _requests_get_is_patched,
    clean_url,
    remove_file_quietly,
    write_file_atomic,
)
from ..engines.embed import (
    DEFAULT_ROW_HEIGHT_PT,
    EmbedConfig,
    EmbedEngine,
    clamp_row_height,
    setup_new_workbook,
    setup_original_workbook,
)
from ..engines.extract import (
    ExtractConfig,
    ExtractEngine,
    extract_output_exists,
)
from ..export import export_failures_csv
from ..i18n import LANG_MAP, detect_system_lang
from ..image_ops import (
    EMBED_BG_TRANSPARENT,
    EMBED_BG_WHITE,
    EXTRACT_BG_ORIGINAL,
    EXTRACT_BG_WHITE,
    EXTRACT_SHAPE_ORIGINAL,
    EXTRACT_SHAPE_SQUARE,
    _extract_options_require_processing,
)
from ..lazy import column_index_from_string, get_column_letter, pd
from ..storage import (
    LEGACY_CONFIG_PATH,
    URL_LIBRARY_CONFIG_KEY,
    URL_LIBRARY_FIELDS_CONFIG_KEY,
    URL_LIBRARY_RECORDS_CONFIG_KEY,
    URL_LIBRARY_SELECTED_FIELDS_CONFIG_KEY,
    SettingsStore,
    UrlLibraryStore,
    atomic_write_json,
    load_json_file,
)
from ..table_loader import (
    _extract_http_url,
    _json_safe_value,
    _normalize_library_field_name,
    _normalize_lookup_code,
    combo_option_column_name,
    count_http_values,
    deduplicate_columns,
    detect_url_library_mapping_columns,
    find_robust_header,
    is_code_like_column_name,
    load_sheet_from_workbook,
    load_table_file,
    score_sku_column_name,
)
from ..updater import (
    UpdateError,
    UpdateInfo,
    check_for_update,
    detect_install_target,
    download_update_asset,
    launch_self_update,
)
from ..version import APP_VERSION, GITHUB_URL, is_newer_version
from .embed_tab import build_embed_tab
from .extract_tab import build_extract_tab
from .theme import COLORS, apply_ttk_style, get_fonts


def resource_path(relative_path):
    base_path = getattr(sys, '_MEIPASS', os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
    return os.path.join(base_path, relative_path)


def set_window_icon(root):
    if platform.system() != "Windows":
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(f"Andre.SheetPic.{APP_VERSION}")
    except Exception:
        pass

    icon_path = resource_path("icon.ico")
    if not os.path.exists(icon_path):
        return
    try:
        root.iconbitmap(default=icon_path)
    except tk.TclError:
        try:
            root.iconbitmap(icon_path)
        except tk.TclError:
            pass


def create_root():
    """Create a single Tk root and load tkdnd without recreating Tk (safe on Tcl 8.6 & Tcl 9)."""
    root = tk.Tk()
    try:
        from tkinterdnd2 import TkinterDnD
        root.TkdndVersion = TkinterDnD._require(root)
    except Exception:
        try:
            root.tk.call('package', 'require', 'tkdnd')
        except tk.TclError:
            pass
    return root


class SheetPicApp:
    CONFIG_PATH = LEGACY_CONFIG_PATH
    MAX_FILE_SIZE = MAX_FILE_SIZE
    _MAX_LOG_LINES = 5000

    def __init__(self, root, settings_store=None, library_store=None):
        self.root = root
        self._settings_store = settings_store or SettingsStore()
        self._library_store = library_store or UrlLibraryStore()
        self._library_store.migrate_from_legacy_if_needed(
            _normalize_lookup_code,
            _extract_http_url,
            _normalize_library_field_name,
            _json_safe_value,
        )

        self.setup_lang()
        self.root.title(f"{self.T['title']}  v{APP_VERSION}")
        self.root.configure(bg=COLORS['bg'])

        self.default_dir = os.path.join(os.path.expanduser("~"), "Desktop")
        self.file_path = None
        self.df = None
        self.wb = None
        self.ws = None
        self.selected_sheet = None
        self.header_row = 0
        self.cell_hyperlinks = {}
        self.is_running = False
        self.sheet_names = []
        self._ui_thread = threading.current_thread()
        self._ui_queue = queue.Queue()
        self._poll_after_id = None
        self._cancel_event = threading.Event()
        self._closing = False
        self._log_history = []
        self._scroll_wrapper = None
        self._scroll_canvas = None
        self._vscroll = None
        self._vscroll_visible = False
        self._canvas_window_id = None
        self._main_container = None
        self._latest_update = None

        # Extract state
        self.sorted_img_cols = []
        self.var_extract_bg = None
        self.var_extract_shape = None
        self.extract_failed_tasks = []
        self.extract_failures = []

        # Embed state
        self.embed_url_col_idx = 0
        self.embed_sku_col_idx = 0
        self.embed_url_cols = []
        self.embed_use_url_library = False
        self.embed_retry_context = None
        self.embed_failures = []
        self._url_library_combo_value = None
        self.var_img_bg = None
        self.var_original = None
        self.var_write_original = None
        self._saved_max_dim = "500"
        self._saved_row_height = str(int(DEFAULT_ROW_HEIGHT_PT))

        # Load entire URL library once from SQLite
        (
            self.url_library,
            self.url_library_records,
            self.url_library_field_names,
            self.url_library_selected_fields,
        ) = self._library_store.load_all()

        self.mode = 'extract'
        self.fonts = self.setup_style()
        self.setup_ui(center_window=True)
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self._start_ui_poller()
        self.root.after(2000, lambda: self.check_update(auto=True))

    # ==========================================
    # Thread-safe UI Queue
    # ==========================================

    def _start_ui_poller(self):
        if getattr(self, '_closing', False):
            return
        self._drain_ui_queue()
        try:
            self._poll_after_id = self.root.after(40, self._start_ui_poller)
        except (RuntimeError, tk.TclError):
            self._poll_after_id = None

    def _drain_ui_queue(self):
        q = getattr(self, '_ui_queue', None)
        if q is None:
            return
        processed = 0
        while processed < 100:
            try:
                fn, args = q.get_nowait()
            except queue.Empty:
                break
            processed += 1
            try:
                fn(*args)
            except (RuntimeError, tk.TclError):
                break

    def _dispatch_ui(self, fn, *args):
        """Schedule a callable on the Tk main thread (queued in GUI, direct via root.after in tests)."""
        if getattr(self, '_closing', False):
            return
        q = getattr(self, '_ui_queue', None)
        if q is not None:
            if getattr(self, '_ui_thread', None) is threading.current_thread():
                fn(*args)
            else:
                q.put((fn, args))
            return
        root = getattr(self, 'root', None)
        if root is not None:
            try:
                root.after(0, fn, *args)
            except (RuntimeError, tk.TclError):
                pass
        else:
            fn(*args)

    # ==========================================
    # 语言与持久化
    # ==========================================

    def setup_lang(self):
        saved = self._settings_store.get('lang') if hasattr(self, '_settings_store') else self._load_config().get('lang')
        if saved in LANG_MAP:
            self.lang = saved
            self.T = LANG_MAP[self.lang]
            return
        self.lang = self._detect_system_lang()
        self.T = LANG_MAP[self.lang]

    def _detect_system_lang(self):
        return detect_system_lang()

    def _load_config(self):
        return load_json_file(self.CONFIG_PATH)

    def _write_config(self, cfg):
        atomic_write_json(self.CONFIG_PATH, cfg)

    def _save_config(self, lang):
        if hasattr(self, '_settings_store') and self._settings_store is not None:
            self._settings_store.set('lang', lang)
        else:
            cfg = self._load_config()
            cfg['lang'] = lang
            self._write_config(cfg)

    def _save_url_library(self):
        if hasattr(self, '_library_store') and self._library_store is not None:
            self._library_store.replace_all(
                getattr(self, 'url_library', {}),
                getattr(self, 'url_library_records', {}),
                getattr(self, 'url_library_field_names', []),
                getattr(self, 'url_library_selected_fields', []),
            )
            return
        cfg = self._load_config()
        cfg[URL_LIBRARY_CONFIG_KEY] = getattr(self, 'url_library', {})
        cfg[URL_LIBRARY_RECORDS_CONFIG_KEY] = getattr(self, 'url_library_records', {})
        cfg[URL_LIBRARY_FIELDS_CONFIG_KEY] = getattr(self, 'url_library_field_names', [])
        cfg[URL_LIBRARY_SELECTED_FIELDS_CONFIG_KEY] = getattr(self, 'url_library_selected_fields', [])
        self._write_config(cfg)

    def _save_url_library_selected_fields_only(self):
        if hasattr(self, '_library_store') and self._library_store is not None:
            self._library_store.save_selected_fields(getattr(self, 'url_library_selected_fields', []))
        else:
            self._save_url_library()

    def switch_lang(self, lang):
        """Switch UI language live in place without restarting the process."""
        if lang == self.lang or lang not in LANG_MAP:
            return
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return

        # Snapshot current user-entered widget values before rebuilding container
        current_dest = self.entry_dest.get() if hasattr(self, 'entry_dest') else self.default_dir
        current_tab = self.mode
        if hasattr(self, 'entry_max_dim'):
            self._saved_max_dim = self.entry_max_dim.get() or "500"
        if hasattr(self, 'entry_row_height'):
            self._saved_row_height = self.entry_row_height.get() or str(int(DEFAULT_ROW_HEIGHT_PT))

        self.lang = lang
        self.T = LANG_MAP[lang]
        self._save_config(lang)
        self.root.title(f"{self.T['title']}  v{APP_VERSION}")

        # Rebuild UI container in place
        self.setup_ui(
            dest_dir=current_dest,
            restore_mode=current_tab,
            preserve_logs=True,
        )

        # Re-populate file path, sheet list, and column dropdowns if a table is loaded
        if self.file_path:
            display_name = "Clipboard Data" if self.file_path == "Clipboard" else os.path.basename(self.file_path)
            self.entry_path.delete(0, tk.END)
            self.entry_path.insert(0, display_name)
        if self.sheet_names:
            self._update_sheet_combo(self.selected_sheet)
        if self.df is not None and not self.df.empty:
            self.process_df()
        if self._latest_update:
            self._show_update(self._latest_update, prompt_immediately=False)

    # ==========================================
    # UI 构建
    # ==========================================

    def setup_style(self):
        return apply_ttk_style()

    def setup_ui(self, dest_dir=None, restore_mode=None, preserve_logs=False, center_window=False):
        if getattr(self, '_scroll_wrapper', None) is not None:
            self._scroll_wrapper.destroy()
            self._scroll_wrapper = None
            self._scroll_canvas = None
            self._vscroll = None
            self._vscroll_visible = False
            self._canvas_window_id = None
            self._main_container = None
        elif self._main_container is not None:
            self._main_container.destroy()
            self._main_container = None

        fonts = getattr(self, 'fonts', None) or get_fonts()
        self.fonts = fonts

        # === 菜单栏 ===
        menubar = tk.Menu(self.root)
        lang_menu = tk.Menu(menubar, tearoff=0)
        lang_menu.add_command(label="中文", command=lambda: self.switch_lang('zh'))
        lang_menu.add_command(label="English", command=lambda: self.switch_lang('en'))
        menubar.add_cascade(label=self.T['menu_lang'], menu=lang_menu)
        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label=self.T['menu_check_update'], command=lambda: self.check_update(auto=False))
        menubar.add_cascade(label=self.T['menu_help'], menu=help_menu)
        self.root.config(menu=menubar)

        # Adaptive viewport: stays borderless/no-scrollbar when content fits screen,
        # and automatically enables scrolling on very short screens or high DPI.
        wrapper = tk.Frame(self.root, bg=COLORS['bg'])
        wrapper.pack(fill='both', expand=True)
        self._scroll_wrapper = wrapper

        canvas = tk.Canvas(wrapper, bg=COLORS['bg'], bd=0, highlightthickness=0)
        vscroll = ttk.Scrollbar(wrapper, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=vscroll.set)
        canvas.pack(side='left', fill='both', expand=True)
        self._scroll_canvas = canvas
        self._vscroll = vscroll
        self._vscroll_visible = False

        container = tk.Frame(canvas, bg=COLORS['bg'])
        self._main_container = container
        self._canvas_window_id = canvas.create_window((0, 0), window=container, anchor='nw')
        canvas.bind('<Configure>', self._on_viewport_configure)
        container.bind('<Configure>', self._on_content_configure)
        self.root.bind_all('<MouseWheel>', self._on_mousewheel)
        self.root.bind_all('<Button-4>', self._on_mousewheel)
        self.root.bind_all('<Button-5>', self._on_mousewheel)

        # === card1: 数据来源 (共享) ===
        card1 = tk.Frame(container, bg=COLORS['card'], padx=14, pady=10)
        card1.pack(fill='x', padx=14, pady=(10, 4))
        tk.Label(
            card1,
            text=self.T['sec_source'],
            bg=COLORS['card'],
            fg=COLORS['text_sub'],
            font=fonts['small_bold'],
        ).pack(anchor='w', pady=(0, 4))
        row1 = tk.Frame(card1, bg=COLORS['card'])
        row1.pack(fill='x')
        self.entry_path = ttk.Entry(row1)
        self.entry_path.pack(side='left', fill='x', expand=True, padx=(0, 5), ipady=2)
        self._setup_dnd(self.entry_path)
        self.btn_browse = ttk.Button(row1, text=self.T['btn_browse'], width=10, command=self.select_file)
        self.btn_browse.pack(side='left', padx=2)
        self.btn_clip = ttk.Button(row1, text=self.T['btn_clip'], width=8, command=self.load_clipboard)
        self.btn_clip.pack(side='left')

        # 工作表选择 (xlsx/xls多Sheet)
        row_sheet = tk.Frame(card1, bg=COLORS['card'])
        row_sheet.pack(fill='x', pady=(6, 0))
        tk.Label(
            row_sheet,
            text=self.T['lbl_sheet'],
            bg=COLORS['card'],
            fg=COLORS['text'],
            font=fonts['small'],
            width=8,
            anchor='w',
        ).pack(side='left')
        self.combo_sheet = ttk.Combobox(row_sheet, state="disabled")
        self.combo_sheet.pack(side='left', fill='x', expand=True, padx=5, ipady=2)
        self.combo_sheet.bind('<<ComboboxSelected>>', self.on_sheet_changed)

        # 输出目录 (共享)
        row_dest = tk.Frame(card1, bg=COLORS['card'])
        row_dest.pack(fill='x', pady=(6, 0))
        tk.Label(
            row_dest,
            text=self.T['lbl_dest'],
            bg=COLORS['card'],
            fg=COLORS['text'],
            font=fonts['small'],
            width=8,
            anchor='w',
        ).pack(side='left')
        self.entry_dest = ttk.Entry(row_dest)
        self.entry_dest.insert(0, dest_dir if dest_dir is not None else self.default_dir)
        self.entry_dest.pack(side='left', fill='x', expand=True, padx=5, ipady=2)
        self.btn_dest = ttk.Button(row_dest, text=self.T['btn_dest'], width=6, command=self.select_folder)
        self.btn_dest.pack(side='left')

        # === Notebook: 两个 Tab ===
        self.notebook = ttk.Notebook(container)
        self.notebook.pack(fill='x', padx=14, pady=6)

        tab_extract = tk.Frame(self.notebook, bg=COLORS['card'], padx=14, pady=10)
        tab_embed = tk.Frame(self.notebook, bg=COLORS['card'], padx=14, pady=10)
        self.notebook.add(tab_extract, text=f"  {self.T['tab_extract']}  ")
        self.notebook.add(tab_embed, text=f"  {self.T['tab_embed']}  ")

        build_extract_tab(self, tab_extract)
        build_embed_tab(self, tab_embed)
        self.notebook.bind('<<NotebookTabChanged>>', self.on_tab_changed)

        # === 动作区 (共享) ===
        action_frame = tk.Frame(container, bg=COLORS['bg'])
        action_frame.pack(fill='x', padx=15, pady=4)
        self.progress = ttk.Progressbar(
            action_frame,
            orient="horizontal",
            mode="determinate",
            style="Green.Horizontal.TProgressbar",
        )
        self.progress.pack(fill='x', pady=(0, 4))
        self.lbl_status = tk.Label(
            action_frame,
            text=self.T['status_idle'],
            bg=COLORS['bg'],
            fg=COLORS['text_sub'],
            font=fonts['small'],
        )
        self.lbl_status.pack(anchor='e')
        btn_box = tk.Frame(action_frame, bg=COLORS['bg'])
        btn_box.pack(fill='x', pady=4)
        self.btn_run = ttk.Button(
            btn_box,
            text=self.T['btn_start'],
            style="Primary.TButton",
            command=self.start_thread,
            state='disabled',
        )
        self.btn_run.pack(side='left', fill='x', expand=True, padx=(0, 5), ipady=5)
        self.btn_retry = ttk.Button(
            btn_box,
            text=self.T['btn_retry_failed'],
            command=self.retry_failed,
            state='disabled',
        )
        self.btn_retry.pack(side='left', fill='x', expand=True, padx=5, ipady=5)
        self.btn_stop = ttk.Button(
            btn_box,
            text=self.T['btn_stop'],
            style="Danger.TButton",
            command=self.stop_thread,
            state='disabled',
        )
        self.btn_stop.pack(side='right', fill='x', expand=True, padx=(5, 0), ipady=5)

        # === 页脚 ===
        footer = tk.Frame(container, bg=COLORS['bg'])
        footer.pack(side='bottom', fill='x', padx=14, pady=6)
        tk.Label(
            footer,
            text=self.T['footer_text'].format(APP_VERSION),
            font=fonts['small'],
            bg=COLORS['bg'],
            fg=COLORS['text_sub'],
        ).pack(side='left')
        self.lbl_update = tk.Label(
            footer,
            text="",
            font=fonts['small_bold'],
            bg=COLORS['bg'],
            fg=COLORS['primary'],
            cursor="hand2",
        )
        self.lbl_update.pack(side='left', padx=(10, 0))
        lbl_link = tk.Label(
            footer,
            text="GitHub",
            font=fonts['small'],
            bg=COLORS['bg'],
            fg=COLORS['primary'],
            cursor="hand2",
        )
        lbl_link.pack(side='right')
        lbl_link.bind("<Button-1>", lambda _e: webbrowser.open(GITHUB_URL))

        # === 日志区 (只读 + 清空/导出失败工具栏) ===
        log_frame = tk.Frame(container, bg=COLORS['card'], bd=1, relief="flat")
        log_frame.pack(fill='both', expand=True, padx=14, pady=(4, 2))

        log_toolbar = tk.Frame(log_frame, bg=COLORS['card'], padx=8, pady=3)
        log_toolbar.pack(fill='x')
        self.btn_clear_log = ttk.Button(
            log_toolbar,
            text=self.T['btn_clear_log'],
            command=self.clear_log,
        )
        self.btn_clear_log.pack(side='right', padx=(5, 0))
        self.btn_export_failed = ttk.Button(
            log_toolbar,
            text=self.T['btn_export_failed'],
            command=self.export_failed_records,
            state='disabled',
        )
        self.btn_export_failed.pack(side='right')

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            width=60,
            height=5,
            font=fonts['mono'],
            bd=0,
            highlightthickness=0,
        )
        self.log_text.pack(fill='both', expand=True)
        self.log_text.configure(bg="#F5F5F5", fg="#444", padx=10, pady=6, state='disabled')

        if preserve_logs and self._log_history:
            self.log_text.configure(state='normal')
            self.log_text.insert(tk.END, "".join(self._log_history))
            self.log_text.see(tk.END)
            self.log_text.configure(state='disabled')
        else:
            self._log_history = []
            self.log(self.T['log_ready'])

        target_mode = restore_mode or 'extract'
        self.mode = target_mode
        if target_mode == 'embed':
            self.notebook.select(1)
        else:
            self.notebook.select(0)

        self._update_action_buttons_state()
        self._fit_window_to_content(center=center_window)

    def _sync_viewport_layout(self, viewport_w=None, viewport_h=None):
        canvas = getattr(self, '_scroll_canvas', None)
        container = getattr(self, '_main_container', None)
        win_id = getattr(self, '_canvas_window_id', None)
        if canvas is None or container is None or win_id is None:
            return
        if viewport_w is None:
            viewport_w = canvas.winfo_width()
        if viewport_h is None:
            viewport_h = canvas.winfo_height()
        if viewport_w <= 1 or viewport_h <= 1:
            return
        req_w = container.winfo_reqwidth()
        req_h = container.winfo_reqheight()
        target_w = max(viewport_w, req_w)
        target_h = max(viewport_h, req_h)
        canvas.itemconfigure(win_id, width=target_w, height=target_h)
        canvas.configure(scrollregion=(0, 0, target_w, target_h))
        needs_vscroll = req_h > viewport_h + 2
        if needs_vscroll and not self._vscroll_visible:
            self._vscroll.pack(side='right', fill='y')
            self._vscroll_visible = True
        elif not needs_vscroll and self._vscroll_visible:
            self._vscroll.pack_forget()
            self._vscroll_visible = False
            canvas.yview_moveto(0.0)

    def _on_viewport_configure(self, event):
        self._sync_viewport_layout(event.width, event.height)

    def _on_content_configure(self, _event=None):
        self._sync_viewport_layout()

    def _on_mousewheel(self, event):
        if not getattr(self, '_vscroll_visible', False) or self._scroll_canvas is None:
            return
        # Do not hijack scrolling from widgets that have their own scrollbars
        widget = getattr(event, 'widget', None)
        if widget in (getattr(self, 'log_text', None), getattr(self, 'list_url_fields', None)):
            return
        if getattr(event, 'num', None) == 4:
            self._scroll_canvas.yview_scroll(-1, 'units')
        elif getattr(event, 'num', None) == 5:
            self._scroll_canvas.yview_scroll(1, 'units')
        elif getattr(event, 'delta', 0):
            step = -1 if event.delta > 0 else 1
            self._scroll_canvas.yview_scroll(step, 'units')

    def _fit_window_to_content(self, center=False, allow_shrink=True):
        """Adapt window width, height, and minsize to actual content across all tabs."""
        container = getattr(self, '_main_container', None)
        if container is None:
            return
        self.root.update_idletasks()

        req_w = container.winfo_reqwidth()
        req_h = container.winfo_reqheight()
        if hasattr(self, 'notebook'):
            for tab_id in self.notebook.tabs():
                try:
                    tab_widget = self.root.nametowidget(tab_id)
                    req_w = max(req_w, tab_widget.winfo_reqwidth() + 40)
                except Exception:
                    pass

        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        max_w = max(520, int(screen_w * 0.92))
        max_h = max(520, screen_h - 96)

        base_min_w = 620 if platform.system() == "Darwin" else 600
        desired_w = max(req_w + 16, base_min_w)
        desired_h = req_h + 12

        needs_vscroll = desired_h > max_h
        final_w = min(desired_w + (18 if needs_vscroll else 0), max_w)
        final_h = min(desired_h, max_h)

        if not allow_shrink:
            cur_w = self.root.winfo_width()
            cur_h = self.root.winfo_height()
            if cur_w > 1:
                final_w = min(max(final_w, cur_w), max_w)
            if cur_h > 1:
                final_h = min(max(final_h, cur_h), max_h)

        # Reset minsize first so shrinking when switching languages works cleanly
        self.root.minsize(1, 1)
        if center:
            pos_x = max(0, (screen_w - final_w) // 2)
            pos_y = max(24, (screen_h - final_h) // 2 - 16)
            self.root.geometry(f"{final_w}x{final_h}+{pos_x}+{pos_y}")
        else:
            cur_x = self.root.winfo_x()
            cur_y = self.root.winfo_y()
            pos_x = max(0, min(cur_x, max(0, screen_w - final_w)))
            pos_y = max(24, min(cur_y, max(24, screen_h - final_h - 32)))
            self.root.geometry(f"{final_w}x{final_h}+{pos_x}+{pos_y}")

        min_w = min(desired_w + (18 if needs_vscroll else 0), max_w)
        min_h = min(desired_h, max_h)
        self.root.minsize(min_w, min_h)
        self.root.update_idletasks()
        self._sync_viewport_layout(final_w, final_h)
        # Re-sync once the window manager finishes applying geometry on initial map
        self.root.after(20, self._sync_viewport_layout)

    # ==========================================
    # 通用交互 & 拖拽
    # ==========================================

    def _setup_dnd(self, widget):
        """Enable drag-and-drop on a widget if tkinterdnd2 / tkdnd is available."""
        try:
            widget.drop_target_register('DND_Files')
            widget.dnd_bind('<<Drop>>', self._on_drop)
        except (tk.TclError, AttributeError):
            pass

    def _parse_drop_path(self, data):
        raw = (data or "").strip()
        if not raw:
            return None
        # Use Tcl splitlist if available to correctly handle braced paths with spaces
        try:
            parts = self.root.tk.splitlist(raw)
            for p in parts:
                if os.path.exists(p):
                    return p
        except Exception:
            pass
        if raw.startswith('{') and raw.endswith('}'):
            raw = raw[1:-1]
        if raw.startswith('"') and raw.endswith('"'):
            raw = raw[1:-1]
        if os.path.exists(raw):
            return raw
        if ' ' in raw:
            for part in raw.split():
                if os.path.exists(part):
                    return part
        return None

    def _on_drop(self, event):
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return
        path = self._parse_drop_path(event.data)
        if path:
            self._begin_load_file(path)

    def _begin_load_file(self, path):
        self.file_path = path
        self.entry_path.delete(0, tk.END)
        self.entry_path.insert(0, os.path.basename(path))
        self.combo_sheet.set('')
        self.combo_sheet['values'] = []
        self.combo_sheet.config(state='disabled')
        self.selected_sheet = None
        threading.Thread(target=self.analyze_data, args=(path,), daemon=True).start()

    def _set_source_controls_enabled(self, enabled):
        state = 'normal' if enabled else 'disabled'
        for attr in ('btn_browse', 'btn_clip', 'btn_dest', 'btn_import_url_lib', 'btn_clear_url_lib'):
            widget = getattr(self, attr, None)
            if widget is not None:
                try:
                    widget.config(state=state)
                except Exception:
                    pass
        combo_sheet = getattr(self, 'combo_sheet', None)
        if combo_sheet is not None:
            try:
                if enabled and len(getattr(self, 'sheet_names', [])) > 1:
                    combo_sheet.config(state='readonly')
                else:
                    combo_sheet.config(state='disabled')
            except Exception:
                pass

    def _update_action_buttons_state(self):
        self._update_run_button_state()
        self._update_retry_button_state()
        self._update_export_failed_button_state()

    def _update_run_button_state(self):
        if not hasattr(self, 'btn_run'):
            return
        if getattr(self, 'is_running', False):
            self.btn_run.config(state='disabled')
            return
        mode = getattr(self, 'mode', 'extract')
        if mode == 'extract':
            has_source = bool(getattr(self, 'sorted_img_cols', []))
        else:
            has_source = bool(getattr(self, 'embed_url_cols', [])) or bool(getattr(self, 'url_library', {}))
            has_source = has_source and self.df is not None and not self.df.empty
        self.btn_run.config(state='normal' if has_source else 'disabled')

    def _update_retry_button_state(self):
        if not hasattr(self, 'btn_retry'):
            return
        if getattr(self, 'is_running', False):
            self.btn_retry.config(state='disabled')
            return
        mode = getattr(self, 'mode', 'extract')
        if mode == 'extract':
            can_retry = bool(getattr(self, 'extract_failed_tasks', []))
        else:
            ctx = getattr(self, 'embed_retry_context', None)
            can_retry = bool(ctx and ctx.get('failed_rows'))
        self.btn_retry.config(state='normal' if can_retry else 'disabled')

    def _update_export_failed_button_state(self):
        if not hasattr(self, 'btn_export_failed'):
            return
        failures = self._get_current_mode_failures()
        self.btn_export_failed.config(state='normal' if failures else 'disabled')

    def _get_current_mode_failures(self):
        if getattr(self, 'mode', 'extract') == 'extract':
            return list(getattr(self, 'extract_failures', []) or [])
        return list(getattr(self, 'embed_failures', []) or [])

    def on_tab_changed(self, _event=None):
        tab = self.notebook.index(self.notebook.select())
        self.mode = 'extract' if tab == 0 else 'embed'
        self._update_action_buttons_state()

    def _update_sheet_combo(self, selected):
        self.combo_sheet['values'] = self.sheet_names
        if selected in self.sheet_names:
            self.combo_sheet.set(selected)
        elif self.sheet_names:
            self.combo_sheet.current(0)
        if len(self.sheet_names) > 1 and not self.is_running:
            self.combo_sheet.config(state='readonly')
        else:
            self.combo_sheet.config(state='disabled')

    def on_sheet_changed(self, _event=None):
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return
        name = self.combo_sheet.get()
        if not name or name not in self.sheet_names:
            return
        self.selected_sheet = name
        if self.wb and name in self.wb.sheetnames:
            self.ws = self.wb[name]
        self.log(f">>> Sheet: {name}")
        threading.Thread(
            target=self._reload_sheet_data,
            args=(self.wb, self.file_path, name),
            daemon=True,
        ).start()

    def _reload_sheet_data(self, wb=None, file_path=None, selected_sheet=None):
        wb = wb if wb is not None else self.wb
        file_path = file_path if file_path is not None else self.file_path
        if selected_sheet is None and hasattr(self, 'combo_sheet'):
            selected_sheet = self.combo_sheet.get()

        self._dispatch_ui(lambda: self.progress.config(mode='indeterminate'))
        self._dispatch_ui(lambda: self.progress.start(15))
        self.df = None
        self.header_row = 0
        self.cell_hyperlinks = {}
        try:
            loaded = load_sheet_from_workbook(wb, file_path, selected_sheet)
            self.ws = loaded.ws
            self.header_row = loaded.header_row
            self.cell_hyperlinks = loaded.cell_hyperlinks
            self.df = loaded.df
            if self.header_row > 0:
                hr = self.header_row
                self._dispatch_ui(self.log, self.T['log_header'].format(hr + 1))
        except Exception as e:
            self._dispatch_ui(self.log, f"❌ Error: {e}")

        self._dispatch_ui(self._reset_progress_bar)
        if self.df is not None and not self.df.empty:
            self.process_df()

    def _reset_progress_bar(self):
        try:
            self.progress.stop()
            self.progress.config(mode='determinate')
            self.progress['value'] = 0
        except Exception:
            pass

    def log(self, msg):
        if getattr(self, '_ui_thread', None) is not threading.current_thread():
            self._dispatch_ui(self.log, msg)
            return

        now = datetime.datetime.now().strftime("[%H:%M:%S]")
        line = f"{now} {msg}\n"
        history = getattr(self, '_log_history', None)
        if history is not None:
            history.append(line)
            if len(history) > self._MAX_LOG_LINES:
                del history[: len(history) - self._MAX_LOG_LINES]

        previous_state = None
        try:
            previous_state = self.log_text.cget('state')
        except (tk.TclError, AttributeError):
            pass
        try:
            if previous_state == 'disabled':
                self.log_text.configure(state='normal')
            self.log_text.insert(tk.END, line)
            self.log_text.see(tk.END)
        finally:
            if previous_state == 'disabled':
                try:
                    self.log_text.configure(state='disabled')
                except (tk.TclError, AttributeError):
                    pass

    def clear_log(self):
        self._log_history = []
        try:
            prev = self.log_text.cget('state')
            if prev == 'disabled':
                self.log_text.configure(state='normal')
            self.log_text.delete("1.0", tk.END)
            if prev == 'disabled':
                self.log_text.configure(state='disabled')
        except (tk.TclError, AttributeError):
            pass

    def export_failed_records(self):
        failures = self._get_current_mode_failures()
        if not failures:
            self.log(self.T['msg_no_failed_to_export'])
            return
        mode_tag = "extract" if self.mode == "extract" else "embed"
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        default_dir = self.entry_dest.get() if hasattr(self, 'entry_dest') and os.path.isdir(self.entry_dest.get()) else self.default_dir
        path = filedialog.asksaveasfilename(
            initialdir=default_dir,
            initialfile=f"sheetpic_{mode_tag}_failed_{stamp}.csv",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv"), ("All", "*.*")],
        )
        if not path:
            return
        try:
            count = export_failures_csv(path, failures, self.T)
            self.log(self.T['msg_export_failed_done'].format(count, path))
        except Exception as e:
            self.log(f"❌ Error: {e}")

    def select_file(self):
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return
        p = filedialog.askopenfilename(filetypes=[("Data", "*.xlsx;*.xls;*.csv;*.html"), ("All", "*.*")])
        if p:
            self._begin_load_file(p)

    def select_folder(self):
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return
        d = filedialog.askdirectory()
        if d:
            self.entry_dest.delete(0, tk.END)
            self.entry_dest.insert(0, d)

    # ==========================================
    # URL 库管理
    # ==========================================

    def import_url_library(self):
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return
        path = filedialog.askopenfilename(
            filetypes=[("Data", "*.xlsx;*.xls;*.csv;*.html"), ("All", "*.*")]
        )
        if not path:
            return
        try:
            df = self._read_table_for_url_library(path)
            added = self._merge_url_library_from_df(df)
            if added is None:
                self.log(self.T['msg_url_lib_no_cols'])
                return
            if added == 0:
                self.log(self.T['msg_url_lib_empty'])
                return
            self._save_url_library()
            self._refresh_url_library_status()
            self.log(self.T['msg_url_lib_imported'].format(
                added, len(self.url_library), os.path.basename(path)
            ))
            if self.df is not None and not self.df.empty:
                self.process_df()
        except Exception as e:
            self.log(f"❌ Error: {e}")

    def clear_url_library(self):
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return
        if not getattr(self, 'url_library', {}):
            return
        if not messagebox.askyesno(self.T['title'], self.T['msg_url_lib_clear_confirm']):
            return
        self.url_library = {}
        self.url_library_records = {}
        self.url_library_field_names = []
        self.url_library_selected_fields = []
        if hasattr(self, '_library_store') and self._library_store is not None:
            self._library_store.clear()
        else:
            self._save_url_library()
        self._refresh_url_library_status()
        self.log(self.T['msg_url_lib_cleared'])
        if self.df is not None and not self.df.empty:
            self.process_df()

    def _refresh_url_library_status(self):
        if hasattr(self, 'lbl_url_library'):
            self.lbl_url_library.config(
                text=self.T['lbl_url_library'].format(len(getattr(self, 'url_library', {})))
            )
        self._refresh_url_library_fields_ui()

    def _refresh_url_library_fields_ui(self):
        if not hasattr(self, 'list_url_fields'):
            return

        fields = list(getattr(self, 'url_library_field_names', []) or [])
        selected = set(getattr(self, 'url_library_selected_fields', []) or [])
        self._updating_url_field_selection = True
        try:
            self.list_url_fields.config(state='normal')
            self.list_url_fields.delete(0, tk.END)
            for field in fields:
                self.list_url_fields.insert(tk.END, field)
            for idx, field in enumerate(fields):
                if field in selected:
                    self.list_url_fields.selection_set(idx)
        finally:
            self._updating_url_field_selection = False

        state = 'normal' if fields else 'disabled'
        self.list_url_fields.config(state=state)
        if hasattr(self, 'btn_url_fields_all'):
            self.btn_url_fields_all.config(state=state)
        if hasattr(self, 'btn_url_fields_none'):
            self.btn_url_fields_none.config(state=state)
        if hasattr(self, 'lbl_url_library_fields'):
            self.lbl_url_library_fields.config(text=self.T['lbl_url_library_fields'].format(len(fields)))

    def _on_url_library_fields_selected(self, _event=None):
        if getattr(self, '_updating_url_field_selection', False):
            return
        self.url_library_selected_fields = self._get_selected_url_library_fields(read_widget=True)
        self._save_url_library_selected_fields_only()

    def _get_selected_url_library_fields(self, read_widget=False):
        fields = list(getattr(self, 'url_library_field_names', []) or [])
        if read_widget and hasattr(self, 'list_url_fields'):
            selected_indices = set(int(i) for i in self.list_url_fields.curselection())
            selected = [field for idx, field in enumerate(fields) if idx in selected_indices]
        else:
            selected_set = set(getattr(self, 'url_library_selected_fields', []) or [])
            selected = [field for field in fields if field in selected_set]
        return selected

    def select_all_url_library_fields(self):
        self.url_library_selected_fields = list(getattr(self, 'url_library_field_names', []) or [])
        self._save_url_library_selected_fields_only()
        self._refresh_url_library_fields_ui()

    def clear_selected_url_library_fields(self):
        self.url_library_selected_fields = []
        self._save_url_library_selected_fields_only()
        self._refresh_url_library_fields_ui()

    def _read_table_for_url_library(self, path):
        loaded = load_table_file(path)
        if loaded.wb is not None:
            try:
                loaded.wb.close()
            except Exception:
                pass
        return loaded.df

    def _detect_url_library_columns(self, df):
        code_col_indices, url_col_idx = self._detect_url_library_mapping_columns(df)
        first_code_idx = code_col_indices[0] if code_col_indices else None
        return first_code_idx, url_col_idx

    @staticmethod
    def _is_code_like_column_name(col_name):
        return is_code_like_column_name(col_name)

    @staticmethod
    def _combo_option_column_name(option):
        return combo_option_column_name(option)

    @staticmethod
    def _score_sku_column_name(col_name):
        return score_sku_column_name(col_name)

    def _best_url_library_match_col_idx(self):
        library = getattr(self, 'url_library', {}) or {}
        if self.df is None or self.df.empty or not library:
            return None

        best_idx = None
        best_hits = 0
        best_name_score = -1
        for i, col_name in enumerate(self.df.columns):
            hits = 0
            for value in self.df.iloc[:, i]:
                code = _normalize_lookup_code(value)
                if code and code in library:
                    hits += 1
            name_score = self._score_sku_column_name(col_name)
            if hits > best_hits or (hits == best_hits and hits > 0 and name_score > best_name_score):
                best_idx = i
                best_hits = hits
                best_name_score = name_score

        return best_idx if best_hits > 0 else None

    def _detect_url_library_mapping_columns(self, df):
        return detect_url_library_mapping_columns(df)

    def _merge_url_library_from_df(self, df):
        code_col_indices, url_col_idx = self._detect_url_library_mapping_columns(df)
        if not code_col_indices or url_col_idx is None:
            return None

        if not hasattr(self, 'url_library') or self.url_library is None:
            self.url_library = {}
        if not hasattr(self, 'url_library_records') or self.url_library_records is None:
            self.url_library_records = {}
        if not hasattr(self, 'url_library_field_names') or self.url_library_field_names is None:
            self.url_library_field_names = []
        if not hasattr(self, 'url_library_selected_fields') or self.url_library_selected_fields is None:
            self.url_library_selected_fields = []

        field_columns = []
        existing_fields = list(self.url_library_field_names)
        existing_field_set = set(existing_fields)
        default_selected = set(self.url_library_selected_fields)
        code_col_set = set(code_col_indices)
        for idx, col_name in enumerate(df.columns):
            if idx == url_col_idx:
                continue
            field_name = _normalize_library_field_name(col_name)
            if not field_name:
                continue
            field_columns.append((idx, field_name))
            if field_name not in existing_field_set:
                existing_fields.append(field_name)
                existing_field_set.add(field_name)
                if idx not in code_col_set:
                    default_selected.add(field_name)
        self.url_library_field_names = existing_fields
        self.url_library_selected_fields = [
            field for field in self.url_library_field_names if field in default_selected
        ]

        added = 0
        for _, row in df.iterrows():
            url = _extract_http_url(row.iloc[url_col_idx])
            if not url:
                continue
            record = {}
            for field_col_idx, field_name in field_columns:
                record[field_name] = _json_safe_value(row.iloc[field_col_idx])
            row_codes = set()
            for code_col_idx in code_col_indices:
                code = _normalize_lookup_code(row.iloc[code_col_idx])
                if not code or code in row_codes:
                    continue
                row_codes.add(code)
                self.url_library[code] = url
                self.url_library_records[code] = record
                added += 1
        return added

    # ==========================================
    # 数据加载与列分析
    # ==========================================

    def load_clipboard(self):
        if self.is_running:
            self.log(self.T['msg_task_running_busy'])
            return
        self.log(">>> Reading clipboard...")
        try:
            self.df = pd.read_clipboard()
            if not self.df.empty:
                self.file_path = "Clipboard"
                if self.wb:
                    try:
                        self.wb.close()
                    except Exception:
                        pass
                self.wb = None
                self.ws = None
                self.selected_sheet = None
                self.sheet_names = []
                self.cell_hyperlinks = {}
                self.combo_sheet.set('')
                self.combo_sheet['values'] = []
                self.combo_sheet.config(state='disabled')
                self.entry_path.delete(0, tk.END)
                self.entry_path.insert(0, "Clipboard Data")
                self.process_df()
            else:
                self.log("❌ Clipboard empty")
        except Exception as e:
            self.log(f"❌ Error: {e}")

    def find_robust_header(self, file_path, sheet_name=0):
        return find_robust_header(file_path, sheet_name=sheet_name)

    def analyze_data(self, file_path=None):
        path = file_path or self.file_path
        self._dispatch_ui(lambda: self.progress.config(mode='indeterminate'))
        self._dispatch_ui(lambda: self.progress.start(15))
        self.df = None
        if self.wb:
            try:
                self.wb.close()
            except Exception:
                pass
        self.wb = None
        self.ws = None
        self.selected_sheet = None
        self.sheet_names = []
        self.header_row = 0
        self.cell_hyperlinks = {}

        try:
            loaded = load_table_file(path)
            self.wb = loaded.wb
            self.ws = loaded.ws
            self.sheet_names = loaded.sheet_names
            self.selected_sheet = loaded.selected_sheet if isinstance(loaded.selected_sheet, str) else None
            self.header_row = loaded.header_row
            self.cell_hyperlinks = loaded.cell_hyperlinks
            self.df = loaded.df

            if self.sheet_names:
                sel = self.selected_sheet or self.sheet_names[0]
                self._dispatch_ui(self._update_sheet_combo, sel)
            if self.header_row > 0:
                self._dispatch_ui(self.log, self.T['log_header'].format(self.header_row + 1))
        except Exception as e:
            self._dispatch_ui(self.log, f"❌ Error: {e}")

        self._dispatch_ui(self._reset_progress_bar)
        if self.df is not None and not self.df.empty:
            self.process_df()

    def process_df(self):
        unnamed = self.T['unnamed']
        self.df.columns = deduplicate_columns(self.df.columns, unnamed_label=unnamed)
        cols = list(self.df.columns)

        # Group cell_hyperlinks by column index for fast counting
        hyperlinks_by_col = {}
        for (row_idx, col_idx), url in (getattr(self, 'cell_hyperlinks', None) or {}).items():
            hyperlinks_by_col.setdefault(col_idx, {})[row_idx] = url

        # --- Extract: 扫描嵌入图 + URL (含超链接) ---
        embed_counts = {}
        if self.wb and self.ws is not None:
            for img in getattr(self.ws, '_images', []):
                try:
                    c = img.anchor._from.col
                    embed_counts[c] = embed_counts.get(c, 0) + 1
                except (AttributeError, IndexError):
                    pass

        url_counts = {}
        for i in range(len(cols)):
            series = self.df.iloc[:, i]
            real_count = count_http_values(series, extra_hyperlinks=hyperlinks_by_col.get(i))
            if real_count > 0:
                url_counts[i] = real_count

        all_img_indices = set(embed_counts.keys()) | set(url_counts.keys())
        self.sorted_img_cols = []
        for idx in all_img_indices:
            if idx >= len(cols):
                continue
            count = max(embed_counts.get(idx, 0), url_counts.get(idx, 0))
            type_str = "embed" if idx in embed_counts else "url"
            self.sorted_img_cols.append({'idx': idx, 'count': count, 'type': type_str})
        self.sorted_img_cols.sort(key=lambda x: x['count'], reverse=True)

        img_opts = []
        if self.sorted_img_cols:
            img_opts.append(self.T['opt_auto'])
        for item in self.sorted_img_cols:
            i = item['idx']
            col_letter = get_column_letter(i + 1)
            display_name = f"{cols[i]} ({col_letter})"
            if item['type'] == 'embed':
                label = self.T['type_img'].format(display_name, item['count'])
                self.log(self.T['log_stats'].format(col_letter, item['count'], "Embedded"))
            else:
                label = self.T['type_url'].format(display_name, item['count'])
                self.log(self.T['log_stats'].format(col_letter, item['count'], "URL"))
            img_opts.append(label)

        code_opts = [f"{c} ({get_column_letter(i + 1)})" for i, c in enumerate(cols)]

        # --- Embed: URL列 + SKU列 ---
        self.embed_url_cols = [{'idx': i, 'count': c} for i, c in url_counts.items()]
        self.embed_url_cols.sort(key=lambda x: x['count'], reverse=True)

        url_opts = []
        for item in self.embed_url_cols:
            i = item['idx']
            col_letter = get_column_letter(i + 1)
            display_name = f"{cols[i]} ({col_letter})"
            url_opts.append(f"{display_name} - {item['count']} URLs")

        sku_opts = code_opts[:]
        self._dispatch_ui(self.update_ui_lists, img_opts, code_opts, url_opts, sku_opts)

    @staticmethod
    def _count_http_values(series):
        return count_http_values(series)

    def update_ui_lists(self, img_opts, code_opts, url_opts, sku_opts):
        self.combo_img['values'] = img_opts
        if img_opts:
            self.combo_img.current(0)
        self.combo_code['values'] = code_opts
        best = next((x for x in code_opts if any(k in x.lower() for k in ["code", "sku", "条码", "货号"])), None)
        if best:
            self.combo_code.set(best)
        elif code_opts:
            self.combo_code.current(0)
        self.combo_img.config(state='readonly' if img_opts else 'disabled')
        self.combo_code.config(state='readonly' if code_opts else 'disabled')

        # Embed combos
        library_count = len(getattr(self, 'url_library', {}))
        self._url_library_combo_value = None
        if library_count:
            self._url_library_combo_value = self.T['opt_url_library'].format(library_count)
            url_opts = list(url_opts) + [self._url_library_combo_value]

        self.combo_url['values'] = url_opts
        self.embed_use_url_library = False
        if url_opts:
            self.combo_url.current(0)
            if self.embed_url_cols:
                self.embed_url_col_idx = self.embed_url_cols[0]['idx']
            else:
                self.embed_url_col_idx = None
                self.embed_use_url_library = True
                if self.mode == 'embed':
                    self.log(self.T['msg_use_url_library'])
        else:
            self.embed_url_col_idx = None
            if self.mode == 'embed':
                self.log(self.T['msg_no_url'])

        self.combo_sku['values'] = sku_opts
        best_sku = None
        best_library_match_idx = self._best_url_library_match_col_idx() if library_count else None
        if best_library_match_idx is not None and best_library_match_idx < len(sku_opts):
            best_sku = sku_opts[best_library_match_idx]
        else:
            best_score = -1
            for option in sku_opts:
                score = self._score_sku_column_name(self._combo_option_column_name(option))
                if score > best_score:
                    best_sku = option
                    best_score = score
            if best_score < 0:
                best_sku = None

        if best_sku:
            self.combo_sku.set(best_sku)
            self.embed_sku_col_idx = self._get_col_index(best_sku)
        elif sku_opts:
            self.combo_sku.current(0)
            self.embed_sku_col_idx = 0

        self.combo_url.config(state='readonly' if url_opts else 'disabled')
        self.combo_sku.config(state='readonly' if sku_opts else 'disabled')
        self.combo_url.bind('<<ComboboxSelected>>', self._on_url_selected)
        self.combo_sku.bind('<<ComboboxSelected>>', self._on_sku_selected)

        # Enable Start button based on active tab availability
        if hasattr(self, 'btn_run'):
            if self.mode == 'extract':
                can_run = bool(img_opts)
            else:
                can_run = bool(url_opts)
            # Keep legacy behavior if invoked in extract stub with only url_opts
            if not hasattr(self, 'notebook'):
                can_run = bool(img_opts or url_opts)
            self.btn_run.config(state='normal' if can_run else 'disabled')

    def _get_col_index(self, s):
        match = re.search(r'\(([A-Z]+)\)', str(s))
        if match:
            return column_index_from_string(match.group(1)) - 1
        return 0

    def _on_url_selected(self, _event=None):
        value = self.combo_url.get()
        self.embed_use_url_library = bool(
            getattr(self, '_url_library_combo_value', None)
            and value == self._url_library_combo_value
        )
        self.embed_url_col_idx = None if self.embed_use_url_library else self._get_col_index(value)

    def _on_sku_selected(self, _event=None):
        self.embed_sku_col_idx = self._get_col_index(self.combo_sku.get())

    def _toggle_max_dim(self):
        if not hasattr(self, 'entry_max_dim') or getattr(self, 'var_original', None) is None:
            return
        if self.var_original.get():
            self.entry_max_dim.config(state='disabled')
        else:
            self.entry_max_dim.config(state='normal')

    def _get_embed_bg_mode(self):
        var = getattr(self, 'var_img_bg', None)
        if var is None:
            return EMBED_BG_WHITE
        mode = var.get()
        return mode if mode in (EMBED_BG_WHITE, EMBED_BG_TRANSPARENT) else EMBED_BG_WHITE

    def _get_embed_row_height(self):
        entry = getattr(self, 'entry_row_height', None)
        if entry is None:
            return DEFAULT_ROW_HEIGHT_PT
        return clamp_row_height(entry.get())

    def _get_extract_image_options(self):
        bg_var = getattr(self, 'var_extract_bg', None)
        shape_var = getattr(self, 'var_extract_shape', None)
        bg_mode = bg_var.get() if bg_var is not None else EXTRACT_BG_ORIGINAL
        shape = shape_var.get() if shape_var is not None else EXTRACT_SHAPE_ORIGINAL
        add_border = bg_mode == EXTRACT_BG_WHITE
        options = {
            'bg_mode': bg_mode if bg_mode in (EXTRACT_BG_ORIGINAL, EXTRACT_BG_WHITE) else EXTRACT_BG_ORIGINAL,
            'shape': shape if shape in (EXTRACT_SHAPE_ORIGINAL, EXTRACT_SHAPE_SQUARE) else EXTRACT_SHAPE_ORIGINAL,
            'add_border': add_border,
        }
        return options if _extract_options_require_processing(options) else None

    # ==========================================
    # 主线程参数快照与线程控制
    # ==========================================

    def _snapshot_extract_config(self):
        dest = self.entry_dest.get()
        idx_code = self._get_col_index(self.combo_code.get())
        selection = self.combo_img.get()
        target_cols = []
        if "★" in selection:
            target_cols = list(self.sorted_img_cols)
        else:
            sel_idx = self._get_col_index(selection)
            for item in self.sorted_img_cols:
                if item['idx'] == sel_idx:
                    target_cols = [item]
                    break
        return ExtractConfig(
            df=self.df.copy(),
            file_path=self.file_path,
            dest_dir=dest,
            idx_code=idx_code,
            target_cols=target_cols,
            header_row=self.header_row,
            ws=self.ws,
            cell_hyperlinks=dict(getattr(self, 'cell_hyperlinks', None) or {}),
            extract_options=self._get_extract_image_options(),
            translations=self.T,
        )

    def _snapshot_embed_config(self):
        dest = self.entry_dest.get()
        if self.var_original.get():
            max_dim = None
        else:
            try:
                max_dim = int(self.entry_max_dim.get())
            except ValueError:
                max_dim = 500
        row_height_pt = self._get_embed_row_height()
        bg_mode = self._get_embed_bg_mode()
        use_url_library = bool(getattr(self, 'embed_use_url_library', False))
        extra_fields = self._get_selected_url_library_fields() if use_url_library else []
        selected_sheet = getattr(self, 'selected_sheet', None)
        if not selected_sheet and getattr(self, 'ws', None) is not None:
            selected_sheet = getattr(self.ws, 'title', None)
        return EmbedConfig(
            df=self.df.copy(),
            file_path=self.file_path,
            dest_dir=dest,
            header_row=self.header_row,
            sheet_name=selected_sheet,
            sku_col_idx=self.embed_sku_col_idx,
            url_col_idx=self.embed_url_col_idx,
            use_url_library=use_url_library,
            url_library=dict(getattr(self, 'url_library', {}) or {}),
            url_library_records=dict(getattr(self, 'url_library_records', {}) or {}),
            extra_field_names=extra_fields,
            cell_hyperlinks=dict(getattr(self, 'cell_hyperlinks', None) or {}),
            max_dim=max_dim,
            row_height_pt=row_height_pt,
            bg_mode=bg_mode,
            write_original=bool(self.var_write_original.get()),
            translations=self.T,
        )

    def start_thread(self):
        if self.is_running or self.df is None or self.df.empty:
            return
        self.is_running = True
        if hasattr(self, '_cancel_event'):
            self._cancel_event.clear()
        self._process_start_time = time.time()
        self._set_source_controls_enabled(False)
        self.btn_run.config(state='disabled')
        if hasattr(self, 'btn_retry'):
            self.btn_retry.config(state='disabled')
        self.btn_stop.config(state='normal')

        if self.mode == 'extract':
            config = self._snapshot_extract_config()
            self.progress['maximum'] = max(1, len(config.df))
            self.progress['value'] = 0
            threading.Thread(target=self.run_extract_process, args=(config,), daemon=True).start()
        else:
            config = self._snapshot_embed_config()
            self.progress['maximum'] = max(1, len(config.df))
            self.progress['value'] = 0
            threading.Thread(target=self.run_embed_process, args=(config,), daemon=True).start()

    def retry_failed(self):
        if self.mode == 'extract':
            self.retry_failed_extract()
        else:
            self.retry_failed_embed()

    def retry_failed_extract(self):
        tasks = list(getattr(self, 'extract_failed_tasks', []) or [])
        if not tasks or self.is_running:
            return
        self.extract_failed_tasks = []
        self.extract_failures = []
        self.is_running = True
        if hasattr(self, '_cancel_event'):
            self._cancel_event.clear()
        self._process_start_time = time.time()
        self._set_source_controls_enabled(False)
        self.btn_run.config(state='disabled')
        self.btn_retry.config(state='disabled')
        self.btn_stop.config(state='normal')
        self.progress['maximum'] = max(1, len(tasks))
        self.progress['value'] = 0
        default_dir = self.entry_dest.get() if hasattr(self, 'entry_dest') else self.default_dir
        threading.Thread(
            target=self.run_extract_retry_process,
            args=(tasks, default_dir),
            daemon=True,
        ).start()

    def retry_failed_embed(self):
        ctx = getattr(self, 'embed_retry_context', None)
        if not ctx or not ctx.get('failed_rows') or self.is_running:
            return
        self.embed_retry_context = None
        self.embed_failures = []
        self.is_running = True
        if hasattr(self, '_cancel_event'):
            self._cancel_event.clear()
        self._process_start_time = time.time()
        self._set_source_controls_enabled(False)
        self.btn_run.config(state='disabled')
        self.btn_retry.config(state='disabled')
        self.btn_stop.config(state='normal')
        self.progress['maximum'] = max(1, len(ctx['failed_rows']))
        self.progress['value'] = 0
        threading.Thread(target=self.run_embed_retry_process, args=(ctx,), daemon=True).start()

    def stop_thread(self):
        self.is_running = False
        if hasattr(self, '_cancel_event'):
            self._cancel_event.set()
        self.log(">>> Stopping...")
        self.btn_stop.config(state='disabled')
        self.lbl_status.config(text=self.T['status_stop'])
        try:
            self.progress.stop()
        except Exception:
            pass

    # ==========================================
    # 提取与嵌入执行 (委托给纯业务引擎)
    # ==========================================

    def _make_downloader(self):
        return ImageDownloader(
            translations=self.T,
            is_running_fn=lambda: getattr(self, 'is_running', True),
            cancel_event=getattr(self, '_cancel_event', None),
            log_cb=lambda m: self._dispatch_ui(self.log, m),
            max_file_size=self.MAX_FILE_SIZE,
            backoff_base=0.0 if _requests_get_is_patched() else 0.2,
        )

    def _remove_file_quietly(self, path):
        remove_file_quietly(path)

    def _write_extract_file_atomic(self, path, data):
        return write_file_atomic(path, data)

    def _save_processed_extract_image(self, image_data, filename_base, out_dir, options):
        dl = self._make_downloader()
        try:
            return dl.save_processed_extract_image(image_data, filename_base, out_dir, options)
        finally:
            dl.close()

    def _extract_output_exists(self, out_dir, filename_base):
        return extract_output_exists(out_dir, filename_base)

    def download_url(self, url, filename_base, out_dir, extract_options=None):
        dl = self._make_downloader()
        try:
            return dl.download_extract_file(url, filename_base, out_dir, extract_options)
        finally:
            dl.close()

    def clean_url(self, url):
        return clean_url(url, log_cb=lambda m: self._dispatch_ui(self.log, m))

    def download_to_bytesio(self, url, max_dim=None, bg_mode=EMBED_BG_WHITE):
        dl = self._make_downloader()
        try:
            return dl.download_embed_bytes(url, max_dim=max_dim, bg_mode=bg_mode)
        finally:
            dl.close()

    def run_extract_process(self, config=None):
        if config is None:
            config = self._snapshot_extract_config()
        self._process_start_time = time.time()
        self.extract_failed_tasks = []
        self.extract_failures = []
        self._dispatch_ui(self._update_action_buttons_state)

        # If caller monkeypatched self.download_url on an instance, honor it; otherwise use pooled session
        custom_dl = self.download_url if 'download_url' in self.__dict__ else None
        engine = ExtractEngine(
            translations=self.T,
            is_running_fn=lambda: getattr(self, 'is_running', True),
            cancel_event=getattr(self, '_cancel_event', None),
            log_cb=lambda m: self._dispatch_ui(self.log, m),
            progress_cb=lambda cur, tot, ok, fl, sk, m: self._dispatch_ui(
                self.update_progress_ext, cur, tot, ok, fl, sk, m
            ),
            download_fn=custom_dl,
        )
        result = engine.run(config)
        self.extract_failed_tasks = result.failed_tasks
        self.extract_failures = result.failures
        self._dispatch_ui(
            self.extract_finish,
            result.success,
            result.fail,
            result.skipped,
            result.out_dir,
            result.duration,
        )

    def run_extract_retry_process(self, retry_tasks, default_out_dir=None):
        self._process_start_time = time.time()
        total = len(retry_tasks)
        if total == 0:
            self._dispatch_ui(self._update_retry_button_state)
            return
        if default_out_dir is None:
            default_out_dir = self.entry_dest.get() if hasattr(self, 'entry_dest') else ""
        self._dispatch_ui(self._set_progress_max, total)

        custom_dl = self.download_url if 'download_url' in self.__dict__ else None
        engine = ExtractEngine(
            translations=self.T,
            is_running_fn=lambda: getattr(self, 'is_running', True),
            cancel_event=getattr(self, '_cancel_event', None),
            log_cb=lambda m: self._dispatch_ui(self.log, m),
            progress_cb=lambda cur, tot, ok, fl, sk, m: self._dispatch_ui(
                self.update_progress_ext, cur, tot, ok, fl, sk, m
            ),
            download_fn=custom_dl,
        )
        result = engine.run_retry(retry_tasks, default_out_dir=default_out_dir)
        self.extract_failed_tasks = result.failed_tasks
        self.extract_failures = result.failures
        self._dispatch_ui(
            self.extract_finish,
            result.success,
            result.fail,
            result.skipped,
            result.out_dir,
            result.duration,
        )

    def _embed_setup_new(self, fname, source_col_idx, header_row_excel=1, extra_field_names=None):
        return setup_new_workbook(
            self.df,
            self.entry_dest.get(),
            fname,
            source_col_idx,
            header_row_excel=header_row_excel,
            extra_field_names=extra_field_names,
        )

    def _embed_setup_original(self, fname, source_col_idx, extra_field_names=None):
        selected_sheet = getattr(self, 'selected_sheet', None)
        if not selected_sheet and getattr(self, 'ws', None) is not None:
            selected_sheet = getattr(self.ws, 'title', None)
        out_file, ws, wb_out, img_col, hr, used_orig = setup_original_workbook(
            self.df,
            self.file_path,
            self.entry_dest.get(),
            fname,
            source_col_idx,
            header_row=self.header_row,
            sheet_name=selected_sheet,
            extra_field_names=extra_field_names,
            translations=self.T,
            log_cb=lambda m: self._dispatch_ui(self.log, m),
        )
        self._embed_setup_used_original = used_orig
        return out_file, ws, wb_out, img_col, hr

    def run_embed_process(self, config=None):
        if config is None:
            config = self._snapshot_embed_config()
        self._process_start_time = time.time()
        self.embed_retry_context = None
        self.embed_failures = []
        self._dispatch_ui(self._set_progress_max, max(1, len(config.df)))

        custom_dl = self.download_to_bytesio if 'download_to_bytesio' in self.__dict__ else None
        engine = EmbedEngine(
            translations=self.T,
            is_running_fn=lambda: getattr(self, 'is_running', True),
            cancel_event=getattr(self, '_cancel_event', None),
            log_cb=lambda m: self._dispatch_ui(self.log, m),
            progress_cb=lambda cur, tot, ok, fl, stage: self._dispatch_ui(
                self.update_progress_emb, cur, tot, ok, fl, stage
            ),
            download_fn=custom_dl,
        )
        result = engine.run(config)
        if result.error:
            self._dispatch_ui(self.embed_error_finish, result.error)
            return
        self.embed_failures = result.failures
        self.embed_retry_context = result.retry_context
        self._dispatch_ui(
            self.embed_finish,
            result.success,
            result.fail,
            result.out_file,
            result.duration,
        )

    def run_embed_retry_process(self, retry_context):
        self._process_start_time = time.time()
        total = len(retry_context.get('failed_rows', []))
        if total == 0:
            self._dispatch_ui(self._update_retry_button_state)
            return
        self._dispatch_ui(self._set_progress_max, total)

        custom_dl = self.download_to_bytesio if 'download_to_bytesio' in self.__dict__ else None
        engine = EmbedEngine(
            translations=self.T,
            is_running_fn=lambda: getattr(self, 'is_running', True),
            cancel_event=getattr(self, '_cancel_event', None),
            log_cb=lambda m: self._dispatch_ui(self.log, m),
            progress_cb=lambda cur, tot, ok, fl, stage: self._dispatch_ui(
                self.update_progress_emb, cur, tot, ok, fl, stage
            ),
            download_fn=custom_dl,
        )
        result = engine.run_retry(retry_context)
        if result.error:
            self._dispatch_ui(self.embed_error_finish, result.error)
            return
        self.embed_failures = result.failures
        self.embed_retry_context = result.retry_context
        self._dispatch_ui(
            self.embed_finish,
            result.success,
            result.fail,
            result.out_file,
            result.duration,
        )

    # ==========================================
    # 进度与完成回调
    # ==========================================

    def _set_progress_max(self, maximum):
        try:
            self.progress['maximum'] = max(1, maximum)
        except Exception:
            pass

    def _format_eta(self, current, total):
        if current <= 0 or total <= 0 or not hasattr(self, '_process_start_time'):
            return ""
        elapsed = time.time() - self._process_start_time
        if elapsed < 1 or current < 2:
            return ""
        remaining = max(0.0, elapsed / current * (total - current))
        if remaining < 60:
            return f"  ETA {int(remaining)}s"
        return f"  ETA {int(remaining // 60)}m{int(remaining % 60)}s"

    def update_progress_ext(self, current, total, success, fail, skipped, msg):
        if not self.is_running:
            return
        self.progress['maximum'] = max(1, total)
        self.progress['value'] = min(current, max(1, total))
        eta = self._format_eta(current, total)
        self.lbl_status.config(
            text=self.T['status_run'].format(current, total, success, fail, skipped) + eta
        )
        if "OK" not in msg and "Process" not in msg:
            self.log(msg)

    def extract_finish(self, success, fail, skipped, path, duration):
        if self.is_running:
            self.lbl_status.config(text="Done")
            self.progress['value'] = self.progress.get('maximum', 1) if isinstance(self.progress, dict) else self.progress['maximum']
            msg = self.T['done_msg'].format(duration, success, fail, skipped, path)
            self.log("-" * 20)
            self.log(msg.replace("\n", " "))
            messagebox.showinfo("Done", msg)
            if success > 0 or self._dir_has_files(path):
                self._open_folder(path)
        else:
            self.lbl_status.config(text="Stopped")
        self.is_running = False
        self._set_source_controls_enabled(True)
        self.btn_run.config(state='normal')
        self.btn_stop.config(state='disabled')
        self._update_retry_button_state()
        self._update_export_failed_button_state()

    def update_progress_emb(self, current, total, success, fail, stage="embed"):
        if not self.is_running:
            return
        self.progress['maximum'] = max(1, total)
        self.progress['value'] = min(current, max(1, total))
        eta = self._format_eta(current, total)
        # Display intuitive per-stage counts (1..N) while keeping progress bar strictly monotonic (1..2N)
        half = total // 2 if total >= 2 and total % 2 == 0 else total
        if stage == 'download':
            display_cur = min(current, half)
            display_tot = half
            key = 'embed_status_dl' if 'embed_status_dl' in self.T else 'embed_status_run'
        else:
            display_cur = current - half if current > half else current
            display_tot = half
            key = 'embed_status_run'
        self.lbl_status.config(text=self.T[key].format(display_cur, display_tot, success, fail) + eta)

    def embed_error_finish(self, error):
        self.lbl_status.config(text="Error")
        try:
            self.progress.stop()
        except Exception:
            pass
        self.log(self.T['msg_embed_error'].format(error))
        self.is_running = False
        self._set_source_controls_enabled(True)
        self.btn_run.config(state='normal')
        self.btn_stop.config(state='disabled')
        self._update_retry_button_state()
        self._update_export_failed_button_state()

    def embed_finish(self, success, fail, path, duration):
        if self.is_running:
            status = (
                self.T['embed_status_failed']
                if fail and not success
                else self.T['embed_status_partial']
                if fail
                else "Done"
            )
            self.lbl_status.config(text=status)
            self.progress['value'] = self.progress.get('maximum', 1) if isinstance(self.progress, dict) else self.progress['maximum']
            msg = self.T['msg_embed_done'].format(duration, success, fail, path)
            self.log("-" * 20)
            self.log(msg.replace("\n", " "))
            if success > 0:
                messagebox.showinfo(status, msg)
                self._open_folder(os.path.dirname(path))
        else:
            self.lbl_status.config(text="Stopped")
        self.is_running = False
        self._set_source_controls_enabled(True)
        self.btn_run.config(state='normal')
        self.btn_stop.config(state='disabled')
        self._update_retry_button_state()
        self._update_export_failed_button_state()

    # ==========================================
    # 通用工具与更新检查
    # ==========================================

    def _dir_has_files(self, path):
        try:
            return any(os.path.isfile(os.path.join(path, name)) for name in os.listdir(path))
        except OSError:
            return False

    def _open_folder(self, path):
        try:
            if platform.system() == "Darwin":
                subprocess.run(["open", path], check=False)
            elif platform.system() == "Windows":
                os.startfile(path)
            else:
                subprocess.run(["xdg-open", path], check=False)
        except Exception:
            pass

    def check_update(self, auto=False):
        """Check GitHub Releases (with proxy fallback) for a newer release."""
        def _do():
            try:
                info = check_for_update(current_version=APP_VERSION)
            except UpdateError:
                if not auto:
                    self._dispatch_ui(self.log, self.T['update_check_fail'])
                return

            if info is not None:
                self._latest_update = info
                self._dispatch_ui(self._show_update, info, not auto)
            elif not auto:
                self._dispatch_ui(self.log, self.T['update_none'])

        threading.Thread(target=_do, daemon=True).start()

    def _show_update(self, version_or_info, prompt_immediately=False):
        if isinstance(version_or_info, UpdateInfo):
            info = version_or_info
        else:
            # Backward-compatible signature `_show_update(version_str, url_str)`
            url = prompt_immediately if isinstance(prompt_immediately, str) else GITHUB_URL + "/releases/latest"
            prompt_immediately = False
            info = UpdateInfo(version=str(version_or_info), tag=f"v{version_or_info}", release_url=url)
        self._latest_update = info
        if hasattr(self, 'lbl_update'):
            self.lbl_update.config(text=self.T['update_available'].format(info.version))
            self.lbl_update.bind("<Button-1>", lambda _e, i=info: self.start_in_app_update(i))
            self._fit_window_to_content(center=False, allow_shrink=False)
        if prompt_immediately:
            self.start_in_app_update(info)

    def start_in_app_update(self, info: UpdateInfo):
        """Download, verify, and automatically apply an update inside the app."""
        if getattr(self, 'is_running', False):
            self.log(self.T['msg_task_running_busy'])
            return
        if not info.asset_url:
            webbrowser.open(info.release_url)
            return

        confirm = messagebox.askyesno(
            self.T['title'],
            self.T['update_confirm_download'].format(info.version, APP_VERSION),
        )
        if not confirm:
            return

        self.is_running = True
        if hasattr(self, '_cancel_event'):
            self._cancel_event.clear()
        self._set_source_controls_enabled(False)
        if hasattr(self, 'btn_run'):
            self.btn_run.config(state='disabled')
        if hasattr(self, 'btn_retry'):
            self.btn_retry.config(state='disabled')
        if hasattr(self, 'btn_stop'):
            self.btn_stop.config(state='normal')
        self.progress.config(mode='determinate', maximum=100, value=0)
        self.log(self.T['update_log_start'].format(info.version))

        def _worker():
            def _on_progress(downloaded, total):
                self._dispatch_ui(self._on_update_download_progress, info.version, downloaded, total)

            try:
                work_dir, installer_path = download_update_asset(
                    info,
                    progress_cb=_on_progress,
                    cancel_event=getattr(self, '_cancel_event', None),
                )
                self._dispatch_ui(self._on_update_download_ready, info, work_dir, installer_path)
            except UpdateError as exc:
                self._dispatch_ui(self._on_update_download_failed, info, str(exc))
            except Exception as exc:
                self._dispatch_ui(self._on_update_download_failed, info, f"{type(exc).__name__}: {exc}")

        threading.Thread(target=_worker, daemon=True).start()

    def _on_update_download_progress(self, version, downloaded, total):
        if not self.is_running:
            return
        dl_mb = downloaded / (1024 * 1024)
        if total > 0:
            tot_mb = total / (1024 * 1024)
            pct = min(100, int(downloaded * 100 / total))
            self.progress['maximum'] = 100
            self.progress['value'] = pct
            self.lbl_status.config(
                text=self.T['update_downloading'].format(version, dl_mb, tot_mb, pct)
            )
        else:
            self.lbl_status.config(
                text=self.T['update_downloading_unknown'].format(version, dl_mb)
            )

    def _finish_update_ui_state(self):
        self.is_running = False
        self._set_source_controls_enabled(True)
        if hasattr(self, 'btn_stop'):
            self.btn_stop.config(state='disabled')
        self._update_action_buttons_state()

    def _on_update_download_failed(self, info: UpdateInfo, error_msg):
        self._finish_update_ui_state()
        if error_msg == "Cancelled":
            self.lbl_status.config(text=self.T['status_idle'])
            self.progress['value'] = 0
            self.log(self.T['update_cancelled'])
            return
        self.lbl_status.config(text=self.T['update_check_fail'])
        self.log(f"❌ {error_msg}")
        if messagebox.askyesno(
            self.T['title'],
            self.T['update_download_fail'].format(error_msg),
        ):
            webbrowser.open(info.release_url)

    def _on_update_download_ready(self, info: UpdateInfo, work_dir, installer_path):
        self.progress['value'] = 100
        self._finish_update_ui_state()
        target = detect_install_target()
        if target.can_replace:
            if not messagebox.askyesno(
                self.T['title'],
                self.T['update_confirm_apply'].format(info.version),
            ):
                self.lbl_status.config(text=self.T['status_idle'])
                return
            self.lbl_status.config(text=self.T['update_restarting'].format(info.version))
            self.log(self.T['update_restarting'].format(info.version))
            action = launch_self_update(installer_path, work_dir, target)
            if action == "restarting":
                self.on_closing()
                return
        else:
            launch_self_update(installer_path, work_dir, target)
            messagebox.showinfo(
                self.T['title'],
                self.T['update_opened_manual'].format(info.version, installer_path),
            )
            self.lbl_status.config(text=self.T['status_idle'])

    def on_closing(self):
        """Clean cooperative shutdown so PyInstaller temp directories are properly removed."""
        self._closing = True
        self.is_running = False
        if hasattr(self, '_cancel_event'):
            self._cancel_event.set()
        if self._poll_after_id is not None:
            try:
                self.root.after_cancel(self._poll_after_id)
            except Exception:
                pass
            self._poll_after_id = None
        if self.wb:
            try:
                self.wb.close()
            except Exception:
                pass
            self.wb = None
        for seq in ('<MouseWheel>', '<Button-4>', '<Button-5>'):
            try:
                self.root.unbind_all(seq)
            except Exception:
                pass
        try:
            self.root.destroy()
        except Exception:
            pass
