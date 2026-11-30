"""Embed tab UI builder with responsive two-row settings layout."""
import tkinter as tk
from tkinter import ttk

from ..engines.embed import DEFAULT_ROW_HEIGHT_PT
from ..image_ops import EMBED_BG_TRANSPARENT, EMBED_BG_WHITE
from .theme import COLORS


def build_embed_tab(app, parent):
    """Build widgets for the Embed tab and bind them to `app`."""
    T = app.T
    fonts = app.fonts

    tk.Label(
        parent,
        text=T['sec_embed_settings'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small_bold'],
    ).pack(anchor='w', pady=(0, 5))

    # URL column
    row_url = tk.Frame(parent, bg=COLORS['card'])
    row_url.pack(fill='x', pady=(0, 6))
    tk.Label(
        row_url,
        text=T['lbl_url_col'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.combo_url = ttk.Combobox(row_url, state="disabled")
    app.combo_url.pack(fill='x', pady=(2, 0))
    app.combo_url.bind('<<ComboboxSelected>>', app._on_url_selected)

    # SKU column
    row_sku = tk.Frame(parent, bg=COLORS['card'])
    row_sku.pack(fill='x', pady=(0, 6))
    tk.Label(
        row_sku,
        text=T['lbl_sku_col'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.combo_sku = ttk.Combobox(row_sku, state="disabled")
    app.combo_sku.pack(fill='x', pady=(2, 0))
    app.combo_sku.bind('<<ComboboxSelected>>', app._on_sku_selected)

    # URL library controls
    row_lib = tk.Frame(parent, bg=COLORS['card'])
    row_lib.pack(fill='x', pady=(0, 6))
    app.lbl_url_library = tk.Label(
        row_lib,
        text=T['lbl_url_library'].format(len(getattr(app, 'url_library', {}))),
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    )
    app.lbl_url_library.pack(side='left')
    app.btn_import_url_lib = ttk.Button(
        row_lib,
        text=T['btn_import_url_lib'],
        command=app.import_url_library,
    )
    app.btn_import_url_lib.pack(side='right', padx=(5, 0))
    app.btn_clear_url_lib = ttk.Button(
        row_lib,
        text=T['btn_clear_url_lib'],
        command=app.clear_url_library,
    )
    app.btn_clear_url_lib.pack(side='right')

    # URL library optional fields
    row_fields = tk.Frame(parent, bg=COLORS['card'])
    row_fields.pack(fill='x', pady=(0, 8))
    fields_head = tk.Frame(row_fields, bg=COLORS['card'])
    fields_head.pack(fill='x')
    app.lbl_url_library_fields = tk.Label(
        fields_head,
        text=T['lbl_url_library_fields'].format(len(getattr(app, 'url_library_field_names', []))),
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    )
    app.lbl_url_library_fields.pack(side='left')
    app.btn_url_fields_all = ttk.Button(
        fields_head,
        text=T['btn_select_all_fields'],
        command=app.select_all_url_library_fields,
    )
    app.btn_url_fields_all.pack(side='right', padx=(5, 0))
    app.btn_url_fields_none = ttk.Button(
        fields_head,
        text=T['btn_clear_fields'],
        command=app.clear_selected_url_library_fields,
    )
    app.btn_url_fields_none.pack(side='right')

    fields_box = tk.Frame(row_fields, bg=COLORS['card'])
    fields_box.pack(fill='x', pady=(2, 0))
    app.list_url_fields = tk.Listbox(
        fields_box,
        height=3,
        selectmode=tk.MULTIPLE,
        exportselection=False,
        relief='solid',
        borderwidth=1,
        highlightthickness=0,
        font=fonts['small'],
    )
    app.list_url_fields.pack(side='left', fill='x', expand=True)
    fields_scroll = ttk.Scrollbar(fields_box, orient='vertical', command=app.list_url_fields.yview)
    fields_scroll.pack(side='right', fill='y')
    app.list_url_fields.config(yscrollcommand=fields_scroll.set)
    app.list_url_fields.bind('<<ListboxSelect>>', app._on_url_library_fields_selected)
    app._refresh_url_library_fields_ui()

    # Preserved values across live language switch
    prev_max_dim = getattr(app, '_saved_max_dim', "500")
    prev_row_height = getattr(app, '_saved_row_height', str(int(DEFAULT_ROW_HEIGHT_PT)))
    prev_original = app.var_original.get() if getattr(app, 'var_original', None) is not None else False
    prev_write_orig = app.var_write_original.get() if getattr(app, 'var_write_original', None) is not None else False
    prev_bg = app.var_img_bg.get() if getattr(app, 'var_img_bg', None) is not None else EMBED_BG_WHITE

    # Row 1: Max Dimension + Row Height + Background radios
    row_dims = tk.Frame(parent, bg=COLORS['card'])
    row_dims.pack(fill='x', pady=(0, 6))

    dim_box = tk.Frame(row_dims, bg=COLORS['card'])
    dim_box.pack(side='left', padx=(0, 14))
    tk.Label(
        dim_box,
        text=T['lbl_img_size'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.entry_max_dim = ttk.Entry(dim_box, width=8)
    app.entry_max_dim.pack(anchor='w', pady=(2, 0))
    app.entry_max_dim.insert(0, prev_max_dim)

    rh_box = tk.Frame(row_dims, bg=COLORS['card'])
    rh_box.pack(side='left', padx=(0, 18))
    tk.Label(
        rh_box,
        text=T['lbl_row_height'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.entry_row_height = ttk.Entry(rh_box, width=8)
    app.entry_row_height.pack(anchor='w', pady=(2, 0))
    app.entry_row_height.insert(0, prev_row_height)

    bg_frame = tk.Frame(row_dims, bg=COLORS['card'])
    bg_frame.pack(side='left', anchor='n')
    tk.Label(
        bg_frame,
        text=T['lbl_img_bg'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    bg_radios = tk.Frame(bg_frame, bg=COLORS['card'])
    bg_radios.pack(anchor='w', pady=(2, 0))
    app.var_img_bg = tk.StringVar(value=prev_bg)
    tk.Radiobutton(
        bg_radios,
        text=T['opt_bg_white'],
        variable=app.var_img_bg,
        value=EMBED_BG_WHITE,
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
        activebackground=COLORS['card'],
    ).pack(side='left', padx=(0, 8))
    tk.Radiobutton(
        bg_radios,
        text=T['opt_bg_transparent'],
        variable=app.var_img_bg,
        value=EMBED_BG_TRANSPARENT,
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
        activebackground=COLORS['card'],
    ).pack(side='left')

    # Row 2: Checkboxes cleanly separated so they never clip on 600px / English / High-DPI
    row_checks = tk.Frame(parent, bg=COLORS['card'])
    row_checks.pack(fill='x')

    def _mk_chk(text, var, **kw):
        return tk.Checkbutton(
            row_checks,
            text=text,
            variable=var,
            bg=COLORS['card'],
            fg=COLORS['text_sub'],
            font=fonts['small'],
            activebackground=COLORS['card'],
            **kw,
        )

    app.var_original = tk.BooleanVar(value=prev_original)
    chk_original = _mk_chk(T['chk_original'], app.var_original, command=app._toggle_max_dim)
    chk_original.pack(side='left', padx=(0, 14))

    app.var_write_original = tk.BooleanVar(value=prev_write_orig)
    chk_wo = _mk_chk(T['chk_write_original'], app.var_write_original)
    chk_wo.pack(side='left')

    app._toggle_max_dim()
