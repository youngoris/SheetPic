"""Extract tab UI builder."""
import tkinter as tk
from tkinter import ttk

from ..image_ops import (
    EXTRACT_BG_ORIGINAL,
    EXTRACT_BG_WHITE,
    EXTRACT_SHAPE_ORIGINAL,
    EXTRACT_SHAPE_SQUARE,
)
from .theme import COLORS


def build_extract_tab(app, parent):
    """Build widgets for the Extract tab and bind them to `app`."""
    T = app.T
    fonts = app.fonts

    tk.Label(
        parent,
        text=T['sec_settings'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small_bold'],
    ).pack(anchor='w', pady=(0, 5))

    tk.Label(
        parent,
        text=T['lbl_img'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.combo_img = ttk.Combobox(parent, state="disabled")
    app.combo_img.pack(fill='x', pady=(2, 6))

    tk.Label(
        parent,
        text=T['lbl_code'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.combo_code = ttk.Combobox(parent, state="disabled")
    app.combo_code.pack(fill='x', pady=(2, 0))

    row_options = tk.Frame(parent, bg=COLORS['card'])
    row_options.pack(fill='x', pady=(10, 0))

    bg_val = app.var_extract_bg.get() if app.var_extract_bg is not None else EXTRACT_BG_ORIGINAL
    shape_val = app.var_extract_shape.get() if app.var_extract_shape is not None else EXTRACT_SHAPE_ORIGINAL

    bg_frame = tk.Frame(row_options, bg=COLORS['card'])
    bg_frame.pack(side='left', padx=(0, 24), anchor='n')
    tk.Label(
        bg_frame,
        text=T['lbl_extract_bg'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.var_extract_bg = tk.StringVar(value=bg_val)
    tk.Radiobutton(
        bg_frame,
        text=T['opt_extract_bg_original'],
        variable=app.var_extract_bg,
        value=EXTRACT_BG_ORIGINAL,
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
        activebackground=COLORS['card'],
    ).pack(anchor='w')
    tk.Radiobutton(
        bg_frame,
        text=T['opt_extract_bg_white'],
        variable=app.var_extract_bg,
        value=EXTRACT_BG_WHITE,
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
        activebackground=COLORS['card'],
    ).pack(anchor='w')

    shape_frame = tk.Frame(row_options, bg=COLORS['card'])
    shape_frame.pack(side='left', padx=(0, 18), anchor='n')
    tk.Label(
        shape_frame,
        text=T['lbl_extract_shape'],
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
    ).pack(anchor='w')
    app.var_extract_shape = tk.StringVar(value=shape_val)
    tk.Radiobutton(
        shape_frame,
        text=T['opt_extract_shape_original'],
        variable=app.var_extract_shape,
        value=EXTRACT_SHAPE_ORIGINAL,
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
        activebackground=COLORS['card'],
    ).pack(anchor='w')
    tk.Radiobutton(
        shape_frame,
        text=T['opt_extract_shape_square'],
        variable=app.var_extract_shape,
        value=EXTRACT_SHAPE_SQUARE,
        bg=COLORS['card'],
        fg=COLORS['text_sub'],
        font=fonts['small'],
        activebackground=COLORS['card'],
    ).pack(anchor='w')
