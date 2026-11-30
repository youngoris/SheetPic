"""UI color palette and cross-platform font configuration."""
import platform
from tkinter import ttk

COLORS = {
    'bg': '#F0F0F0',
    'card': '#FFFFFF',
    'primary': '#2563EB',
    'primary_hov': '#1D4ED8',
    'danger': '#DC2626',
    'text': '#1F2937',
    'text_sub': '#666666',
    'success': '#10B981',
    'border': '#DDDDDD',
    'disabled_bg': '#CCCCCC',
    'disabled_fg': '#555555',
}


def get_platform_fonts():
    """Return consistent (ui_family, mono_family) fonts per OS."""
    system = platform.system()
    if system == "Darwin":
        return "PingFang SC", "Menlo"
    if system == "Windows":
        return "Microsoft YaHei UI", "Consolas"
    return "DejaVu Sans", "DejaVu Sans Mono"


def get_fonts():
    ui_family, mono_family = get_platform_fonts()
    return {
        'base': (ui_family, 11),
        'bold': (ui_family, 11, "bold"),
        'small': (ui_family, 10),
        'small_bold': (ui_family, 10, "bold"),
        'mono': (mono_family, 10),
    }


def apply_ttk_style():
    """Configure ttk theme and styles consistently across platforms."""
    fonts = get_fonts()
    base_font = fonts['base']
    bold_font = fonts['bold']

    style = ttk.Style()
    style.theme_use('clam')

    style.configure(".", background=COLORS['card'], foreground=COLORS['text'], font=base_font)
    style.configure("TFrame", background=COLORS['card'])
    style.configure("TEntry", fieldbackground="#F5F5F5", bordercolor=COLORS['border'], padding=5)
    style.configure("TButton", background="#E8E8E8", foreground=COLORS['text'], borderwidth=0, font=base_font)
    style.map(
        "TButton",
        background=[('active', '#D8D8D8'), ('disabled', COLORS['disabled_bg'])],
        foreground=[('disabled', COLORS['disabled_fg'])],
    )
    style.configure(
        "Primary.TButton",
        background=COLORS['primary'],
        foreground="white",
        font=bold_font,
        borderwidth=0,
    )
    style.map(
        "Primary.TButton",
        background=[('active', COLORS['primary_hov']), ('disabled', COLORS['disabled_bg'])],
        foreground=[('disabled', COLORS['disabled_fg'])],
    )
    style.configure(
        "Danger.TButton",
        background=COLORS['danger'],
        foreground="white",
        font=bold_font,
        borderwidth=0,
    )
    style.map(
        "Danger.TButton",
        background=[('disabled', COLORS['disabled_bg'])],
        foreground=[('disabled', COLORS['disabled_fg'])],
    )
    style.configure(
        "Green.Horizontal.TProgressbar",
        background=COLORS['success'],
        troughcolor="#DDDDDD",
        bordercolor=COLORS['card'],
        thickness=6,
    )
    style.configure("TNotebook", background="#FFFFFF", borderwidth=0)
    style.configure(
        "TNotebook.Tab",
        font=base_font,
        padding=[16, 6],
        background="#E0E0E0",
        foreground="#555555",
    )
    style.map(
        "TNotebook.Tab",
        background=[("selected", "#FFFFFF"), ("!selected", "#E0E0E0")],
        foreground=[("selected", "#1F2937"), ("!selected", "#888888")],
    )
    return fonts
