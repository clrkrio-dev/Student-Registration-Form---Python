"""Reusable, dependency-free modern styling helpers for Tkinter.

Only the Python standard library is used (tkinter / ttk).  The helpers keep
all three registration apps visually consistent: soft light background, white
cards, indigo accents, flat inputs, hover-aware buttons, tooltips and a status
bar.
"""

import tkinter as tk
from tkinter import ttk

# ---------------------------------------------------------------- palette ---
BG = "#F4F6FA"
CARD = "#FFFFFF"
PRIMARY = "#4F46E5"
PRIMARY_HOVER = "#4338CA"
PRIMARY_SOFT = "#EEF2FF"
ACCENT = "#0284C7"
TEXT = "#1E293B"
MUTED = "#64748B"
BORDER = "#E2E8F0"
SUCCESS = "#059669"
DANGER = "#DC2626"
WARNING = "#D97706"

# ----------------------------------------------------------------- fonts ----
FONT = ("Segoe UI", 10)
FONT_BOLD = ("Segoe UI Semibold", 10)
FONT_LABEL = ("Segoe UI Semibold", 10)
FONT_SMALL = ("Segoe UI", 9)
FONT_TITLE = ("Segoe UI", 22, "bold")
FONT_HEADING = ("Segoe UI Semibold", 16)
FONT_BADGE = ("Segoe UI", 13, "bold")


# ----------------------------------------------------------------- theme ----
def setup(root):
    """Apply the shared light theme to a Tk root and return the ttk Style."""
    root.configure(bg=BG)
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    style.configure(".", font=FONT, background=BG, foreground=TEXT)

    # Text fields -----------------------------------------------------------
    style.configure(
        "Modern.TEntry",
        fieldbackground=CARD,
        foreground=TEXT,
        insertcolor=PRIMARY,
        padding=(10, 8),
        borderwidth=1,
        lightcolor=BORDER,
        darkcolor=BORDER,
    )
    style.map(
        "Modern.TEntry",
        fieldbackground=[("focus", CARD)],
        foreground=[("focus", TEXT)],
        lightcolor=[("focus", PRIMARY)],
        darkcolor=[("focus", PRIMARY)],
    )
    style.configure(
        "Placeholder.TEntry",
        fieldbackground=CARD,
        foreground=MUTED,
        insertcolor=MUTED,
        padding=(10, 8),
        borderwidth=1,
        lightcolor=BORDER,
        darkcolor=BORDER,
    )
    style.map(
        "Placeholder.TEntry",
        lightcolor=[("focus", PRIMARY)],
        darkcolor=[("focus", PRIMARY)],
    )

    # Combobox --------------------------------------------------------------
    style.configure(
        "Modern.TCombobox",
        fieldbackground=CARD,
        background=CARD,
        foreground=TEXT,
        arrowcolor=MUTED,
        padding=(10, 8),
        borderwidth=1,
        lightcolor=BORDER,
        darkcolor=BORDER,
    )
    style.map(
        "Modern.TCombobox",
        fieldbackground=[("readonly", CARD)],
        foreground=[("readonly", TEXT)],
        background=[("active", PRIMARY_SOFT)],
        lightcolor=[("focus", PRIMARY)],
        darkcolor=[("focus", PRIMARY)],
    )

    # Choice buttons --------------------------------------------------------
    style.configure(
        "Modern.TCheckbutton", background=CARD, foreground=TEXT, font=FONT, spacing=6
    )
    style.map(
        "Modern.TCheckbutton",
        background=[("active", CARD)],
        foreground=[("active", PRIMARY)],
    )
    style.configure(
        "Modern.TRadiobutton", background=CARD, foreground=TEXT, font=FONT, spacing=6
    )
    style.map(
        "Modern.TRadiobutton",
        background=[("active", CARD)],
        foreground=[("active", PRIMARY)],
    )

    # Table and scrollbars --------------------------------------------------
    style.configure(
        "Modern.Treeview",
        background=CARD,
        fieldbackground=CARD,
        foreground=TEXT,
        rowheight=30,
        borderwidth=0,
        font=FONT,
    )
    style.configure(
        "Modern.Treeview.Heading",
        background=PRIMARY_SOFT,
        foreground=PRIMARY_HOVER,
        font=FONT_BOLD,
        borderwidth=0,
        relief="flat",
    )
    style.map(
        "Modern.Treeview",
        background=[("selected", "#DBEAFE")],
        foreground=[("selected", TEXT)],
    )
    style.map("Modern.Treeview.Heading", background=[("active", "#DBEAFE")])

    for orient in ("Vertical", "Horizontal"):
        style.configure(
            f"Modern.{orient}.TScrollbar",
            background="#CBD5E1",
            troughcolor=BG,
            borderwidth=0,
            arrowcolor=MUTED,
            relief="flat",
        )
    return style


# --------------------------------------------------------------- widgets ---
def card(parent, **kwargs):
    """A white panel with a subtle 1px border."""
    kwargs.setdefault("bg", CARD)
    kwargs.setdefault("highlightthickness", 1)
    kwargs.setdefault("highlightbackground", BORDER)
    return tk.Frame(parent, **kwargs)


def header(parent, title, subtitle, badge="SR"):
    """Top app bar with a coloured badge, title and subtitle."""
    bar = tk.Frame(parent, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
    bar.pack(fill="x", padx=18, pady=(18, 12))
    badge_label = tk.Label(
        bar, text=badge, font=FONT_BADGE, bg=PRIMARY, fg="#FFFFFF", width=3, height=2
    )
    badge_label.pack(side="left", padx=(18, 14), pady=15)
    texts = tk.Frame(bar, bg=CARD)
    texts.pack(side="left", pady=14)
    tk.Label(texts, text=title, font=FONT_HEADING, bg=CARD, fg=TEXT).pack(anchor="w")
    tk.Label(texts, text=subtitle, font=FONT_SMALL, bg=CARD, fg=MUTED).pack(anchor="w")
    return bar


def section(parent, text):
    """Small uppercase section heading used inside cards."""
    frame = tk.Frame(parent, bg=CARD)
    frame.pack(fill="x", padx=8, pady=(12, 2))
    tk.Label(
        frame, text=text.upper(), font=("Segoe UI Semibold", 9), bg=CARD, fg=PRIMARY
    ).pack(side="left")
    return frame


def form_row(parent, text, label_width=16):
    """Create a labelled row; pack child widgets into the returned frame."""
    row = tk.Frame(parent, bg=CARD)
    row.pack(fill="x", padx=8, pady=3)
    tk.Label(
        row, text=text, font=FONT_LABEL, bg=CARD, fg=TEXT, width=label_width, anchor="w"
    ).pack(side="left", padx=(8, 6))
    return row


def add(row, widget, padx=(0, 8), pady=4):
    """Pack a widget into a form row and return it."""
    widget.pack(side="left", padx=padx, pady=pady)
    return widget


def entry(parent, width=None, show=None, **kwargs):
    """Flat, padded ttk entry using the shared theme."""
    return ttk.Entry(parent, style="Modern.TEntry", width=width, show=show, **kwargs)


def add_placeholder(entry, placeholder):
    """Attach a grey placeholder to a themed ttk.Entry."""
    entry._placeholder = placeholder
    entry._placeholder_active = True
    entry.insert(0, placeholder)
    entry.configure(style="Placeholder.TEntry")

    def on_focus_in(event):
        if entry._placeholder_active:
            entry.delete(0, tk.END)
            entry.configure(style="Modern.TEntry")
            entry._placeholder_active = False

    def on_focus_out(event):
        if entry.get().strip() == "":
            entry.delete(0, tk.END)
            entry.insert(0, placeholder)
            entry.configure(style="Placeholder.TEntry")
            entry._placeholder_active = True
        else:
            entry.configure(style="Modern.TEntry")
            entry._placeholder_active = False

    def on_key(event):
        if entry._placeholder_active:
            entry.delete(0, tk.END)
            entry.configure(style="Modern.TEntry")
            entry._placeholder_active = False

    entry.bind("<FocusIn>", on_focus_in, add="+")
    entry.bind("<FocusOut>", on_focus_out, add="+")
    entry.bind("<KeyPress>", on_key, add="+")
    return entry


def fill(entry, value):
    """Programmatically set an entry's text while keeping placeholder styling right."""
    value = "" if value is None else str(value)
    entry.delete(0, tk.END)
    entry.insert(0, value)
    placeholder = getattr(entry, "_placeholder", None)
    active = placeholder is not None and value == placeholder
    entry.configure(style="Placeholder.TEntry" if active else "Modern.TEntry")
    entry._placeholder_active = active
    return entry


def is_placeholder(entry):
    """True when an entry currently only shows its placeholder text."""
    return bool(getattr(entry, "_placeholder_active", False))


def text(entry):
    """Entry text with an untouched placeholder treated as an empty value."""
    if is_placeholder(entry):
        return ""
    return entry.get().strip()


def button(parent, text, command=None, variant="primary", width=None, tip=None, **kwargs):
    """Flat button with hover feedback and an optional tooltip."""
    palettes = {
        "primary": (PRIMARY, "#FFFFFF", PRIMARY_HOVER),
        "secondary": (CARD, TEXT, PRIMARY_SOFT),
        "danger": (DANGER, "#FFFFFF", "#B91C1C"),
        "ghost": (BG, PRIMARY, PRIMARY_SOFT),
    }
    bg, fg, hover = palettes.get(variant, palettes["primary"])
    kwargs.pop("bg", None)
    kwargs.pop("fg", None)
    btn = tk.Button(
        parent,
        text=text,
        command=command,
        bg=bg,
        fg=fg,
        activebackground=hover,
        activeforeground=fg,
        relief="flat",
        bd=0,
        cursor="hand2",
        font=FONT_BOLD,
        padx=14,
        pady=7,
        width=width,
        **kwargs,
    )
    if variant == "secondary":
        btn.config(highlightthickness=1, highlightbackground=BORDER, highlightcolor=PRIMARY)
    btn.bind("<Enter>", lambda event: btn.config(bg=hover), add="+")
    btn.bind("<Leave>", lambda event: btn.config(bg=bg), add="+")
    if tip:
        tooltip(btn, tip)
    return btn


def tooltip(widget, text):
    """Small dark tooltip shown on hover."""
    state = {"window": None, "after": None}

    def show():
        if state["window"] is not None:
            return
        x = widget.winfo_rootx() + 12
        y = widget.winfo_rooty() + widget.winfo_height() + 6
        tip = tk.Toplevel(widget)
        tip.wm_overrideredirect(True)
        tip.wm_geometry(f"+{x}+{y}")
        tip.configure(bg=TEXT)
        tk.Label(
            tip,
            text=text,
            bg=TEXT,
            fg="#FFFFFF",
            font=FONT_SMALL,
            padx=9,
            pady=6,
            justify="left",
            wraplength=250,
        ).pack()
        state["window"] = tip

    def schedule(event=None):
        state["after"] = widget.after(350, show)

    def hide(event=None):
        if state["after"] is not None:
            widget.after_cancel(state["after"])
            state["after"] = None
        if state["window"] is not None:
            state["window"].destroy()
            state["window"] = None

    widget.bind("<Enter>", schedule, add="+")
    widget.bind("<Leave>", hide, add="+")
    widget.bind("<Destroy>", hide, add="+")
    return widget


def status_bar(parent, initial="Ready"):
    """Bottom status strip with a coloured status dot and message."""
    bar = tk.Frame(parent, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
    bar.pack(fill="x", padx=18, pady=(8, 14))
    dot = tk.Label(bar, text="●", font=FONT_SMALL, fg=SUCCESS, bg=CARD)
    dot.pack(side="left", padx=(12, 4), pady=7)
    message = tk.Label(bar, text=initial, font=FONT_SMALL, fg=MUTED, bg=CARD, anchor="w")
    message.pack(side="left", fill="x", expand=True, pady=7)
    tk.Label(
        bar,
        text="Student Registration System  •  v1.0",
        font=FONT_SMALL,
        fg=MUTED,
        bg=CARD,
    ).pack(side="right", padx=12)

    def set_status(text, kind="info"):
        colours = {
            "ready": SUCCESS,
            "info": ACCENT,
            "success": SUCCESS,
            "warning": WARNING,
            "error": DANGER,
        }
        colour = colours.get(kind, MUTED)
        message.config(text=text, fg=colour)
        dot.config(fg=colour)

    return bar, set_status


def scroll_area(parent):
    """Canvas + themed scrollbar + inner frame for long forms."""
    container = tk.Frame(parent, bg=BG)
    container.pack(fill="both", expand=True)
    canvas = tk.Canvas(container, bg=BG, highlightthickness=0, bd=0)
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar = ttk.Scrollbar(
        container,
        orient="vertical",
        command=canvas.yview,
        style="Modern.Vertical.TScrollbar",
    )
    scrollbar.pack(side="right", fill="y")
    canvas.configure(yscrollcommand=scrollbar.set)
    inner = tk.Frame(canvas, bg=BG)
    window = canvas.create_window((0, 0), window=inner, anchor="nw")
    inner.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>", lambda event: canvas.itemconfig(window, width=event.width))

    def on_mousewheel(event):
        canvas.yview_scroll(-1 * (event.delta // 120), "units")

    canvas.bind("<MouseWheel>", on_mousewheel)
    inner.bind("<MouseWheel>", on_mousewheel)
    return canvas, inner


def listbox(parent, height=8, width=44):
    """Light-themed multiple-selection listbox."""
    return tk.Listbox(
        parent,
        height=height,
        width=width,
        selectmode="multiple",
        bg=CARD,
        fg=TEXT,
        selectbackground=PRIMARY,
        selectforeground="#FFFFFF",
        activestyle="none",
        borderwidth=0,
        highlightthickness=1,
        highlightbackground=BORDER,
        highlightcolor=PRIMARY,
        font=FONT,
    )


def tree(parent, columns, headings=None, widths=None):
    """Themed Treeview with photo column (#0), vertical and horizontal bars."""
    frame = tk.Frame(parent, bg=CARD)
    frame.pack(fill="both", expand=True, padx=8, pady=(4, 10))
    view = ttk.Treeview(frame, columns=columns, show="tree headings", style="Modern.Treeview")
    view.heading("#0", text="Photo")
    view.column("#0", width=58, minwidth=58, stretch=False)
    headings = headings or columns
    widths = widths or [120] * len(columns)
    for column, heading, width in zip(columns, headings, widths):
        view.heading(column, text=heading)
        view.column(column, width=width, minwidth=90, anchor="w", stretch=False)

    vertical = ttk.Scrollbar(
        frame, orient="vertical", command=view.yview, style="Modern.Vertical.TScrollbar"
    )
    horizontal = ttk.Scrollbar(
        frame, orient="horizontal", command=view.xview, style="Modern.Horizontal.TScrollbar"
    )
    view.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    vertical.pack(side="right", fill="y")
    horizontal.pack(side="bottom", fill="x")
    view.pack(side="left", fill="both", expand=True)
    return view


def search_field(parent, placeholder="Search records", width=24):
    """Search entry with placeholder handling helpers attached."""
    field = entry(parent, width=width)
    add_placeholder(field, placeholder)
    tooltip(field, "Type to filter records instantly")
    return field
