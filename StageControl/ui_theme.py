"""
Look of the Transfer Star control panel, so both transfer stages look the same.

Colours, fonts and button styles follow wanglabq/OnWay-Transfer-Stage-Star:
ui/ui_theme.py, ui/control_panel.py and [ControlPanel.UI] in its config.ini.
"""
import tkinter as tk
from tkinter import font as tkfont

T = dict(
    bg="#F5F5F5",         # page background
    panel="#FFFFFF",      # cards
    border="#E0E0E0",     # card border
    grid="#E6E6E6",       # plot grid
    accent="#1A73E8",     # focused input
    accent2="#D32F2F",    # attention
    accent3="#2E7D32",    # live
    text="#212121",
    text_dim="#757575",
    entry_bg="#FAFAFA",
)
UI_BG, UI_FG, UI_BORDER = "white", "black", "black"
ACTIVE_BG, ACTIVE_FG = "#331ef0", "#f5dbab"
BUSY_BG = "#FFB300"      # something runs by itself

SIZES = dict(title=13, label=11, button=10, stop=13, table=13, focus=12, coord=10, small=9)


def font(kind: str, bold: bool = False):
    family = "Aptos" if "Aptos" in _families() else "Segoe UI"
    return (family, SIZES[kind], "bold") if bold else (family, SIZES[kind])


def _families(cache=[]):
    if not cache:
        cache.append(set(tkfont.families()))
    return cache[0]


def card(parent, **grid):
    f = tk.Frame(parent, bg=T["panel"], highlightbackground=T["border"], highlightthickness=1)
    f.grid(**grid)
    return f


def frame(parent):
    return tk.Frame(parent, bg=T["panel"])


def label(parent, text="", kind="label", bold=False, fg=UI_FG, **kw):
    return tk.Label(parent, text=text, font=font(kind, bold), bg=T["panel"], fg=fg, **kw)


def entry(parent, var, width, kind="table", justify="left"):
    return tk.Entry(
        parent, textvariable=var, width=width, justify=justify, font=font(kind),
        bg=T["entry_bg"], fg=T["text"], insertbackground=T["accent"], relief="flat",
        highlightthickness=1, highlightbackground=T["border"], highlightcolor=T["accent"],
        disabledbackground=T["panel"], disabledforeground=T["text_dim"],
    )


def button(parent, text, command=None, width=8, **kw):
    # takefocus=0: Tab + Space must never start a move.
    return tk.Button(
        parent, text=text, command=command or (lambda: None), width=width, takefocus=0,
        font=font("button", True), bg=UI_BG, fg=UI_FG, activebackground=ACTIVE_BG,
        activeforeground=ACTIVE_FG, relief="solid", bd=1, highlightthickness=1,
        highlightbackground=UI_BORDER, **kw)


def stop_button(parent, text, command, width=8, big=False, **kw):
    b = button(parent, text, command, width, **kw)
    b.configure(fg="red", activeforeground="red", activebackground=UI_BG)
    if big:
        b.configure(font=font("stop", True), bd=2)
    return b


def paint(btn, on: bool):
    """Selected (blue) or normal (white) button."""
    bg, fg = (ACTIVE_BG, ACTIVE_FG) if on else (UI_BG, UI_FG)
    btn.configure(bg=bg, fg=fg, activebackground=bg, activeforeground=fg)


def paint_lock(btn, locked: bool):
    bg, fg = (ACTIVE_FG, ACTIVE_BG) if locked else (ACTIVE_BG, ACTIVE_FG)
    btn.configure(text="Lock" if locked else "Unlock", bg=bg, fg=fg, activebackground=bg, activeforeground=fg)


def toggle(parent, text, var, command=None, width=8):
    """Button that switches a BooleanVar and shows its state."""
    def click():
        var.set(not var.get())
        if command:
            command()
    b = button(parent, text, click, width)
    var.trace_add("write", lambda *_: paint(b, var.get()))
    paint(b, var.get())
    return b


def show(widget, **values):
    """Set only what changed: redrawing costs processor time that the live view needs."""
    values = {k: v for k, v in values.items() if str(widget.cget(k)) != str(v)}
    if values:
        widget.configure(**values)


def add_lines(box, text, keep=1000):
    """Add to a read-only Text and drop the oldest lines, or it grows all day."""
    box.configure(state="normal")
    box.insert("end", text + "\n")
    box.delete("1.0", f"end-{keep + 1}l")
    box.see("end")
    box.configure(state="disabled")


def popup(root, title, text):
    """Help window. Not modal: Stop stays reachable."""
    win = tk.Toplevel(root, bg=T["bg"])
    win.title(title)
    win.resizable(False, False)
    win.transient(root)
    p = tk.Frame(win, bg=T["panel"], highlightbackground=T["border"], highlightthickness=1)
    p.pack(padx=10, pady=10)
    label(p, title, "title", True, anchor="w").pack(fill="x", padx=10, pady=(6, 8))
    label(p, text, justify="left", anchor="w", wraplength=620).pack(fill="x", padx=10, pady=(0, 10))
    button(p, "Close", win.destroy, 10).pack(pady=(0, 8))
    win.geometry(f"+{root.winfo_rootx() + 60}+{root.winfo_rooty() + 60}")
    return win
