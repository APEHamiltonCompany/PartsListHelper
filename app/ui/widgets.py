"""Tk field widgets generated from SharePoint field metadata."""
from __future__ import annotations

import tkinter as tk
from tkinter import ttk

from ..schema import Field

PREFILL_BG = "#fff8d6"
INVALID_BG = "#ffd9d9"
NORMAL_BG = "#ffffff"
HINT_COLOR = "#777777"
NUMERIC_TYPES = ("Number", "Currency", "Integer")
PREFILL_ENTRY_STYLE = "Prefill.TEntry"
PREFILL_COMBO_STYLE = "Prefill.TCombobox"
INVALID_ENTRY_STYLE = "Invalid.TEntry"
INVALID_COMBO_STYLE = "Invalid.TCombobox"


def configure_styles(widget: tk.Misc) -> None:
    """Register the prefilled/invalid ttk styles once per interpreter."""
    style = ttk.Style(widget)
    style.configure(PREFILL_ENTRY_STYLE, fieldbackground=PREFILL_BG)
    style.configure(PREFILL_COMBO_STYLE, fieldbackground=PREFILL_BG)
    style.configure(INVALID_ENTRY_STYLE, fieldbackground=INVALID_BG)
    style.configure(INVALID_COMBO_STYLE, fieldbackground=INVALID_BG)


def _numeric_ok(proposed: str) -> bool:
    if proposed in ("", "-", "$", "-$"):
        return True
    cleaned = proposed.replace("$", "").replace(",", "").replace("-", "")
    if cleaned.count(".") > 1:
        return False
    return all(char.isdigit() or char == "." for char in cleaned)


def _as_bool(value) -> bool:
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in ("1", "true", "yes", "y", "on")


def _option_key(text) -> str:
    return " ".join(str(text or "").split()).lower()


def bind_mousewheel(canvas: tk.Canvas, area: tk.Misc) -> None:
    """Scroll ``canvas`` with the wheel while the pointer is over ``area``."""

    def on_wheel(event):
        widget = event.widget
        if isinstance(widget, (tk.Listbox, tk.Text)):
            first, last = widget.yview()
            if (first, last) != (0.0, 1.0):
                return None
        first, last = canvas.yview()
        if first <= 0.0 and last >= 1.0:
            return "break" if isinstance(widget, ttk.Combobox) else None
        step = int(-event.delta / 120) or (-1 if event.delta > 0 else 1)
        canvas.yview_scroll(step, "units")
        return "break"

    def on_enter(_event=None) -> None:
        area.bind_all("<MouseWheel>", on_wheel)

    def on_leave(_event=None) -> None:
        try:
            widget = area.winfo_containing(area.winfo_pointerx(), area.winfo_pointery())
        except tk.TclError:
            widget = None
        if widget is not None and str(widget).startswith(str(area)):
            return
        area.unbind_all("<MouseWheel>")

    area.bind("<Enter>", on_enter, add="+")
    area.bind("<Leave>", on_leave, add="+")


class Tooltip:
    """Small hover bubble used for field descriptions."""

    def __init__(self, widget: tk.Misc, text: str, delay: int = 600):
        self.widget = widget
        self.text = str(text or "")
        self.delay = delay
        self.tip: tk.Toplevel | None = None
        self.after_id: str | None = None
        if self.text:
            widget.bind("<Enter>", self._schedule, add="+")
            widget.bind("<Leave>", self._hide, add="+")
            widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, _event=None) -> None:
        self._cancel()
        self.after_id = self.widget.after(self.delay, self._show)

    def _cancel(self) -> None:
        if self.after_id is not None:
            try:
                self.widget.after_cancel(self.after_id)
            except Exception:
                pass
            self.after_id = None

    def _show(self) -> None:
        if self.tip is not None or not self.text:
            return
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.tip = tk.Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        self.tip.wm_geometry(f"+{x}+{y}")
        tk.Label(
            self.tip,
            text=self.text,
            justify="left",
            background="#ffffe0",
            relief="solid",
            borderwidth=1,
            wraplength=320,
        ).pack()

    def _hide(self, _event=None) -> None:
        self._cancel()
        if self.tip is not None:
            self.tip.destroy()
            self.tip = None


class FieldEditor:
    """One labelled input for a SharePoint field, with get/set and prefill marking."""

    def __init__(self, parent: tk.Misc, field: Field, value="", on_change=None, options=None, on_wheel=None):
        self.field = field
        self.on_change = on_change
        self.on_wheel = on_wheel
        self.options = [str(item) for item in (field.choices if options is None else options)]
        self.var = None
        self.widget = None
        self.container = ttk.Frame(parent)
        self.container.columnconfigure(0, weight=1)
        body = self._build(value)
        if self.widget is None:
            self.widget = body
        body.grid(row=0, column=0, sticky="ew")
        self._prefilled = False
        self._invalid = False

    # -- construction -----------------------------------------------------
    def _build(self, value):
        kind = (self.field.type or "Text").strip()
        if kind == "Note":
            widget = tk.Text(self.container, height=4, width=40, wrap="word", undo=True)
            widget.insert("1.0", "" if value is None else str(value))
            widget.bind("<KeyRelease>", self._changed)
            widget.bind("<FocusOut>", self._changed)
            return widget
        if kind == "MultiChoice":
            return self._build_multichoice(value)
        if kind == "Boolean":
            self.var = tk.BooleanVar(value=_as_bool(value))
            return ttk.Checkbutton(self.container, variable=self.var, command=self._changed)
        if kind == "Choice":
            self.var = tk.StringVar(value="" if value is None else str(value))
            widget = ttk.Combobox(
                self.container,
                textvariable=self.var,
                values=list(self.options),
                state="normal" if self.field.fill_in else "readonly",
                width=38,
            )
            widget.bind("<<ComboboxSelected>>", self._changed)
            if self.field.fill_in:
                widget.bind("<KeyRelease>", self._changed)
                widget.bind("<FocusOut>", self._changed)
            widget.bind("<MouseWheel>", self._wheel)
            return widget
        self.var = tk.StringVar(value="" if value is None else str(value))
        widget = ttk.Entry(self.container, textvariable=self.var, width=40)
        if kind in NUMERIC_TYPES:
            widget.configure(validate="key", validatecommand=(widget.register(_numeric_ok), "%P"))
        widget.bind("<KeyRelease>", self._changed)
        widget.bind("<FocusOut>", self._changed)
        return widget

    def _build_multichoice(self, value):
        frame = ttk.Frame(self.container)
        frame.columnconfigure(0, weight=1)
        self.filter_var = tk.StringVar(value="")
        filter_row = ttk.Frame(frame)
        filter_row.grid(row=0, column=0, columnspan=2, sticky="ew")
        filter_row.columnconfigure(0, weight=1)
        self.filter_entry = ttk.Entry(filter_row, textvariable=self.filter_var, width=24)
        self.filter_entry.grid(row=0, column=0, sticky="ew")
        self.filter_entry.bind("<KeyRelease>", self._refilter)
        ttk.Label(filter_row, text="Type to filter", foreground=HINT_COLOR).grid(
            row=0, column=1, sticky="w", padx=(6, 0)
        )
        if self.field.fill_in:
            ttk.Button(filter_row, text="\u2713 Add", command=self.add_typed).grid(
                row=0, column=2, sticky="e", padx=(6, 0)
            )
            self.filter_entry.bind("<Return>", self._add_typed_event)
        self.listbox = tk.Listbox(
            frame, selectmode="multiple", height=8, exportselection=False
        )
        self.listbox.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        scroll = ttk.Scrollbar(frame, orient="vertical", command=self.listbox.yview)
        scroll.grid(row=1, column=1, sticky="ns", pady=(4, 0))
        self.listbox.configure(yscrollcommand=scroll.set)
        self.listbox.bind("<<ListboxSelect>>", self._on_select)
        self.selected_var = tk.StringVar(value="")
        ttk.Label(frame, textvariable=self.selected_var, foreground=HINT_COLOR).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=(2, 0)
        )
        self._selected: list[str] = []
        self._visible: list[str] = []
        self._rendering = False
        self._render_options()
        self.set(value)
        self.widget = self.listbox
        return frame

    def _render_options(self) -> None:
        needle = _option_key(self.filter_var.get())
        self._visible = [item for item in self.options if not needle or needle in _option_key(item)]
        self._rendering = True
        try:
            self.listbox.delete(0, "end")
            for item in self._visible:
                self.listbox.insert("end", item)
            for index, item in enumerate(self._visible):
                if item in self._selected:
                    self.listbox.selection_set(index)
        finally:
            self._rendering = False

    def _refresh_selected_label(self) -> None:
        self.selected_var.set(
            "Selected: " + ", ".join(self._selected) if self._selected else "Selected: none"
        )

    def _refilter(self, _event=None) -> None:
        self._render_options()

    def _on_select(self, _event=None) -> None:
        if self._rendering:
            return
        chosen = [self._visible[index] for index in self.listbox.curselection()]
        kept = [item for item in self._selected if item not in self._visible]
        self._selected = [item for item in self.options if item in chosen or item in kept]
        self._refresh_selected_label()
        self._changed()

    def _add_typed_event(self, _event=None):
        self.add_typed()
        return "break"

    def add_typed(self) -> None:
        text = " ".join(self.filter_var.get().split())
        if not text:
            return
        existing = next(
            (item for item in self.options if _option_key(item) == _option_key(text)), None
        )
        value = existing if existing is not None else text
        if existing is None:
            self.options.append(value)
        if value not in self._selected:
            self._selected.append(value)
        self.filter_var.set("")
        self._render_options()
        self._refresh_selected_label()
        self._changed()

    def _wheel(self, event):
        if self.on_wheel is not None:
            self.on_wheel(event)
        return "break"

    @staticmethod
    def _as_list(value) -> list[str]:
        if isinstance(value, (list, tuple, set)):
            return [str(item) for item in value]
        return [item.strip() for item in str(value or "").split(";") if item.strip()]

    # -- values -----------------------------------------------------------
    def get(self):
        kind = (self.field.type or "Text").strip()
        if kind == "Note":
            return self.widget.get("1.0", "end-1c")
        if kind == "MultiChoice":
            return list(self._selected)
        if kind == "Boolean":
            return bool(self.var.get())
        return self.var.get()

    def set(self, value) -> None:
        kind = (self.field.type or "Text").strip()
        if kind == "Note":
            self.widget.delete("1.0", "end")
            self.widget.insert("1.0", "" if value is None else str(value))
            return
        if kind == "MultiChoice":
            selected = self._as_list(value)
            if self.field.fill_in:
                for item in selected:
                    if item not in self.options:
                        self.options.append(item)
            self._selected = [item for item in self.options if item in selected]
            self._render_options()
            self._refresh_selected_label()
            return
        if kind == "Boolean":
            self.var.set(_as_bool(value))
            return
        self.var.set("" if value is None else str(value))

    # -- appearance -------------------------------------------------------
    def set_prefilled(self, flag: bool) -> None:
        self._prefilled = bool(flag)
        self._apply_style()

    def set_invalid(self, flag: bool) -> None:
        self._invalid = bool(flag)
        self._apply_style()

    def _apply_style(self) -> None:
        if isinstance(self.widget, ttk.Combobox):
            if self._invalid:
                self.widget.configure(style=INVALID_COMBO_STYLE)
            elif self._prefilled:
                self.widget.configure(style=PREFILL_COMBO_STYLE)
            else:
                self.widget.configure(style="TCombobox")
            return
        if isinstance(self.widget, ttk.Entry):
            if self._invalid:
                self.widget.configure(style=INVALID_ENTRY_STYLE)
            elif self._prefilled:
                self.widget.configure(style=PREFILL_ENTRY_STYLE)
            else:
                self.widget.configure(style="TEntry")
            return
        if isinstance(self.widget, (tk.Text, tk.Listbox)):
            if self._invalid:
                self.widget.configure(bg=INVALID_BG)
            elif self._prefilled:
                self.widget.configure(bg=PREFILL_BG)
            else:
                self.widget.configure(bg=NORMAL_BG)

    # -- events -----------------------------------------------------------
    def _changed(self, _event=None) -> None:
        if self.on_change is not None:
            self.on_change(self.field.internal_name, self.get())


def hint_text(field: Field) -> str:
    """Short grey hint shown under a field, empty when the type needs none."""
    kind = (field.type or "").strip()
    if kind == "DateTime":
        return "YYYY-MM-DD"
    if kind == "UserMulti":
        return "E-mail addresses, separated by ;"
    if kind == "User":
        return "E-mail address"
    if kind == "Lookup":
        return "Item id"
    return ""
