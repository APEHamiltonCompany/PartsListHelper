"""Tkinter wizard for PartsListHelper."""
from __future__ import annotations

import json
import logging
import queue
import sys
import threading
import traceback
import webbrowser
from collections import Counter
from logging.handlers import RotatingFileHandler
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from urllib.parse import urlparse
import tkinter as tk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    DND_FILES = None
    TkinterDnD = None

from ..settings import user_dir
from ..sharepoint.client import absolute_url
from .controller import WizardController
from .widgets import FieldEditor, Tooltip, bind_mousewheel, configure_styles, hint_text

APP_TITLE = "Parts List Helper"
TESTING_APP_TITLE = "Parts Request for Testing"
WINDOW_SIZE = "1100x760"
LOG_FILENAME = "partslisthelper.log"
LOG_MAX_BYTES = 1024 * 1024
POLL_MS = 100
DEBOUNCE_MS = 500
STEP_TITLES = (
    "Project & CPR/SO",
    "Custom parts",
    "Part details",
    "Files",
    "Review",
    "Submit & results",
)
TESTING_STEP_TITLES = (
    "Project & SO",
    "Pick lines",
    "Header & review",
    "Save & upload",
    "Notify",
)
STATUS_COLORS = {
    "current": ("#1a5d1a", "#d8f0d8"),
    "changed": ("#8a4b00", "#ffe9c7"),
    "missing": ("#8b0000", "#ffd9d9"),
}
CHECK_COLUMNS = ("status", "type", "cpr_item", "cpr_qty", "so_item", "so_qty", "note")
CHECK_HEADINGS = {
    "status": "Status",
    "type": "Type",
    "cpr_item": "CPR item",
    "cpr_qty": "CPR qty",
    "so_item": "SO item",
    "so_qty": "SO qty",
    "note": "Note",
}
CHECK_WIDTHS = {
    "status": 110,
    "type": 70,
    "cpr_item": 170,
    "cpr_qty": 70,
    "so_item": 170,
    "so_qty": 70,
    "note": 260,
}
PART_COLUMNS = ("sel", "name", "sk", "ape", "qty", "check", "status", "links", "existing", "add_qty")
PART_HEADINGS = {
    "sel": "Sel",
    "name": "Part name",
    "sk": "SK P/N",
    "ape": "APE ID",
    "qty": "Qty",
    "check": "Check status",
    "status": "Status",
    "links": "Links",
    "existing": "In SharePoint",
    "add_qty": "Add qty",
}
PART_WIDTHS = {
    "sel": 40,
    "name": 240,
    "sk": 120,
    "ape": 110,
    "qty": 60,
    "check": 120,
    "status": 100,
    "links": 150,
    "existing": 130,
    "add_qty": 70,
}
FILE_COLUMNS = ("sel", "path", "folder", "field", "note")
FILE_HEADINGS = {
    "sel": "Sel",
    "path": "File",
    "folder": "SharePoint folder",
    "field": "Field",
    "note": "Status",
}
FILE_WIDTHS = {"sel": 40, "path": 320, "folder": 260, "field": 150, "note": 180}
REVIEW_COLUMNS = ("part", "title", "f1", "f2", "f3", "f4", "files", "validation", "notfilled", "duplicates")
REVIEW_HEADINGS = {
    "part": "Part",
    "title": "Title",
    "files": "Files",
    "validation": "Validation",
    "notfilled": "Not filled",
    "duplicates": "Duplicates",
}
REVIEW_WIDTHS = {
    "part": 50,
    "title": 200,
    "f1": 120,
    "f2": 120,
    "f3": 120,
    "f4": 120,
    "files": 60,
    "validation": 150,
    "notfilled": 200,
    "duplicates": 220,
}
COMPLETENESS_COLUMNS = ("part", "sk", "ape", "status", "missing", "package", "labware", "link")
COMPLETENESS_HEADINGS = {
    "part": "Part",
    "sk": "SK P/N",
    "ape": "APE ID",
    "status": "Status",
    "missing": "Missing required fields",
    "package": "Test Package File",
    "labware": "Labware Definition",
    "link": "Entry",
}
COMPLETENESS_WIDTHS = {
    "part": 200,
    "sk": 110,
    "ape": 100,
    "status": 140,
    "missing": 260,
    "package": 110,
    "labware": 110,
    "link": 260,
}
CHECKED = "\u2611"
UNCHECKED = "\u2610"
OK_MARK = "\u2713"
FAIL_MARK = "\u2717"


def _setup_logging() -> logging.Logger:
    logger = logging.getLogger("partslisthelper")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    try:
        handler = RotatingFileHandler(
            user_dir() / LOG_FILENAME,
            maxBytes=LOG_MAX_BYTES,
            backupCount=1,
            encoding="utf-8",
        )
    except OSError:
        return logger
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    logger.addHandler(handler)
    return logger


def _fmt(value) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _step_classes(mode: str) -> tuple:
    if mode == "testing":
        from .testing_steps import HeaderStep, NotifyStep, PickLinesStep, SaveUploadStep

        return (GateStep, PickLinesStep, HeaderStep, SaveUploadStep, NotifyStep)
    return (GateStep, PartsStep, DetailsStep, FilesStep, ReviewStep, SubmitStep)


class StepFrame(ttk.Frame):
    """Base class for one wizard step."""

    def __init__(self, parent, app: "WizardApp"):
        super().__init__(parent)
        self.app = app
        self.controller = app.controller
        self.build()

    def build(self) -> None:
        raise NotImplementedError

    def on_enter(self) -> None:
        pass

    def commit(self) -> None:
        pass

    def can_advance(self) -> tuple[bool, str]:
        return True, ""

    def show_progress(self, index: int, total: int, part_key: str) -> None:
        pass


class GateStep(StepFrame):
    """Step 1: project folder, current CPR/SO and the check results."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        folder_box = ttk.LabelFrame(self, text="Project folder", padding=8)
        folder_box.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        folder_box.columnconfigure(0, weight=1)
        self.folder_var = tk.StringVar(value="(none)")
        ttk.Label(folder_box, textvariable=self.folder_var).grid(row=0, column=0, sticky="w")
        ttk.Button(folder_box, text="Choose project folder", command=self.choose_folder).grid(
            row=0, column=1, sticky="e"
        )

        gate = ttk.LabelFrame(self, text="Current CPR and sales order", padding=8)
        gate.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        gate.columnconfigure(1, weight=1)
        ttk.Label(gate, text="CPR:").grid(row=0, column=0, sticky="w")
        self.cpr_var = tk.StringVar(value="not recorded")
        ttk.Label(gate, textvariable=self.cpr_var).grid(row=0, column=1, sticky="w")
        self.cpr_badge = tk.Label(gate, text="", padx=6)
        self.cpr_badge.grid(row=0, column=2, sticky="e")
        ttk.Label(gate, text="SO:").grid(row=1, column=0, sticky="w")
        self.so_var = tk.StringVar(value="not recorded")
        ttk.Label(gate, textvariable=self.so_var).grid(row=1, column=1, sticky="w")
        self.so_badge = tk.Label(gate, text="", padx=6)
        self.so_badge.grid(row=1, column=2, sticky="e")

        self.run_var = tk.StringVar(value="")
        tk.Label(
            gate,
            textvariable=self.run_var,
            fg="#555555",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=2, column=0, columnspan=3, sticky="ew", pady=(6, 0))

        buttons = ttk.Frame(gate)
        buttons.grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.confirm_button = ttk.Button(
            buttons,
            text="Confirm these are the most current",
            command=self.confirm,
        )
        self.confirm_button.pack(side="left", padx=(0, 6))
        ttk.Button(buttons, text="Select CPR (.docx)\u2026", command=self.select_cpr).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Select SO (.xlsx)\u2026", command=self.select_so).pack(
            side="left", padx=(0, 6)
        )
        self.run_button = ttk.Button(buttons, text="Run SO/CPR check", command=self.run_check)
        self.run_button.pack(side="left")
        self.repeat_button = None
        if self.app.mode != "testing":
            self.repeat_button = ttk.Button(
                buttons,
                text="Check Parts List for repeats",
                command=self.check_repeats,
            )
            self.repeat_button.pack(side="left", padx=(6, 0))

        self.pending_var = tk.StringVar(value="")
        tk.Label(gate, textvariable=self.pending_var, fg="#555555", anchor="w").grid(
            row=4, column=0, columnspan=3, sticky="ew", pady=(6, 0)
        )
        ttk.Label(
            gate,
            text="Select the most current CPR. File names are not used to pick it.",
            foreground="#555555",
        ).grid(row=5, column=0, columnspan=3, sticky="w", pady=(4, 0))
        self.error_var = tk.StringVar(value="")
        tk.Label(
            gate,
            textvariable=self.error_var,
            fg="#b00020",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=6, column=0, columnspan=3, sticky="ew")
        self.repeat_var = tk.StringVar(value="")
        tk.Label(
            gate,
            textvariable=self.repeat_var,
            fg="#1f4e9c",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=7, column=0, columnspan=3, sticky="ew", pady=(6, 0))

        results = ttk.LabelFrame(self, text="Check results", padding=8)
        results.grid(row=2, column=0, sticky="nsew")
        results.columnconfigure(0, weight=1)
        results.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(results, columns=CHECK_COLUMNS, show="headings", height=8)
        for column in CHECK_COLUMNS:
            self.tree.heading(column, text=CHECK_HEADINGS[column])
            self.tree.column(column, width=CHECK_WIDTHS[column], anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(results, orient="vertical", command=self.tree.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=scroll.set)
        self.notes_var = tk.StringVar(value="")
        tk.Label(
            results,
            textvariable=self.notes_var,
            fg="#8a4b00",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))

    # -- actions ----------------------------------------------------------
    def choose_folder(self) -> None:
        folder = filedialog.askdirectory(
            title="Choose the project folder",
            initialdir=str(self.controller.project_folder or Path.home()),
            parent=self.app.root,
        )
        if folder:
            self.app.open_folder(folder)

    def confirm(self) -> None:
        self.error_var.set("")
        if self.app.mode == "testing":
            if not self.controller.confirm_current_so():
                self.error_var.set(
                    "The recorded sales order must still match the check before confirming."
                )
                return
            self.refresh()
            self.app.update_nav()
            self.app.set_status("Confirmed the current sales order")
            return
        if not self.controller.confirm_current():
            self.error_var.set(
                "The recorded CPR and SO must both still match the check before confirming."
            )
            return
        self.refresh()
        self.app.update_nav()
        self.app.set_status("Confirmed the current CPR and SO")

    def select_cpr(self) -> None:
        path = filedialog.askopenfilename(
            title="Select the current CPR",
            initialdir=str(self.controller.project_folder or Path.home()),
            filetypes=[("Word documents", "*.docx")],
            parent=self.app.root,
        )
        if path:
            self._select(cpr_path=path)

    def select_so(self) -> None:
        path = filedialog.askopenfilename(
            title="Select the current sales order",
            initialdir=str(self.controller.project_folder or Path.home()),
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm")],
            parent=self.app.root,
        )
        if path:
            self._select(so_path=path)

    def _select(self, cpr_path=None, so_path=None) -> None:
        errors = self.controller.select_files(cpr_path=cpr_path, so_path=so_path)
        self.error_var.set("\n".join(errors))
        self.refresh()
        self.app.update_nav()
        if not errors:
            self.app.set_status("Selection accepted; run the check to record it")

    def run_check(self) -> None:
        self.error_var.set("")
        self.app.set_status("Running the SO/CPR check\u2026")
        self.app.run_async(self.controller.run_check, self._after_check)

    def _after_check(self, summary, error) -> None:
        if error is not None:
            self.error_var.set(str(error))
            self.app.set_status("Check failed", error=True)
            return
        self.refresh()
        self.app.update_nav()
        message = f"Check complete: {summary.get('rows')}"
        if summary.get("note"):
            message += f" \u2014 {summary['note']}"
        self.app.set_status(message)

    def check_repeats(self) -> None:
        self.repeat_var.set("Checking the APE Parts List for repeats\u2026")
        self.app.set_status("Checking the APE Parts List for repeats\u2026")
        self.app.run_async(self.controller.lookup_existing, self._after_repeats)

    def _after_repeats(self, summary, error) -> None:
        if error is not None:
            self.repeat_var.set(f"Repeat check failed: {error}")
            self.app.set_status("Repeat check failed", error=True)
            return
        exact = list((summary or {}).get("exact") or [])
        total = len(self.controller.parts())
        names = []
        for key in exact:
            part = self.controller.part(key)
            if part is not None:
                names.append(self.controller.part_title(part))
        if exact:
            self.repeat_var.set(
                f"{len(exact)} of {total} CPR parts already have a Parts List entry "
                f"(repeat): {', '.join(names)}; others need in-house testing."
            )
        else:
            self.repeat_var.set(
                f"0 of {total} CPR parts already have a Parts List entry; "
                "all need in-house testing."
            )
        self.refresh()
        self.app.update_nav()
        self.app.set_status(f"{len(exact)} repeat part(s) found")

    # -- state ------------------------------------------------------------
    def _gate_state(self) -> dict:
        if self.app.mode == "testing":
            return self.controller.testing_gate_state()
        return self.controller.gate_state()

    def refresh(self) -> None:
        controller = self.controller
        folder = controller.project_folder
        self.folder_var.set(str(folder) if folder else "(none)")
        state = self._gate_state()
        self._set_source(self.cpr_var, self.cpr_badge, state.get("cpr"))
        self._set_source(self.so_var, self.so_badge, state.get("so"))
        if state.get("run_at"):
            self.run_var.set(
                f"Check run {state['run_at']} by {state.get('tool') or '?'} "
                f"({state.get('run_by') or 'unknown'})"
            )
        else:
            self.run_var.set(
                "No SO/CPR check on record for this project. "
                "Select the current CPR and SO, then run the check."
            )
        self.confirm_button.configure(
            state="normal" if state.get("can_confirm") and not state.get("confirmed") else "disabled"
        )
        self.run_button.configure(
            state="normal" if controller.can_run_check() and not self.app.busy else "disabled"
        )
        if self.repeat_button is not None:
            self.repeat_button.configure(
                state="normal" if controller.parts() and not self.app.busy else "disabled"
            )
        pending = []
        if controller.pending_cpr is not None:
            pending.append(f"CPR {controller.pending_cpr.name}")
        if controller.pending_so is not None:
            pending.append(f"SO {controller.pending_so.name}")
        self.pending_var.set("Selected: " + ", ".join(pending) if pending else "")
        self.tree.delete(*self.tree.get_children())
        for row in controller.check_rows():
            self.tree.insert(
                "",
                "end",
                values=(
                    row["status"],
                    row["type"],
                    row["cpr_item"],
                    _fmt(row["cpr_qty"]),
                    row["so_item"],
                    _fmt(row["so_qty"]),
                    row["note"],
                ),
            )
        self.notes_var.set("\n".join(controller.check_notes()))

    @staticmethod
    def _set_source(var: tk.StringVar, badge: tk.Label, entry: dict | None) -> None:
        if not entry:
            var.set("not recorded")
            badge.configure(text="", bg=badge.winfo_toplevel().cget("background"))
            return
        var.set(f"{entry.get('name') or '(unnamed)'}  \u2014  {entry.get('original_path')}")
        fg, bg = STATUS_COLORS.get(entry.get("status", ""), ("#333333", "#eeeeee"))
        badge.configure(text=entry.get("status", ""), fg=fg, bg=bg)

    def on_enter(self) -> None:
        self.refresh()

    def can_advance(self) -> tuple[bool, str]:
        if self.app.mode == "testing":
            if self.controller.can_leave_testing_gate():
                return True, ""
            return False, "Confirm the current sales order before continuing"
        if self.controller.can_leave_gate():
            return True, ""
        return False, "Confirm the current CPR and SO, or run the check, before continuing"


class PartsStep(StepFrame):
    """Step 2: pick the custom parts to enter."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        top = ttk.Frame(self)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        top.columnconfigure(0, weight=1)
        ttk.Label(
            top,
            text="Select the custom parts to enter into the parts list.",
        ).grid(row=0, column=0, sticky="w")
        ttk.Button(
            top, text="Completeness check\u2026", command=self.app.open_completeness
        ).grid(row=0, column=1, sticky="e", padx=(0, 6))
        ttk.Button(top, text="Skip", command=self.skip).grid(row=0, column=2, sticky="e")

        self.tree = ttk.Treeview(
            self, columns=PART_COLUMNS, show="headings", selectmode="browse"
        )
        for column in PART_COLUMNS:
            self.tree.heading(column, text=PART_HEADINGS[column])
            self.tree.column(column, width=PART_WIDTHS[column], anchor="w")
        self.tree.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.tag_configure("stale", foreground="#999999")
        self.tree.tag_configure("submitted", foreground="#1a5d1a")
        self.tree.tag_configure("existing", foreground="#1f4e9c")
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<Double-1>", self._on_double)
        self._qty_open = False
        self._notified: tuple[str, ...] | None = None
        self.warn_var = tk.StringVar(value="")
        tk.Label(
            self,
            textvariable=self.warn_var,
            fg="#8a4b00",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0))

    # -- actions ----------------------------------------------------------
    def _on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell":
            return None
        column = self.tree.identify_column(event.x)
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        if column == "#1":
            self.toggle(iid)
            return "break"
        if column == "#10":
            self._edit_add_qty(iid)
            return "break"
        return None

    def _on_double(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        column = self.tree.identify_column(event.x)
        part = self.controller.part(iid)
        if part is None:
            return None
        if column == "#10":
            self._edit_add_qty(iid)
            return "break"
        if column == "#9":
            url = (part.get("existing") or {}).get("view_url")
            if url:
                webbrowser.open(url)
                return "break"
            return None
        if part.get("status") != "submitted":
            return None
        url = (part.get("sharepoint") or {}).get("view_url")
        if url:
            webbrowser.open(url)
        return "break"

    def _edit_add_qty(self, part_key: str) -> None:
        part = self.controller.part(part_key)
        if part is None or not part.get("existing") or self._qty_open:
            return
        self._qty_open = True
        try:
            value = simpledialog.askinteger(
                "Add quantity",
                f"Quantity to add for {self.controller.part_title(part)}:",
                parent=self.app.root,
                minvalue=1,
                initialvalue=int(part.get("add_qty") or 1),
            )
        finally:
            self._qty_open = False
        if value is None:
            return
        try:
            self.controller.set_add_qty(part_key, value)
        except ValueError as ex:
            self.app.set_status(str(ex), error=True)
            return
        self._update_row(part_key)
        self.app.set_status(f"Will add {value} to the existing quantity")

    def toggle(self, part_key: str) -> None:
        part = self.controller.part(part_key)
        if part is None:
            return
        status = part.get("status")
        if status == "stale":
            self.app.set_status("This part is no longer in the CPR", error=True)
            return
        if status == "submitted":
            self.app.set_status("This part is already in SharePoint", error=True)
            return
        if status == "updated":
            self.app.set_status("This part's quantity has already been increased", error=True)
            return
        selected = set(self.controller.selected)
        if part_key in selected:
            selected.discard(part_key)
        else:
            selected.add(part_key)
        self.controller.set_selected(selected)
        self._update_row(part_key)
        self.app.update_nav()

    def skip(self) -> None:
        part_key = self.tree.focus()
        if not part_key:
            self.app.set_status("Highlight a part to skip", error=True)
            return
        self.controller.skip(part_key)
        self.refresh()
        self.app.update_nav()
        self.app.set_status("Part skipped")

    # -- state ------------------------------------------------------------
    def _update_row(self, part_key: str) -> None:
        part = self.controller.part(part_key)
        if part is None or not self.tree.exists(part_key):
            return
        values = list(self.tree.item(part_key, "values"))
        values[0] = CHECKED if part_key in self.controller.selected else UNCHECKED
        values[9] = _fmt(part.get("add_qty")) if part.get("existing") else ""
        self.tree.item(part_key, values=values)

    def refresh(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for part in self.controller.parts():
            key = part.get("part_key", "")
            origin = part.get("origin") or {}
            cpr = origin.get("cpr") or {}
            status = str(part.get("status") or "")
            existing = part.get("existing") or {}
            tags = [status] if status in ("stale", "submitted") else []
            if existing:
                tags.append("existing")
            links = "View/Edit" if status == "submitted" else ""
            flags = [flag for flag in part.get("flags") or []]
            if "changed_after_submission" in flags:
                links = "View/Edit (changed)"
            if existing:
                in_sharepoint = f"ID {existing.get('item_id')} (View)"
            elif part.get("possible_matches"):
                in_sharepoint = "possible"
            else:
                in_sharepoint = ""
            self.tree.insert(
                "",
                "end",
                iid=key,
                values=(
                    CHECKED if key in self.controller.selected else UNCHECKED,
                    cpr.get("part_name", ""),
                    cpr.get("sk_pn", ""),
                    cpr.get("sharepoint_id", ""),
                    _fmt(cpr.get("quantity")),
                    origin.get("check_status", ""),
                    "existing" if existing and status != "updated" else status,
                    links,
                    in_sharepoint,
                    _fmt(part.get("add_qty")) if existing else "",
                ),
                tags=tuple(tags),
            )
        self.warn_var.set("\n".join(self._warnings()))

    def _warnings(self) -> list[str]:
        lines: list[str] = []
        possible = []
        for part in self.controller.parts():
            for match in part.get("possible_matches") or []:
                possible.append(
                    f"{self.controller.part_title(part)} \u2192 "
                    f"{match.get('part_number')} (ID {match.get('item_id')})"
                )
        if possible:
            lines.append("Possible matches (not treated as existing): " + "; ".join(possible))
        unmatched = self.controller.unmatched_titles()
        if unmatched:
            lines.append("Field map titles with no matching column: " + ", ".join(unmatched))
        return lines

    def on_enter(self) -> None:
        self.refresh()
        self.app.set_status("Looking for existing parts in the APE Parts List\u2026")
        self.app.run_async(self.controller.lookup_existing, self._after_lookup)

    def _after_lookup(self, summary, error) -> None:
        if error is not None:
            self.app.set_status(f"Existing part lookup failed: {error}", error=True)
            return
        self.refresh()
        self.app.update_nav()
        exact = list((summary or {}).get("exact") or [])
        possible = list((summary or {}).get("possible") or [])
        self.app.set_status(
            f"{len(exact)} existing part(s), {len(possible)} possible match(es)"
        )
        if not exact:
            return
        signature = tuple(sorted(exact))
        if signature == self._notified:
            return
        self._notified = signature
        messagebox.showinfo(APP_TITLE, self._existing_message(exact), parent=self.app.root)

    def _existing_message(self, keys) -> str:
        entries = []
        for key in keys:
            part = self.controller.part(key)
            if part is None:
                continue
            existing = part.get("existing") or {}
            entries.append(
                f"{self.controller.part_title(part)} (ID {existing.get('item_id')})"
            )
        return (
            "These parts are already in the APE Parts List and will only have their "
            "quantity increased and Release Status set to Repeat Custom: "
            + ", ".join(entries)
        )

    def can_advance(self) -> tuple[bool, str]:
        if self.controller.selected:
            return True, ""
        return False, "Select at least one part"


class PartSelector(ttk.Frame):
    """Shared 'Part i of n' selector used by the details and files steps."""

    def __init__(self, parent, app: "WizardApp", on_change):
        super().__init__(parent)
        self.app = app
        self.controller = app.controller
        self.on_change = on_change
        self.part_keys: list[str] = []
        self.current: str | None = None
        ttk.Button(self, text="\u25c0 Prev part", command=lambda: self.step(-1)).pack(side="left")
        self.var = tk.StringVar(value="")
        self.combo = ttk.Combobox(self, textvariable=self.var, state="readonly", width=46)
        self.combo.pack(side="left", padx=8)
        self.combo.bind("<<ComboboxSelected>>", self._on_combo)
        ttk.Button(self, text="Next part \u25b6", command=lambda: self.step(1)).pack(side="left")
        self.count_var = tk.StringVar(value="")
        ttk.Label(self, textvariable=self.count_var).pack(side="left", padx=8)

    def load(self) -> None:
        self.part_keys = [
            part.get("part_key", "") for part in self.controller.form_parts()
        ]
        self.combo.configure(values=[self._label(index) for index in range(len(self.part_keys))])
        index = 0
        if self.current in self.part_keys:
            index = self.part_keys.index(self.current)
        self.show(index)

    def _label(self, index: int) -> str:
        key = self.part_keys[index]
        part = self.controller.part(key)
        title = self.controller.part_title(part) if part else key
        return f"{index + 1}. {title}"

    def show(self, index: int) -> None:
        if not self.part_keys:
            self.current = None
            self.var.set("")
            self.count_var.set("No parts selected")
            self.on_change(None)
            return
        index = max(0, min(index, len(self.part_keys) - 1))
        self.current = self.part_keys[index]
        self.var.set(self._label(index))
        self.count_var.set(f"Part {index + 1} of {len(self.part_keys)}")
        self.on_change(self.current)

    def step(self, delta: int) -> None:
        if not self.part_keys:
            return
        index = self.part_keys.index(self.current) if self.current in self.part_keys else 0
        self.show(index + delta)

    def _on_combo(self, _event=None) -> None:
        self.show(self.combo.current())


class DetailsStep(StepFrame):
    """Step 3: the generated field form for one part at a time."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self.selector = PartSelector(self, self.app, self.show_part)
        self.selector.grid(row=0, column=0, sticky="ew")
        buttons = ttk.Frame(self)
        buttons.grid(row=0, column=1, sticky="e")
        ttk.Button(buttons, text="Reset to prefill", command=self.reset).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Clear all fields", command=self.clear).pack(side="left")
        self.error_var = tk.StringVar(value="")
        tk.Label(
            self,
            textvariable=self.error_var,
            fg="#b00020",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.empty_label = tk.Label(
            self,
            text="All selected parts already exist in SharePoint \u2014 nothing to fill in",
            fg="#1f4e9c",
            anchor="w",
            justify="left",
            wraplength=820,
        )
        self.empty_label.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.empty_label.grid_remove()

        container = ttk.Frame(self)
        container.grid(row=2, column=0, columnspan=2, sticky="nsew")
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)
        self.canvas = tk.Canvas(container, highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(container, orient="vertical", command=self.canvas.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=scroll.set)
        self.form = ttk.Frame(self.canvas, padding=(4, 4))
        self.form_id = self.canvas.create_window((0, 0), window=self.form, anchor="nw")
        self.form.bind(
            "<Configure>",
            lambda _event: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.bind(
            "<Configure>",
            lambda event: self.canvas.itemconfigure(self.form_id, width=event.width),
        )
        bind_mousewheel(self.canvas, self.form)
        bind_mousewheel(self.canvas, self.canvas)
        self.editors: dict[str, FieldEditor] = {}
        self._pending_after = None
        self._pending_change = None

    # -- actions ----------------------------------------------------------
    def _scroll_wheel(self, event) -> str:
        step = int(-event.delta / 120) or (-1 if event.delta > 0 else 1)
        self.canvas.yview_scroll(step, "units")
        return "break"

    def _queue_change(self, internal_name: str, value) -> None:
        if self._pending_after is not None:
            try:
                self.app.root.after_cancel(self._pending_after)
            except Exception:
                pass
        self._pending_change = (internal_name, value)
        self._pending_after = self.app.root.after(DEBOUNCE_MS, self._flush)

    def _flush(self) -> None:
        self._pending_after = None
        change = self._pending_change
        self._pending_change = None
        if change is None or self.selector.current is None:
            return
        internal_name, value = change
        self.controller.set_field(self.selector.current, internal_name, value)
        editor = self.editors.get(internal_name)
        if editor is not None:
            editor.set_prefilled(False)
        self.app.set_status("Saved")
        self.app.update_nav()

    def commit(self) -> None:
        if self._pending_after is not None:
            try:
                self.app.root.after_cancel(self._pending_after)
            except Exception:
                pass
            self._pending_after = None
        self._flush()

    def reset(self) -> None:
        if self.selector.current is None:
            return
        self.controller.reset_prefill(self.selector.current)
        self.show_part(self.selector.current)
        self.app.set_status("Fields reset to the prefill values")
        self.app.update_nav()

    def clear(self) -> None:
        if self.selector.current is None:
            return
        if not messagebox.askyesno(
            APP_TITLE,
            "Clear every field for this part?",
            parent=self.app.root,
        ):
            return
        self.controller.clear_fields(self.selector.current)
        self.show_part(self.selector.current)
        self.app.set_status("All fields cleared")
        self.app.update_nav()

    def _update_empty(self) -> None:
        if self.controller.form_parts():
            self.empty_label.grid_remove()
        else:
            self.empty_label.grid()

    def show_part(self, part_key: str | None) -> None:
        self._pending_after = None
        self._pending_change = None
        for child in self.form.winfo_children():
            child.destroy()
        self.editors = {}
        self._update_empty()
        if part_key is None:
            return
        part = self.controller.part(part_key)
        if part is None:
            return
        self.form.columnconfigure(1, weight=1)
        for row, field in enumerate(self.controller.fields):
            entry = (part.get("fields") or {}).get(field.internal_name) or {}
            label = ttk.Label(
                self.form,
                text=field.title + (" *" if field.required else ""),
            )
            label.grid(row=row * 2, column=0, sticky="nw", padx=(4, 8), pady=(6, 0))
            editor = FieldEditor(
                self.form,
                field,
                entry.get("value", ""),
                on_change=self._queue_change,
                options=(
                    self.controller.choice_options(field)
                    if (field.type or "").strip() in ("Choice", "MultiChoice")
                    else None
                ),
                on_wheel=self._scroll_wheel,
            )
            editor.container.grid(row=row * 2, column=1, sticky="ew", padx=(0, 8), pady=(6, 0))
            editor.set_prefilled(entry.get("source") not in (None, "", "user"))
            if field.description:
                Tooltip(label, field.description)
                Tooltip(editor.widget, field.description)
            hint = hint_text(field)
            source = entry.get("source")
            if source == "suggested":
                hint = "suggested \u2014 please verify" + (f" \u2014 {hint}" if hint else "")
            elif source and source != "user":
                label = "project note" if source == "note" else source
                hint = f"from {label}" + (f" \u2014 {hint}" if hint else "")
            if hint:
                tk.Label(self.form, text=hint, fg="#777777", anchor="w").grid(
                    row=row * 2 + 1, column=1, sticky="w", padx=(0, 8)
                )
            self.editors[field.internal_name] = editor

    # -- state ------------------------------------------------------------
    def on_enter(self) -> None:
        for part in self.controller.form_parts():
            self.controller.prefill(part)
        self.selector.load()
        self._update_empty()

    def can_advance(self) -> tuple[bool, str]:
        problems = []
        for part in self.controller.form_parts():
            errors = self.controller.validate_part(part)
            if errors:
                problems.append(
                    f"{self.controller.part_title(part)}: " + "; ".join(errors)
                )
        self.error_var.set("\n".join(problems))
        if problems:
            return False, "Fix the validation errors before continuing"
        return True, ""


class FilesStep(StepFrame):
    """Step 4: upload files to a SharePoint folder and link them into the URL fields."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        folder_box = ttk.LabelFrame(self, text="SharePoint folder", padding=8)
        folder_box.grid(row=0, column=0, columnspan=2, sticky="ew")
        folder_box.columnconfigure(0, weight=1)
        self.folder_var = tk.StringVar(value=self.controller.sharepoint_folder())
        ttk.Entry(folder_box, textvariable=self.folder_var).grid(
            row=0, column=0, sticky="ew"
        )
        folder_buttons = ttk.Frame(folder_box)
        folder_buttons.grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Button(folder_buttons, text="Apply", command=self.apply_folder).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(folder_buttons, text="Browse\u2026", command=self.browse).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(folder_buttons, text="Create folder", command=self.create_folder).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(folder_buttons, text="New subfolder\u2026", command=self.new_subfolder).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(folder_buttons, text="Open in browser", command=self.open_folder).pack(
            side="left"
        )
        self.folder_status = tk.StringVar(value="")
        tk.Label(
            folder_box,
            textvariable=self.folder_status,
            fg="#8a4b00",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=2, column=0, sticky="ew", pady=(6, 0))

        self.selector = PartSelector(self, self.app, self.show_part)
        self.selector.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))

        self.tree = ttk.Treeview(self, columns=FILE_COLUMNS, show="headings", selectmode="browse")
        for column in FILE_COLUMNS:
            self.tree.heading(column, text=FILE_HEADINGS[column])
            self.tree.column(column, width=FILE_WIDTHS[column], anchor="w")
        self.tree.grid(row=2, column=0, sticky="nsew", pady=(6, 0))
        scroll = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        scroll.grid(row=2, column=1, sticky="ns", pady=(6, 0))
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.tag_configure("unassigned", foreground="#b00020")
        self.tree.bind("<Button-1>", self._on_click)

        buttons = ttk.Frame(self)
        buttons.grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))
        ttk.Button(buttons, text="Add files\u2026", command=self.add_files).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Add link\u2026", command=self.add_link).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Remove", command=self.remove).pack(side="left", padx=(0, 12))
        self.overwrite_var = tk.BooleanVar(value=bool(self.controller.overwrite_files))
        ttk.Checkbutton(
            buttons,
            text="Overwrite existing files",
            variable=self.overwrite_var,
            command=self._toggle_overwrite,
        ).pack(side="left")

        self.empty_label = tk.Label(
            self,
            text="All selected parts already exist in SharePoint \u2014 nothing to fill in",
            fg="#1f4e9c",
            anchor="w",
            justify="left",
            wraplength=820,
        )
        self.empty_label.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.empty_label.grid_remove()

        self.dnd_hint = tk.Label(
            self, text="Drag files here from File Explorer", fg="#555555", anchor="w"
        )
        self.dnd_hint.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self.dnd_hint.grid_remove()
        self._enable_dnd()

    # -- actions ----------------------------------------------------------
    def _on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell":
            return None
        iid = self.tree.identify_row(event.y)
        if not iid or self.selector.current is None:
            return None
        column = self.tree.identify_column(event.x)
        if column == "#1":
            self.toggle(iid)
            return "break"
        if column == "#3":
            self._folder_menu(event, iid)
            return "break"
        if column == "#4":
            self._field_menu(event, iid)
            return "break"
        return None

    def toggle(self, iid) -> None:
        part = self.controller.part(self.selector.current)
        if part is None:
            return
        files = self.controller.part_files(part)
        index = int(iid)
        if not 0 <= index < len(files):
            return
        self.controller.set_file_selected(
            self.selector.current, index, not files[index].get("selected")
        )
        self.refresh()
        self.app.update_nav()

    def _folder_menu(self, event, iid) -> None:
        choices = self.controller.folder_choices()
        menu = tk.Menu(self, tearoff=0)
        for choice in choices:
            menu.add_command(
                label=choice,
                command=lambda value=choice: self._set_folder(iid, value),
            )
        if choices:
            menu.add_separator()
        menu.add_command(label="New subfolder\u2026", command=self.new_subfolder)
        menu.tk_popup(event.x_root, event.y_root)

    def _set_folder(self, iid, folder) -> None:
        self.controller.set_file_folder(self.selector.current, int(iid), folder)
        self.refresh()

    def _field_menu(self, event, iid) -> None:
        menu = tk.Menu(self, tearoff=0)
        for name, title in self.controller.file_field_titles():
            menu.add_command(
                label=title,
                command=lambda value=name: self._set_field(iid, value),
            )
        menu.add_separator()
        menu.add_command(label="(none)", command=lambda: self._set_field(iid, ""))
        menu.tk_popup(event.x_root, event.y_root)

    def _set_field(self, iid, field) -> None:
        try:
            self.controller.set_file_field(self.selector.current, int(iid), field)
        except ValueError as ex:
            self.app.set_status(str(ex), error=True)
            return
        self.refresh()
        self.app.update_nav()

    def _toggle_overwrite(self) -> None:
        self.controller.overwrite_files = bool(self.overwrite_var.get())

    def apply_folder(self) -> None:
        try:
            path = self.controller.set_sharepoint_folder(self.folder_var.get())
        except ValueError as ex:
            self.folder_status.set(str(ex))
            return
        self.folder_var.set(path)
        self.folder_status.set("")
        self.refresh()
        self.app.set_status(f"SharePoint folder: {path}")

    def browse(self) -> None:
        start = self.controller.sharepoint_folder()
        if not start:
            self.folder_status.set("Set a SharePoint folder first")
            return
        dialog = tk.Toplevel(self.app.root)
        dialog.title("Browse SharePoint folders")
        dialog.geometry("640x420")
        dialog.transient(self.app.root)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)
        path_var = tk.StringVar(value=start)
        ttk.Label(dialog, textvariable=path_var, padding=8).grid(
            row=0, column=0, sticky="ew"
        )
        listing = tk.Listbox(dialog)
        listing.grid(row=1, column=0, sticky="nsew", padx=8)
        status_var = tk.StringVar(value="")
        tk.Label(
            dialog, textvariable=status_var, fg="#8a4b00", anchor="w"
        ).grid(row=2, column=0, sticky="ew", padx=8)
        state = {"path": start}

        def after(names, error) -> None:
            if error is not None:
                status_var.set(str(error))
                return
            status_var.set("")
            listing.delete(0, "end")
            for name in names or []:
                listing.insert("end", name)

        def load(path) -> None:
            state["path"] = path
            path_var.set(path)
            status_var.set("Loading\u2026")
            self.app.run_async(lambda: self.controller.browse_folders(path), after)

        def descend(_event=None) -> None:
            selection = listing.curselection()
            if not selection:
                return
            load(f"{state['path'].rstrip('/')}/{listing.get(selection[0])}")

        def up() -> None:
            parent = state["path"].rstrip("/").rsplit("/", 1)[0]
            root = urlparse(self.controller.settings.site_url).path.rstrip("/")
            if not parent or len(parent) <= len(root):
                status_var.set("Already at the site root")
                return
            load(parent)

        def choose() -> None:
            self.folder_var.set(state["path"])
            self.apply_folder()
            dialog.destroy()

        listing.bind("<Double-1>", descend)
        row = ttk.Frame(dialog)
        row.grid(row=3, column=0, sticky="ew", padx=8, pady=8)
        ttk.Button(row, text="Up", command=up).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Select", command=choose).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Cancel", command=dialog.destroy).pack(side="left")
        load(start)

    def create_folder(self) -> None:
        path = self.controller.sharepoint_folder()
        if not path:
            self.folder_status.set("Set a SharePoint folder first")
            return
        existed = path in self.controller.created_folders()
        self.folder_status.set("Creating\u2026")
        self.app.run_async(
            lambda: self.controller.create_folder(path),
            lambda result, error: self._after_create(result, error, existed),
        )

    def _after_create(self, path, error, existed: bool = False) -> None:
        if error is not None:
            self.folder_status.set(str(error))
            self.app.set_status("Cannot create the folder", error=True)
            return
        message = f"Folder already exists: {path}" if existed else f"Folder created: {path}"
        self.folder_status.set(message)
        self.app.set_status(message)

    def new_subfolder(self) -> None:
        part = (
            self.controller.part(self.selector.current)
            if self.selector.current is not None
            else None
        )
        initial = ""
        if part is not None:
            initial = str(
                ((part.get("fields") or {}).get("Part_x0020_Number") or {}).get("value")
                or ((part.get("origin") or {}).get("cpr") or {}).get("sk_pn")
                or self.controller.part_title(part)
            )
        name = simpledialog.askstring(
            "New subfolder",
            "Subfolder name:",
            initialvalue=initial,
            parent=self.app.root,
        )
        if not name:
            return
        try:
            sub = self.controller.add_subfolder(name)
        except ValueError as ex:
            self.folder_status.set(str(ex))
            return
        path = f"{self.controller.sharepoint_folder().rstrip('/')}/{sub}"
        self.folder_status.set(f"Subfolder added: {path}")
        self.app.run_async(lambda: self.controller.create_folder(path), self._after_create)

    def open_folder(self) -> None:
        path = self.controller.sharepoint_folder()
        if not path:
            self.folder_status.set("Set a SharePoint folder first")
            return
        webbrowser.open(absolute_url(self.controller.settings.site_url, path))

    def add_files(self) -> None:
        if self.selector.current is None:
            return
        paths = filedialog.askopenfilenames(
            title="Add files",
            initialdir=str(self.controller.project_folder or Path.home()),
            parent=self.app.root,
        )
        if not paths:
            return
        self.controller.add_files(self.selector.current, paths)
        self.refresh()
        self.app.update_nav()
        self.app.set_status(f"Added {len(paths)} file(s)")

    def remove(self) -> None:
        if self.selector.current is None:
            return
        iid = self.tree.focus()
        if not iid:
            self.app.set_status("Highlight a file to remove", error=True)
            return
        self.controller.remove_files(self.selector.current, [int(iid)])
        self.refresh()
        self.app.update_nav()

    def add_link(self) -> None:
        if self.selector.current is None:
            return
        dialog = tk.Toplevel(self.app.root)
        dialog.title("Add link")
        dialog.transient(self.app.root)
        dialog.resizable(False, False)
        dialog.columnconfigure(1, weight=1)
        url_var = tk.StringVar(value="")
        titles = [title for _name, title in self.controller.file_field_titles()]
        field_var = tk.StringVar(value=titles[0] if titles else "")
        ttk.Label(dialog, text="URL").grid(row=0, column=0, sticky="w", padx=8, pady=(8, 4))
        ttk.Entry(dialog, textvariable=url_var, width=70).grid(
            row=0, column=1, sticky="ew", padx=8, pady=(8, 4)
        )
        ttk.Label(dialog, text="Field").grid(row=1, column=0, sticky="w", padx=8, pady=4)
        ttk.Combobox(
            dialog, textvariable=field_var, values=titles, state="readonly"
        ).grid(row=1, column=1, sticky="ew", padx=8, pady=4)
        error_var = tk.StringVar(value="")
        tk.Label(dialog, textvariable=error_var, fg="#b00020", anchor="w").grid(
            row=2, column=0, columnspan=2, sticky="ew", padx=8
        )

        def submit() -> None:
            by_title = {
                title: name for name, title in self.controller.file_field_titles()
            }
            error = self.controller.add_link(
                self.selector.current, url_var.get(), by_title.get(field_var.get(), "")
            )
            if error:
                error_var.set(error)
                return
            dialog.destroy()
            self.refresh()
            self.app.update_nav()
            self.app.set_status("Link added")

        row = ttk.Frame(dialog)
        row.grid(row=3, column=0, columnspan=2, sticky="e", padx=8, pady=8)
        ttk.Button(row, text="Add", command=submit).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Cancel", command=dialog.destroy).pack(side="left")

    # -- drag and drop ----------------------------------------------------
    def _enable_dnd(self) -> None:
        if DND_FILES is None:
            self.app.log.info("Install tkinterdnd2 to enable drag and drop")
            return
        registered = False
        for widget in (self.tree, self):
            if not hasattr(widget, "drop_target_register"):
                continue
            try:
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)
            except tk.TclError:
                return
            registered = True
        if registered:
            self.dnd_hint.grid()

    def _on_drop(self, event):
        if self.selector.current is None:
            self.app.set_status("Select a part before dropping files", error=True)
            return "break"
        paths: list[str] = []
        skipped = 0
        for item in self.tk.splitlist(event.data):
            path = Path(str(item))
            if path.is_dir():
                skipped += 1
                continue
            paths.append(str(path))
        if paths:
            self.controller.add_files(self.selector.current, paths)
            self.refresh()
            self.app.update_nav()
        message = f"Added {len(paths)} file(s)"
        if skipped:
            message += f"; {skipped} folder(s) skipped"
        self.app.set_status(message)
        return "break"

    # -- state ------------------------------------------------------------
    def show_part(self, part_key: str | None) -> None:
        self.refresh()

    def _update_empty(self) -> None:
        if self.controller.form_parts():
            self.empty_label.grid_remove()
        else:
            self.empty_label.grid()

    @staticmethod
    def _file_label(entry: dict) -> str:
        path = str(entry.get("path") or "")
        if path:
            return Path(path).name
        return str(entry.get("url") or "")

    @staticmethod
    def _folder_label(entry: dict, base: str) -> str:
        folder = str(entry.get("folder") or "")
        if not folder:
            return ""
        root = str(base or "").rstrip("/")
        if root and folder == root:
            return folder.rsplit("/", 1)[-1] + "/"
        if root and folder.startswith(root + "/"):
            return folder[len(root) + 1:] + "/"
        return folder

    @staticmethod
    def _note(entry: dict) -> str:
        pieces = []
        if entry.get("uploaded_url"):
            pieces.append("uploaded")
        if entry.get("suggested"):
            pieces.append("suggested")
        if entry.get("note"):
            pieces.append(str(entry["note"]))
        return " ".join(pieces)

    def refresh(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self._update_empty()
        self.folder_var.set(self.controller.sharepoint_folder())
        part = (
            self.controller.part(self.selector.current)
            if self.selector.current is not None
            else None
        )
        if part is None:
            return
        base = self.controller.sharepoint_folder()
        for index, entry in enumerate(self.controller.part_files(part)):
            self.tree.insert(
                "",
                "end",
                iid=str(index),
                values=(
                    CHECKED if entry.get("selected") else UNCHECKED,
                    self._file_label(entry),
                    self._folder_label(entry, base),
                    self.controller.file_field_title(entry.get("field") or ""),
                    self._note(entry),
                ),
                tags=() if entry.get("field") else ("unassigned",),
            )

    def on_enter(self) -> None:
        for part in self.controller.form_parts():
            try:
                self.controller.suggest_files(part)
            except OSError as ex:
                self.app.set_status(f"Cannot scan for files: {ex}", error=True)
        self.selector.load()
        self._update_empty()

    def can_advance(self) -> tuple[bool, str]:
        problems = []
        for part in self.controller.form_parts():
            for error in self.controller.validate_part(part):
                if error.startswith("File "):
                    problems.append(f"{self.controller.part_title(part)}: {error}")
        if problems:
            return False, "Fix the file assignments before continuing"
        return True, ""


class ReviewStep(StepFrame):
    """Step 5: review, duplicates and the dry-run switch."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self.tree = ttk.Treeview(self, columns=REVIEW_COLUMNS, show="headings")
        for column in REVIEW_COLUMNS:
            self.tree.heading(column, text=REVIEW_HEADINGS.get(column, column))
            self.tree.column(column, width=REVIEW_WIDTHS[column], anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind("<Double-1>", self._on_double)

        bottom = ttk.Frame(self)
        bottom.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self.dry_run_var = tk.BooleanVar(value=self.controller.dry_run)
        ttk.Checkbutton(
            bottom,
            text="Dry run (don't send to SharePoint)",
            variable=self.dry_run_var,
            command=self._toggle_dry_run,
        ).pack(side="left")
        self.note_var = tk.StringVar(value="")
        tk.Label(
            bottom,
            textvariable=self.note_var,
            fg="#8a4b00",
            anchor="w",
            justify="left",
            wraplength=820,
        ).pack(side="left", padx=12)

    def _toggle_dry_run(self) -> None:
        self.controller.dry_run = bool(self.dry_run_var.get())
        self.app.set_status(
            "Dry run: nothing will be sent to SharePoint"
            if self.controller.dry_run
            else "Live run: parts will be created in SharePoint"
        )

    def _on_double(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        values = self.tree.item(iid, "values")
        if len(values) >= len(REVIEW_COLUMNS) and values[-1]:
            url = self._duplicate_urls.get(iid)
            if url:
                webbrowser.open(url)
        return "break"

    def _required_titles(self) -> list[str]:
        return [field.title for field in self.controller.fields if field.required][:4]

    def refresh(self) -> None:
        titles = self._required_titles()
        for index, title in enumerate(titles, 1):
            self.tree.heading(f"f{index}", text=title)
        for index in range(len(titles) + 1, 5):
            self.tree.heading(f"f{index}", text="")
        self.tree.delete(*self.tree.get_children())
        self._duplicate_urls = {}
        required = [field for field in self.controller.fields if field.required][:4]
        for number, part in enumerate(self.controller.selected_parts(), 1):
            key = part.get("part_key", "")
            values = [self.controller.part_title(part)]
            for field in required:
                entry = (part.get("fields") or {}).get(field.internal_name) or {}
                values.append(_fmt(entry.get("value")))
            values.extend([""] * (4 - len(required)))
            files = [
                entry
                for entry in self.controller.part_files(part)
                if entry.get("selected")
            ]
            if part.get("existing"):
                validation = self._update_text(part)
            else:
                errors = self.controller.validate_part(part)
                validation = "OK" if not errors else "; ".join(errors)
            missing = self.controller.missing_closeout_fields(part)
            self.tree.insert(
                "",
                "end",
                iid=key,
                values=(
                    number,
                    values[0],
                    values[1],
                    values[2],
                    values[3],
                    values[4],
                    self._files_text(files),
                    validation,
                    ", ".join(missing),
                    "",
                ),
            )

    def _files_text(self, files) -> str:
        if not files:
            return "0"
        counts = Counter(str(entry.get("field") or "") for entry in files)
        pieces = []
        for name, label in (
            ("Package_x0020_File", "Test pkg"),
            ("Labware_x0020_Definition", "Labware"),
        ):
            if counts.get(name):
                pieces.append(f"{counts[name]} {label}")
        if counts.get(""):
            pieces.append(f"{counts['']} unassigned")
        if not pieces:
            return str(len(files))
        return f"{len(files)} ({', '.join(pieces)})"

    def _update_text(self, part: dict) -> str:
        existing = part.get("existing") or {}
        add_qty = int(part.get("add_qty") or 1)
        before = existing.get("quantity")
        try:
            after = float(before or 0) + add_qty
        except (TypeError, ValueError):
            after = float(add_qty)
        after = int(after) if float(after).is_integer() else after
        return (
            f"Update: Qty {_fmt(before)} \u2192 {_fmt(after)}, "
            f"Release Status {existing.get('release_status') or '(blank)'} \u2192 Repeat Custom"
        )

    def on_enter(self) -> None:
        self.dry_run_var.set(self.controller.dry_run)
        self.refresh()
        self.note_var.set("Checking for possible duplicates\u2026")
        self.app.run_async(self._collect_duplicates, self._after_duplicates)

    def _collect_duplicates(self) -> dict:
        found = {}
        for part in self.controller.selected_parts():
            if part.get("existing"):
                continue
            found[part.get("part_key", "")] = self.controller.duplicates(part)
        return found

    def _after_duplicates(self, found, error) -> None:
        if error is not None:
            self.note_var.set(f"Duplicate check failed: {error}")
            return
        self.note_var.set("")
        for key, matches in (found or {}).items():
            if not self.tree.exists(key):
                continue
            values = list(self.tree.item(key, "values"))
            if matches:
                first = matches[0]
                values[-1] = f"Possible duplicate: {first.get('title') or first.get('id')} (View)"
                self._duplicate_urls[key] = first.get("view_url")
            else:
                values[-1] = ""
            self.tree.item(key, values=values)

    def can_advance(self) -> tuple[bool, str]:
        return True, ""


class SubmitStep(StepFrame):
    """Step 6: submit and show the results."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=1)
        top = ttk.Frame(self)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(0, weight=1)
        self.progress_var = tk.StringVar(value="")
        ttk.Label(top, textvariable=self.progress_var).grid(row=0, column=0, sticky="w")
        self.bar = ttk.Progressbar(top, mode="determinate", length=220)
        self.bar.grid(row=0, column=1, sticky="e")

        buttons = ttk.Frame(self)
        buttons.grid(row=1, column=0, sticky="w", pady=(6, 6))
        ttk.Button(buttons, text="Open all", command=self.open_all).pack(
            side="left", padx=(0, 6)
        )
        self.retry_button = ttk.Button(
            buttons, text="Retry failed", command=self.retry_failed, state="disabled"
        )
        self.retry_button.pack(side="left", padx=(0, 6))
        ttk.Button(
            buttons, text="Completeness check\u2026", command=self.app.open_completeness
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            buttons, text="Open closeout e-mail in Outlook", command=self.open_closeout_email
        ).pack(side="left", padx=(0, 6))
        ttk.Button(buttons, text="Close", command=self.app.close).pack(side="left")

        tk.Label(
            self,
            text=(
                "Opens a pre-filled message. Review it and click Send in Outlook \u2014 "
                "nothing is sent automatically."
            ),
            fg="#555555",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=2, column=0, sticky="ew", pady=(0, 6))

        container = ttk.Frame(self)
        container.grid(row=3, column=0, sticky="nsew")
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)
        self.canvas = tk.Canvas(container, highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(container, orient="vertical", command=self.canvas.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=scroll.set)
        self.results = ttk.Frame(self.canvas, padding=(4, 4))
        self.results_id = self.canvas.create_window((0, 0), window=self.results, anchor="nw")
        self.results.bind(
            "<Configure>",
            lambda _event: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.bind(
            "<Configure>",
            lambda event: self.canvas.itemconfigure(self.results_id, width=event.width),
        )
        bind_mousewheel(self.canvas, self.results)
        bind_mousewheel(self.canvas, self.canvas)
        self.results.columnconfigure(0, weight=1)

        self.payload = tk.Text(self, height=10, wrap="none", state="disabled")
        self.payload.grid(row=4, column=0, sticky="ew", pady=(6, 0))
        self.payload.grid_remove()
        ttk.Label(
            self,
            text="Links are saved in the project's .projectdata and appear in Project Hub.",
            foreground="#555555",
        ).grid(row=5, column=0, sticky="w", pady=(6, 0))
        self.results_data: list[dict] = []

    # -- actions ----------------------------------------------------------
    def submit(self) -> None:
        keys = [part.get("part_key") for part in self.controller.selected_parts()]
        if not keys:
            self.app.set_status("No parts selected", error=True)
            return
        self._run(keys)

    def _run(self, keys) -> None:
        self.results_data = []
        for child in self.results.winfo_children():
            child.destroy()
        self.bar.configure(maximum=max(len(keys), 1), value=0)
        self.progress_var.set("Submitting\u2026")
        self.retry_button.configure(state="disabled")
        self.app.set_status("Submitting to SharePoint\u2026")
        self.app.run_async(
            lambda: self.controller.submit(keys, self._progress),
            self._after_submit,
        )

    def _progress(self, index: int, total: int, part_key: str) -> None:
        self.app.progress_queue.put((index, total, part_key))

    def show_progress(self, index: int, total: int, part_key: str) -> None:
        self.bar.configure(maximum=max(total, 1), value=index)
        part = self.controller.part(part_key)
        title = self.controller.part_title(part) if part else part_key
        self.progress_var.set(f"Submitting {index} of {total}: {title}")

    def _after_submit(self, results, error) -> None:
        if error is not None:
            self.progress_var.set("Submit failed")
            self.app.set_status(str(error), error=True)
            messagebox.showerror(APP_TITLE, str(error), parent=self.app.root)
            return
        self.results_data = list(results or [])
        self.progress_var.set(
            f"Submitted {sum(1 for item in self.results_data if item.get('ok'))} of "
            f"{len(self.results_data)} part(s)"
        )
        self._render()
        failed = [item for item in self.results_data if not item.get("ok")]
        self.retry_button.configure(state="normal" if failed else "disabled")
        self.app.set_status("Submit finished")

    def _render(self) -> None:
        for child in self.results.winfo_children():
            child.destroy()
        payloads = []
        for row, result in enumerate(self.results_data):
            frame = ttk.Frame(self.results)
            frame.grid(row=row, column=0, sticky="ew", pady=2)
            frame.columnconfigure(1, weight=1)
            mark = OK_MARK if result.get("ok") else FAIL_MARK
            color = "#1a5d1a" if result.get("ok") else "#b00020"
            tk.Label(frame, text=mark, fg=color, width=2).grid(row=0, column=0, sticky="w")
            ttk.Label(frame, text=result.get("title") or result.get("part_key")).grid(
                row=0, column=1, sticky="w"
            )
            links = ttk.Frame(frame)
            links.grid(row=0, column=2, sticky="e")
            view_url = result.get("view_url")
            edit_url = result.get("edit_url")
            if view_url:
                ttk.Button(
                    links, text="View in SharePoint", command=lambda url=view_url: webbrowser.open(url)
                ).pack(side="left", padx=2)
            if edit_url:
                ttk.Button(
                    links, text="Edit in SharePoint", command=lambda url=edit_url: webbrowser.open(url)
                ).pack(side="left", padx=2)
            if view_url or edit_url:
                ttk.Button(
                    links,
                    text="Copy link",
                    command=lambda v=view_url, e=edit_url: self._copy_links(v, e),
                ).pack(side="left", padx=2)
            detail_row = 1
            if result.get("summary"):
                tk.Label(
                    frame,
                    text=result["summary"],
                    fg="#1f4e9c",
                    anchor="w",
                    justify="left",
                    wraplength=760,
                ).grid(row=detail_row, column=1, columnspan=2, sticky="ew")
                detail_row += 1
            files = list(result.get("files") or [])
            if files:
                tk.Label(
                    frame,
                    text="Files: " + ", ".join(files),
                    fg="#555555",
                    anchor="w",
                    justify="left",
                    wraplength=760,
                ).grid(row=detail_row, column=1, columnspan=2, sticky="ew")
                detail_row += 1
            if result.get("error"):
                tk.Label(
                    frame,
                    text=result["error"],
                    fg="#b00020",
                    anchor="w",
                    justify="left",
                    wraplength=760,
                ).grid(row=detail_row, column=1, columnspan=2, sticky="ew")
            if result.get("payload") is not None:
                payloads.append(result)
        if payloads:
            self.payload.grid()
            self.payload.configure(state="normal")
            self.payload.delete("1.0", "end")
            self.payload.insert(
                "1.0",
                "\n\n".join(
                    json.dumps(item.get("payload"), indent=2, ensure_ascii=False, default=str)
                    for item in payloads
                ),
            )
            self.payload.configure(state="disabled")
        else:
            self.payload.grid_remove()

    def _copy_links(self, view_url, edit_url) -> None:
        text = "\n".join(url for url in (view_url, edit_url) if url)
        self.app.root.clipboard_clear()
        self.app.root.clipboard_append(text)
        self.app.set_status("Links copied to the clipboard")

    def open_all(self) -> None:
        opened = 0
        for result in self.results_data:
            url = result.get("view_url")
            if url:
                webbrowser.open(url)
                opened += 1
        self.app.set_status(f"Opened {opened} link(s)")

    def open_closeout_email(self) -> None:
        try:
            self.controller.open_closeout_email()
        except Exception as ex:
            self.app.set_status(f"Cannot open the closeout e-mail: {ex}", error=True)
            return
        self.app.set_status(
            "Closeout e-mail opened in Outlook; review it and click Send"
        )

    def retry_failed(self) -> None:
        keys = [item.get("part_key") for item in self.results_data if not item.get("ok")]
        keys = [key for key in keys if key]
        if not keys:
            return
        self._run(keys)

    def on_enter(self) -> None:
        if not self.results_data:
            self.progress_var.set(
                "Press Submit to send the selected parts to SharePoint."
            )

    def can_advance(self) -> tuple[bool, str]:
        return True, ""


class WizardApp:
    """Owns the window, the step frames and the background work queue."""

    def __init__(self, root: tk.Tk, args):
        self.root = root
        self.log = _setup_logging()
        self.mode = str(getattr(args, "mode", "parts-list") or "parts-list")
        self.step_titles = TESTING_STEP_TITLES if self.mode == "testing" else STEP_TITLES
        self.step_classes = _step_classes(self.mode)
        self.final_action = "Finish" if self.mode == "testing" else "Submit"
        self.base_title = TESTING_APP_TITLE if self.mode == "testing" else APP_TITLE
        self.controller = WizardController(
            project_folder=getattr(args, "project_folder", None),
            dry_run=bool(getattr(args, "dry_run", False)),
        )
        self.queue: queue.Queue = queue.Queue()
        self.progress_queue: queue.Queue = queue.Queue()
        self.busy = False
        self.step_index = 0
        self.frames: list[StepFrame] = []
        root.report_callback_exception = self._on_callback_error
        root.title(self._title())
        root.geometry(WINDOW_SIZE)
        root.protocol("WM_DELETE_WINDOW", self.close)
        configure_styles(root)
        self._build()
        self._update_summary()
        self._update_banner()
        self.show_step(0)
        self.root.after(POLL_MS, self._poll_queue)

    def _title(self) -> str:
        folder = self.controller.project_folder
        if folder is None:
            return self.base_title
        return f"{self.base_title} \u2014 {folder.name}"

    # -- layout -----------------------------------------------------------
    def _build(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        header = ttk.Frame(self.root, padding=(12, 8))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(0, weight=1)
        self.summary_var = tk.StringVar(value="")
        ttk.Label(
            header,
            textvariable=self.summary_var,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=0, column=0, sticky="w")
        self.banner_var = tk.StringVar(value="")
        self.banner_label = tk.Label(
            header,
            textvariable=self.banner_var,
            fg="#8a6d00",
            bg="#fff4c2",
            anchor="w",
            padx=6,
        )
        self.banner_label.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        self.banner_label.grid_remove()

        body = ttk.Frame(self.root)
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        sidebar = ttk.Frame(body, padding=(8, 8), width=200)
        sidebar.grid(row=0, column=0, sticky="ns")
        sidebar.grid_propagate(False)
        self.sidebar_labels = []
        for index, title in enumerate(self.step_titles):
            label = tk.Label(sidebar, text=f"{index + 1}. {title}", anchor="w", padx=8, pady=6)
            label.pack(fill="x", pady=1)
            label.configure(cursor="hand2")
            label.bind("<Button-1>", lambda _event, target=index: self.go_to(target))
            self.sidebar_labels.append(label)

        content = ttk.Frame(body, padding=(8, 8))
        content.grid(row=0, column=1, sticky="nsew")
        content.columnconfigure(0, weight=1)
        content.rowconfigure(0, weight=1)
        self.content = content

        footer = ttk.Frame(self.root, padding=(12, 8))
        footer.grid(row=2, column=0, sticky="ew")
        footer.columnconfigure(0, weight=1)
        self.status_var = tk.StringVar(value="")
        self.status_label = tk.Label(
            footer, textvariable=self.status_var, anchor="w", fg="#333333"
        )
        self.status_label.grid(row=0, column=0, sticky="ew")
        self.progress = ttk.Progressbar(footer, mode="indeterminate", length=140)
        self.progress.grid(row=0, column=1, padx=8)
        self.progress.grid_remove()
        self.ready_var = tk.StringVar(value="")
        self.ready_label = tk.Label(
            footer,
            textvariable=self.ready_var,
            anchor="w",
            justify="left",
            font=("Segoe UI", 10, "bold"),
            padx=8,
            pady=4,
            wraplength=900,
        )
        self.ready_label.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(6, 0))
        self.back_button = ttk.Button(footer, text="Back", command=self.back_step)
        self.back_button.grid(row=0, column=2, padx=4)
        self.next_button = tk.Button(
            footer,
            text="Next \u25b6",
            command=self.next_step,
            width=12,
            font=("Segoe UI", 10, "bold"),
            relief="raised",
            bd=1,
            cursor="hand2",
        )
        self.next_button.grid(row=0, column=3, padx=4)

        for cls in self.step_classes:
            frame = cls(content, self)
            frame.grid(row=0, column=0, sticky="nsew")
            frame.grid_remove()
            self.frames.append(frame)

    # -- navigation -------------------------------------------------------
    def show_step(self, index: int) -> None:
        index = max(0, min(index, len(self.frames) - 1))
        self.step_index = index
        for frame in self.frames:
            frame.grid_remove()
        frame = self.frames[index]
        frame.grid(row=0, column=0, sticky="nsew")
        frame.on_enter()
        self._update_sidebar()
        self.update_nav()

    def _update_sidebar(self, ready: bool | None = None) -> None:
        for index, label in enumerate(self.sidebar_labels):
            title = f"{index + 1}. {self.step_titles[index]}"
            if index == self.step_index:
                mark = "\u2714" if ready else "\u25b6"
                label.configure(
                    text=f"{mark} {title}",
                    bg="#d7f0d9" if ready else "#dbe9f7",
                    fg="#1b5e20" if ready else "#123a63",
                    font=("Segoe UI", 9, "bold"),
                )
            elif index < self.step_index:
                label.configure(
                    text=f"\u2714 {title}",
                    bg=self.root.cget("background"),
                    fg="#2e7d32",
                    font=("Segoe UI", 9),
                )
            else:
                label.configure(
                    text=f"   {title}",
                    bg=self.root.cget("background"),
                    fg="#555555",
                    font=("Segoe UI", 9),
                )

    def update_nav(self) -> None:
        frame = self.frames[self.step_index]
        self.back_button.configure(
            state="disabled" if self.step_index == 0 or self.busy else "normal"
        )
        ok, message = frame.can_advance()
        last = self.step_index == len(self.frames) - 1
        ready = ok and not self.busy
        action = self.final_action if last else "Next"
        self.next_button.configure(
            text=f"{action} \u25b6",
            state="normal" if ready else "disabled",
            bg="#2e7d32" if ready else "#d9d9d9",
            fg="white" if ready else "#7a7a7a",
            activebackground="#1b5e20",
            activeforeground="white",
            disabledforeground="#7a7a7a",
        )
        if self.busy:
            self.ready_var.set("\u23f3 Working\u2026 please wait")
            self.ready_label.configure(bg="#eeeeee", fg="#555555")
        elif ok:
            self.ready_var.set(f"\u2714 Ready \u2014 click {action} to continue")
            self.ready_label.configure(bg="#d7f0d9", fg="#1b5e20")
        else:
            reason = str(message or "Complete this step to continue")
            self.ready_var.set(f"\u2716 Not ready: {reason}")
            self.ready_label.configure(bg="#fde2e1", fg="#b00020")
        self._update_sidebar(ready)
        self.frames[0].run_button.configure(
            state="normal" if self.controller.can_run_check() and not self.busy else "disabled"
        )

    def next_step(self) -> None:
        frame = self.frames[self.step_index]
        frame.commit()
        ok, message = frame.can_advance()
        if not ok:
            self.set_status(message, error=True)
            return
        if self.step_index == len(self.frames) - 1:
            frame.submit()
            return
        if self.step_index == 0:
            if self.mode == "testing":
                self.show_step(1)
                return
            self._ensure_schema_then(1)
            return
        self.show_step(self.step_index + 1)

    def back_step(self) -> None:
        if self.step_index > 0:
            self.frames[self.step_index].commit()
            self.show_step(self.step_index - 1)

    def go_to(self, target: int) -> None:
        if self.busy or target == self.step_index:
            return
        if not 0 <= target < len(self.frames):
            return
        if target < self.step_index:
            self.frames[self.step_index].commit()
            self.show_step(target)
            return
        self._advance_to(target)

    def _advance_to(self, target: int) -> None:
        while self.step_index < target:
            frame = self.frames[self.step_index]
            frame.commit()
            ok, message = frame.can_advance()
            if not ok:
                self.set_status(f"{self.step_titles[self.step_index]}: {message}", error=True)
                return
            if (
                self.step_index == 0
                and not self.controller.fields
                and self.mode != "testing"
            ):
                self._ensure_schema_then(1, final=target)
                return
            self.show_step(self.step_index + 1)

    def _ensure_schema_then(self, target: int, final: int | None = None) -> None:
        if self.controller.fields:
            self.show_step(target)
            if final is not None and final > target:
                self._advance_to(final)
            return
        self.set_status("Signing in to SharePoint\u2026")
        self.run_async(
            self.controller.ensure_schema,
            lambda fields, error: self._after_schema(target, fields, error, final),
        )

    def _after_schema(self, target: int, fields, error, final: int | None = None) -> None:
        if error is not None:
            self.set_status(f"Cannot load the parts list schema: {error}", error=True)
            messagebox.showerror(
                APP_TITLE,
                f"Cannot load the parts list schema:\n{error}",
                parent=self.root,
            )
            return
        self._update_banner()
        self.show_step(target)
        if final is not None and final > target:
            self._advance_to(final)

    # -- background work --------------------------------------------------
    def run_async(self, fn, on_done) -> None:
        self.busy = True
        self.progress.grid()
        self.progress.start(12)
        self.update_nav()

        def worker() -> None:
            try:
                result = fn()
            except Exception as ex:  # noqa: BLE001 - surfaced to the UI
                self.queue.put((on_done, None, ex))
            else:
                self.queue.put((on_done, result, None))

        threading.Thread(target=worker, daemon=True).start()

    def _poll_queue(self) -> None:
        try:
            while True:
                callback, result, error = self.queue.get_nowait()
                self.busy = False
                self.progress.stop()
                self.progress.grid_remove()
                self.update_nav()
                try:
                    callback(result, error)
                except Exception:
                    self.log.exception("UI callback failed")
                    self._report(traceback.format_exc())
        except queue.Empty:
            pass
        try:
            while True:
                index, total, part_key = self.progress_queue.get_nowait()
                frame = self.frames[self.step_index]
                frame.show_progress(index, total, part_key)
        except queue.Empty:
            pass
        self.root.after(POLL_MS, self._poll_queue)

    # -- misc -------------------------------------------------------------
    def set_status(self, text: str, error: bool = False) -> None:
        self.status_var.set(text)
        self.status_label.configure(fg="#b00020" if error else "#333333")

    def _update_summary(self) -> None:
        project = self.controller.project or {}
        pieces = []
        if project.get("customer"):
            pieces.append(str(project["customer"]))
        if project.get("project_no"):
            pieces.append(f"Project {project['project_no']}")
        so = project.get("so")
        if isinstance(so, (list, tuple)):
            so = ", ".join(str(item) for item in so)
        if so:
            pieces.append(f"SO {so}")
        if project.get("project_name"):
            pieces.append(str(project["project_name"]))
        self.summary_var.set(" | ".join(pieces) or "No project folder selected")

    def _update_banner(self) -> None:
        if self.controller.schema_source == "sample":
            self.banner_var.set("Using sample schema (dry run)")
            self.banner_label.grid()
        else:
            self.banner_var.set("")
            self.banner_label.grid_remove()

    def open_completeness(self) -> None:
        rows = self.controller.completeness()
        dialog = tk.Toplevel(self.root)
        dialog.title("Completeness check")
        dialog.geometry("1000x420")
        dialog.transient(self.root)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)
        complete = sum(
            1
            for row in rows
            if not row["missing"] and row["has_package"] and row["has_labware"]
        )
        tk.Label(
            dialog,
            text=f"{complete} of {len(rows)} custom parts have a complete Parts List entry",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
            padx=8,
            pady=8,
        ).grid(row=0, column=0, sticky="ew")
        tree = ttk.Treeview(dialog, columns=COMPLETENESS_COLUMNS, show="headings")
        for column in COMPLETENESS_COLUMNS:
            tree.heading(column, text=COMPLETENESS_HEADINGS[column])
            tree.column(column, width=COMPLETENESS_WIDTHS[column], anchor="w")
        tree.grid(row=1, column=0, sticky="nsew", padx=8)
        scroll = ttk.Scrollbar(dialog, orient="vertical", command=tree.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        tree.configure(yscrollcommand=scroll.set)
        for name, (fg, bg) in STATUS_COLORS.items():
            tree.tag_configure(name, foreground=fg, background=bg)
        for row in rows:
            ok = not row["missing"] and row["has_package"] and row["has_labware"]
            tree.insert(
                "",
                "end",
                values=(
                    row["title"],
                    row["sk_pn"],
                    row["ape_id"],
                    row["status"],
                    "; ".join(row["missing"]),
                    "yes" if row["has_package"] else "no",
                    "yes" if row["has_labware"] else "no",
                    row["view_url"],
                ),
                tags=() if ok else ("missing",),
            )
        ttk.Button(dialog, text="Close", command=dialog.destroy).grid(
            row=2, column=0, columnspan=2, sticky="e", padx=8, pady=8
        )

    def open_folder(self, folder) -> None:
        try:
            self.controller.open_project(folder)
        except Exception as ex:
            messagebox.showerror(APP_TITLE, str(ex), parent=self.root)
            return
        self.root.title(self._title())
        self._update_summary()
        self._update_banner()
        self.show_step(0)
        self.set_status(f"Opened {folder}")

    def close(self) -> None:
        try:
            self.controller.save()
        except Exception:
            self.log.exception("Cannot save the parts list on close")
        self.root.destroy()

    def _report(self, text: str) -> None:
        self.log.error(text)
        messagebox.showerror(APP_TITLE, text, parent=self.root)

    def _on_callback_error(self, exc, value, tb) -> None:
        text = "".join(traceback.format_exception(exc, value, tb))
        self._report(text)


def main(args) -> int:
    try:
        root = TkinterDnD.Tk() if TkinterDnD is not None else tk.Tk()
    except tk.TclError as ex:
        print(f"Cannot open a window: {ex}", file=sys.stderr)
        return 1
    WizardApp(root, args)
    root.mainloop()
    return 0
