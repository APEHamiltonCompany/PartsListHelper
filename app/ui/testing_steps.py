"""Wizard steps for the Parts Required for Testing mode."""
from __future__ import annotations

import html
import os
import re
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from urllib.parse import urlparse

from .. import parts_request
from ..sharepoint.client import FileExistsOnServer
from .wizard import CHECKED, UNCHECKED, StepFrame

BREAK_PATTERN = re.compile(r"<br\s*/?>", re.IGNORECASE)
PARAGRAPH_PATTERN = re.compile(r"</p>|</tr>", re.IGNORECASE)
CELL_PATTERN = re.compile(r"</t[dh]>", re.IGNORECASE)
TAG_PATTERN = re.compile(r"<[^>]+>")


def _number(value) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _plain(html_body: str) -> str:
    text = BREAK_PATTERN.sub("\n", str(html_body or ""))
    text = PARAGRAPH_PATTERN.sub("\n", text)
    text = CELL_PATTERN.sub("\t", text)
    text = TAG_PATTERN.sub("", text)
    return html.unescape(text).strip()


class PickLinesStep(StepFrame):
    """Step 2: pick the sales order lines needed for testing."""

    COLUMNS = (
        "sel",
        "so",
        "product_number",
        "product_name",
        "so_qty",
        "qty",
        "requestor",
        "date_required",
        "status",
        "suggestion",
    )
    HEADINGS = {
        "sel": "Sel",
        "so": "SO",
        "product_number": "Product number",
        "product_name": "Product name",
        "so_qty": "SO qty",
        "qty": "Qty",
        "requestor": "Requestor",
        "date_required": "Date required",
        "status": "Status",
        "suggestion": "Suggestion",
    }
    WIDTHS = {
        "sel": 40,
        "so": 100,
        "product_number": 130,
        "product_name": 230,
        "so_qty": 70,
        "qty": 60,
        "requestor": 80,
        "date_required": 180,
        "status": 100,
        "suggestion": 210,
    }
    EDITABLE = {"#6": "qty", "#7": "requestor", "#8": "date_required", "#9": "status"}

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self.sort_column: str | None = None
        self.sort_reverse = False
        ttk.Label(
            self,
            text=(
                "Tick the lines needed for testing (020 parts are pre-selected), "
                "then adjust the quantity, requestor and date. "
                "Click a column heading to sort."
            ),
        ).grid(row=0, column=0, columnspan=2, sticky="w")
        buttons = ttk.Frame(self)
        buttons.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Button(buttons, text="Select 020 parts", command=self.select_020).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Select all", command=self.select_all).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Clear", command=self.clear).pack(side="left", padx=(0, 6))
        ttk.Button(buttons, text="Add another SO file\u2026", command=self.add_so_file).pack(
            side="left", padx=(0, 12)
        )
        bulk = ttk.Frame(buttons)
        bulk.pack(side="left")
        ttk.Label(bulk, text="Set for selected:").pack(side="left", padx=(0, 4))
        self.bulk_requestor = tk.StringVar(value="")
        ttk.Combobox(
            bulk,
            textvariable=self.bulk_requestor,
            values=parts_request.REQUESTORS,
            width=5,
            state="readonly",
        ).pack(side="left", padx=2)
        self.bulk_date = tk.StringVar(value="")
        self.bulk_date_box = ttk.Combobox(
            bulk,
            textvariable=self.bulk_date,
            values=parts_request.DATE_NOTES,
            width=26,
        )
        self.bulk_date_box.pack(side="left", padx=2)
        self.bulk_status = tk.StringVar(value="")
        ttk.Combobox(
            bulk,
            textvariable=self.bulk_status,
            values=parts_request.STATUSES,
            width=13,
            state="readonly",
        ).pack(side="left", padx=2)
        ttk.Button(bulk, text="Apply", command=self.apply_bulk).pack(side="left", padx=2)

        self.tree = ttk.Treeview(
            self, columns=self.COLUMNS, show="headings", selectmode="browse"
        )
        for column in self.COLUMNS:
            self.tree.heading(
                column,
                text=self._heading_text(column),
                command=lambda c=column: self.sort_by(c),
            )
            self.tree.column(column, width=self.WIDTHS[column], anchor="w")
        self.tree.grid(row=2, column=0, sticky="nsew", pady=(6, 0))
        scroll = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        scroll.grid(row=2, column=1, sticky="ns", pady=(6, 0))
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<Double-1>", self._on_double)
        self.status_var = tk.StringVar(value="")
        tk.Label(
            self,
            textvariable=self.status_var,
            fg="#8a4b00",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=3, column=0, columnspan=2, sticky="ew", pady=(6, 0))

    # -- actions ----------------------------------------------------------
    def _heading_text(self, column: str) -> str:
        text = self.HEADINGS[column]
        if column == self.sort_column:
            text += " \u25bc" if self.sort_reverse else " \u25b2"
        return text

    def sort_by(self, column: str) -> None:
        if column not in self.COLUMNS:
            return
        if column == self.sort_column:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_column = column
            self.sort_reverse = False
        for name in self.COLUMNS:
            self.tree.heading(name, text=self._heading_text(name))
        self.refresh()

    def _sort_key(self, row: dict):
        column = self.sort_column
        if column == "sel":
            return bool(row.get("selected"))
        if column in ("so_qty", "qty"):
            try:
                return int(row.get(column) or 0)
            except (TypeError, ValueError):
                return 0
        index = self.COLUMNS.index(column)
        return str(self._values(row)[index]).casefold()

    def _on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell":
            return None
        if self.tree.identify_column(event.x) != "#1":
            return None
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        self.toggle(iid)
        return "break"

    def _on_double(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        column = self.tree.identify_column(event.x)
        if column not in self.EDITABLE:
            return None
        self._edit_cell(iid, column)
        return "break"

    def toggle(self, key: str) -> None:
        row = self._row(key)
        if row is None:
            return
        self.controller.set_request_row(key, selected=not row.get("selected"))
        self._update_row(key)
        self.app.update_nav()

    def _set_all(self, predicate) -> None:
        for row in self.controller.request_rows():
            self.controller.set_request_row(
                str(row.get("key") or ""), selected=bool(predicate(row))
            )
        self.refresh()
        self.app.update_nav()

    def select_020(self) -> None:
        self._set_all(lambda row: parts_request.is_020(row.get("product_number")))

    def select_all(self) -> None:
        self._set_all(lambda row: True)

    def clear(self) -> None:
        self._set_all(lambda row: False)

    def apply_bulk(self) -> None:
        changes: dict = {}
        if self.bulk_requestor.get():
            changes["requestor"] = self.bulk_requestor.get()
        if self.bulk_date.get().strip():
            changes["date_required"] = self.bulk_date.get().strip()
        if self.bulk_status.get():
            changes["status"] = self.bulk_status.get()
        if not changes:
            self.status_var.set("Choose a requestor, date or status to apply")
            return
        for row in self.controller.request_rows():
            if not row.get("selected"):
                continue
            self.controller.set_request_row(str(row.get("key") or ""), **changes)
        self.refresh()
        self.app.update_nav()

    def add_so_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Add another sales order",
            initialdir=str(self.controller.project_folder or Path.home()),
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm")],
            parent=self.app.root,
        )
        if not path:
            return
        try:
            self.controller.add_so_file(path)
        except Exception as ex:
            self.status_var.set(str(ex))
            return
        self.refresh()
        self.app.update_nav()
        self.app.set_status(f"Added sales order lines from {Path(path).name}")

    def _edit_cell(self, key: str, column: str) -> None:
        name = self.EDITABLE.get(column)
        if name is None:
            return
        bbox = self.tree.bbox(key, column)
        if not bbox:
            return
        row = self._row(key)
        if row is None:
            return
        x, y, width, height = bbox
        value = row.get(name)
        if name == "qty":
            widget = ttk.Spinbox(
                self.tree, from_=0, to=max(int(row.get("so_qty") or 0), 1), width=8
            )
            widget.set(_number(value))
        elif name == "requestor":
            widget = ttk.Combobox(
                self.tree, values=parts_request.REQUESTORS, state="readonly"
            )
            widget.set(str(value or ""))
        elif name == "status":
            widget = ttk.Combobox(
                self.tree, values=parts_request.STATUSES, state="readonly"
            )
            widget.set(str(value or ""))
        else:
            widget = ttk.Combobox(self.tree, values=self._date_values())
            widget.set(str(value or ""))
        widget.place(x=x, y=y, width=width, height=height)
        widget.focus_set()
        state = {"done": False}

        def finish(_event=None) -> None:
            if state["done"]:
                return
            state["done"] = True
            text = widget.get()
            widget.destroy()
            self._apply(key, name, text)

        def cancel(_event=None) -> None:
            if state["done"]:
                return
            state["done"] = True
            widget.destroy()

        widget.bind("<Return>", finish)
        widget.bind("<FocusOut>", finish)
        widget.bind("<<ComboboxSelected>>", finish)
        widget.bind("<Escape>", cancel)

    def _apply(self, key: str, name: str, text: str) -> None:
        if name == "qty":
            try:
                value = int(str(text).strip())
            except (TypeError, ValueError):
                value = 0
            self.controller.set_request_row(key, qty=value)
        else:
            self.controller.set_request_row(key, **{name: str(text).strip()})
        self._update_row(key)
        self.app.update_nav()

    # -- state ------------------------------------------------------------
    def _row(self, key: str) -> dict | None:
        for row in self.controller.request_rows():
            if str(row.get("key") or "") == key:
                return row
        return None

    def _values(self, row: dict) -> tuple:
        return (
            CHECKED if row.get("selected") else UNCHECKED,
            row.get("so", ""),
            row.get("product_number", ""),
            row.get("product_name", ""),
            _number(row.get("so_qty")),
            _number(row.get("qty")),
            row.get("requestor", ""),
            row.get("date_required", ""),
            row.get("status", ""),
            row.get("reason", ""),
        )

    def _update_row(self, key: str) -> None:
        row = self._row(key)
        if row is None or not self.tree.exists(key):
            return
        self.tree.item(key, values=self._values(row))
        self.status_var.set(self._summary())

    def _summary(self) -> str:
        rows = self.controller.request_rows()
        selected = sum(1 for row in rows if row.get("selected"))
        problems = parts_request.validate(rows)
        text = f"{selected} of {len(rows)} line(s) selected"
        if problems:
            text += " \u2014 " + "; ".join(problems[:3])
        return text

    def _date_values(self) -> list[str]:
        values: list[str] = []
        test = self.controller.request_test_date()
        if test:
            values.append(test)
        values.extend(parts_request.DATE_NOTES)
        return values

    def _sync_date_values(self) -> None:
        self.bulk_date_box.configure(values=self._date_values())

    def refresh(self) -> None:
        self._sync_date_values()
        self.tree.delete(*self.tree.get_children())
        rows = self.controller.request_rows()
        if self.sort_column:
            rows = sorted(rows, key=self._sort_key, reverse=self.sort_reverse)
        for row in rows:
            key = str(row.get("key") or "")
            if not key or self.tree.exists(key):
                continue
            self.tree.insert("", "end", iid=key, values=self._values(row))
        self.status_var.set(self._summary())

    def on_enter(self) -> None:
        self.refresh()

    def can_advance(self) -> tuple[bool, str]:
        if any(row.get("selected") for row in self.controller.request_rows()):
            return True, ""
        return False, "Select at least one sales order line"


class HeaderStep(StepFrame):
    """Step 3: the request header and the validation summary."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        box = ttk.LabelFrame(self, text="Request header", padding=8)
        box.grid(row=0, column=0, sticky="ew")
        box.columnconfigure(1, weight=1)
        ttk.Label(box, text="SO").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.so_var = tk.StringVar(value="")
        ttk.Entry(box, textvariable=self.so_var).grid(row=0, column=1, sticky="ew")
        ttk.Label(box, text="Customer").grid(
            row=1, column=0, sticky="w", padx=(0, 8), pady=(6, 0)
        )
        self.customer_var = tk.StringVar(value="")
        ttk.Entry(box, textvariable=self.customer_var).grid(
            row=1, column=1, sticky="ew", pady=(6, 0)
        )
        ttk.Label(box, text="WO firm date (optional)").grid(
            row=2, column=0, sticky="w", padx=(0, 8), pady=(6, 0)
        )
        self.date_var = tk.StringVar(value="")
        ttk.Entry(box, textvariable=self.date_var).grid(
            row=2, column=1, sticky="ew", pady=(6, 0)
        )
        ttk.Label(
            box,
            text="Separate several sales orders with a comma.",
            foreground="#555555",
        ).grid(row=3, column=1, sticky="w", pady=(4, 0))
        self.summary_var = tk.StringVar(value="")
        ttk.Label(
            self,
            textvariable=self.summary_var,
            font=("Segoe UI", 10, "bold"),
        ).grid(row=1, column=0, sticky="w", pady=(8, 0))
        self.problems_var = tk.StringVar(value="")
        tk.Label(
            self,
            textvariable=self.problems_var,
            fg="#b00020",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=2, column=0, sticky="ew", pady=(6, 0))

    def commit(self) -> None:
        self.controller.set_request_header(
            so=self.so_var.get(),
            customer=self.customer_var.get(),
            wo_firm_date=self.date_var.get(),
        )

    def refresh(self) -> None:
        rows = self.controller.request_rows()
        selected = [row for row in rows if row.get("selected")]
        problems = parts_request.validate(rows)
        self.summary_var.set(
            f"{len(selected)} line(s) selected for testing, {len(rows)} on the sales order"
        )
        self.problems_var.set("\n".join(problems))

    def on_enter(self) -> None:
        header = self.controller.request_header()
        self.so_var.set(", ".join(header.get("so") or []))
        self.customer_var.set(str(header.get("customer") or ""))
        self.date_var.set(str(header.get("wo_firm_date") or ""))
        self.refresh()

    def can_advance(self) -> tuple[bool, str]:
        problems = parts_request.validate(self.controller.request_rows())
        if problems:
            self.problems_var.set("\n".join(problems))
            return False, "Fix the validation errors before continuing"
        return True, ""


class SaveUploadStep(StepFrame):
    """Step 4: save the workbook and upload it to SharePoint."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        local = ttk.LabelFrame(self, text="Workbook", padding=8)
        local.grid(row=0, column=0, sticky="ew")
        local.columnconfigure(0, weight=1)
        self.local_var = tk.StringVar(value="")
        ttk.Label(local, textvariable=self.local_var, anchor="w", wraplength=820).grid(
            row=0, column=0, sticky="ew"
        )
        row = ttk.Frame(local)
        row.grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Button(row, text="Save workbook", command=self.save).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(row, text="Open", command=self.open_local).pack(side="left")

        folder = ttk.LabelFrame(self, text="SharePoint folder", padding=8)
        folder.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        folder.columnconfigure(0, weight=1)
        self.folder_var = tk.StringVar(value="")
        ttk.Entry(folder, textvariable=self.folder_var).grid(row=0, column=0, sticky="ew")
        buttons = ttk.Frame(folder)
        buttons.grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Button(buttons, text="Browse\u2026", command=self.browse).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(buttons, text="Upload", command=self.upload).pack(side="left")

        link = ttk.LabelFrame(self, text="SharePoint link", padding=8)
        link.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        link.columnconfigure(0, weight=1)
        self.link_var = tk.StringVar(value="")
        ttk.Label(link, textvariable=self.link_var, anchor="w", wraplength=820).grid(
            row=0, column=0, sticky="ew"
        )
        link_buttons = ttk.Frame(link)
        link_buttons.grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Button(link_buttons, text="Open", command=self.open_link).pack(
            side="left", padx=(0, 6)
        )
        ttk.Button(link_buttons, text="Copy link", command=self.copy_link).pack(side="left")

        self.status_var = tk.StringVar(value="")
        tk.Label(
            self,
            textvariable=self.status_var,
            fg="#8a4b00",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=3, column=0, sticky="ew", pady=(8, 0))

    # -- actions ----------------------------------------------------------
    def save(self) -> None:
        try:
            path = self.controller.save_request_workbook(overwrite=False)
        except FileExistsError:
            if not messagebox.askyesno(
                self.app.base_title,
                "The workbook already exists in the project folder. Overwrite it?",
                parent=self.app.root,
            ):
                return
            try:
                path = self.controller.save_request_workbook(overwrite=True)
            except Exception as ex:
                self.status_var.set(str(ex))
                return
        except Exception as ex:
            self.status_var.set(str(ex))
            return
        self.refresh()
        self.app.set_status(f"Saved {path}")

    def upload(self) -> None:
        folder = self.folder_var.get()
        try:
            url = self.controller.upload_request(folder, overwrite=False)
        except FileExistsOnServer:
            if not messagebox.askyesno(
                self.app.base_title,
                "The file already exists in that SharePoint folder. Overwrite it?",
                parent=self.app.root,
            ):
                return
            try:
                url = self.controller.upload_request(folder, overwrite=True)
            except Exception as ex:
                self.status_var.set(str(ex))
                return
        except Exception as ex:
            self.status_var.set(str(ex))
            return
        self.refresh()
        self.app.set_status(f"Uploaded {url}" if url else "Upload finished")

    def browse(self) -> None:
        start = self.folder_var.get().strip()
        if not start:
            self.status_var.set("Set a SharePoint folder first")
            return
        dialog = tk.Toplevel(self.app.root)
        dialog.title("Browse SharePoint folders")
        dialog.geometry("640x420")
        dialog.transient(self.app.root)
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)
        path_var = tk.StringVar(value=start)
        ttk.Label(dialog, textvariable=path_var, padding=8).grid(row=0, column=0, sticky="ew")
        listing = tk.Listbox(dialog)
        listing.grid(row=1, column=0, sticky="nsew", padx=8)
        status_var = tk.StringVar(value="")
        tk.Label(dialog, textvariable=status_var, fg="#8a4b00", anchor="w").grid(
            row=2, column=0, sticky="ew", padx=8
        )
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
            dialog.destroy()

        listing.bind("<Double-1>", descend)
        row = ttk.Frame(dialog)
        row.grid(row=3, column=0, sticky="ew", padx=8, pady=8)
        ttk.Button(row, text="Up", command=up).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Select", command=choose).pack(side="left", padx=(0, 6))
        ttk.Button(row, text="Cancel", command=dialog.destroy).pack(side="left")
        load(start)

    def open_local(self) -> None:
        path = str((self.controller.request or {}).get("local_path") or "")
        if not path or not Path(path).is_file():
            self.status_var.set("Save the workbook first")
            return
        try:
            os.startfile(path)
        except OSError as ex:
            self.status_var.set(str(ex))

    def open_link(self) -> None:
        url = str((self.controller.request or {}).get("sharepoint_url") or "")
        if not url:
            self.status_var.set("Upload the workbook first")
            return
        webbrowser.open(url)

    def copy_link(self) -> None:
        url = str((self.controller.request or {}).get("sharepoint_url") or "")
        if not url:
            self.status_var.set("Upload the workbook first")
            return
        self.app.root.clipboard_clear()
        self.app.root.clipboard_append(url)
        self.app.set_status("Link copied to the clipboard")

    # -- state ------------------------------------------------------------
    def refresh(self) -> None:
        state = self.controller.request or {}
        self.local_var.set(str(state.get("local_path") or "No workbook saved yet"))
        self.link_var.set(str(state.get("sharepoint_url") or "Not uploaded yet"))
        folder = str(state.get("sharepoint_folder") or "") or self.controller.hardware_folder()
        self.folder_var.set(folder)

    def on_enter(self) -> None:
        self.refresh()

    def can_advance(self) -> tuple[bool, str]:
        return True, ""


class NotifyStep(StepFrame):
    """Step 5: open a pre-filled e-mail draft; nothing is sent automatically."""

    def build(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        box = ttk.LabelFrame(self, text="Recipients", padding=8)
        box.grid(row=0, column=0, sticky="ew")
        box.columnconfigure(1, weight=1)
        ttk.Label(box, text="To").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.to_var = tk.StringVar(value="")
        ttk.Entry(box, textvariable=self.to_var).grid(row=0, column=1, sticky="ew")
        ttk.Label(box, text="CC").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=(6, 0))
        self.cc_var = tk.StringVar(value="")
        ttk.Entry(box, textvariable=self.cc_var).grid(
            row=1, column=1, sticky="ew", pady=(6, 0)
        )
        ttk.Label(box, text="Project coordinator").grid(
            row=2, column=0, sticky="w", padx=(0, 8), pady=(6, 0)
        )
        self.pc_var = tk.StringVar(value="")
        ttk.Entry(box, textvariable=self.pc_var).grid(
            row=2, column=1, sticky="ew", pady=(6, 0)
        )
        ttk.Label(
            box,
            text="Saved for this user and added to To.",
            foreground="#555555",
        ).grid(row=3, column=1, sticky="w", pady=(4, 0))

        subject = ttk.LabelFrame(self, text="Subject", padding=8)
        subject.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        subject.columnconfigure(0, weight=1)
        self.subject_var = tk.StringVar(value="")
        ttk.Label(subject, textvariable=self.subject_var, anchor="w", wraplength=820).grid(
            row=0, column=0, sticky="ew"
        )

        body = ttk.LabelFrame(self, text="Body", padding=8)
        body.grid(row=2, column=0, sticky="nsew", pady=(8, 0))
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        self.body = tk.Text(body, height=10, wrap="word", state="disabled")
        self.body.grid(row=0, column=0, sticky="nsew")

        ttk.Button(self, text="Open e-mail in Outlook", command=self.open_email).grid(
            row=3, column=0, sticky="w", pady=(8, 0)
        )
        ttk.Label(
            self,
            text=(
                "Opens a pre-filled message. Review it and click Send in Outlook "
                "\u2014 nothing is sent automatically."
            ),
            foreground="#555555",
        ).grid(row=4, column=0, sticky="w", pady=(4, 0))
        self.status_var = tk.StringVar(value="")
        tk.Label(
            self,
            textvariable=self.status_var,
            fg="#8a4b00",
            anchor="w",
            justify="left",
            wraplength=820,
        ).grid(row=5, column=0, sticky="ew", pady=(6, 0))

    def open_email(self) -> None:
        parts_request.save_coordinator(self.pc_var.get())
        try:
            result = self.controller.open_request_email(
                to=self.to_var.get(), cc=self.cc_var.get()
            )
        except Exception as ex:
            self.status_var.set(str(ex))
            return
        self.refresh()
        self.status_var.set(
            "Outlook draft opened. Review it and click Send in Outlook."
            if result == "outlook"
            else "E-mail draft opened in your mail app. Review it and click Send."
        )
        self.app.set_status("Nothing was sent automatically")

    def refresh(self) -> None:
        fields = self.controller.email_draft_fields()
        self.to_var.set("; ".join(fields["to"]))
        self.cc_var.set("; ".join(fields["cc"]))
        self.pc_var.set(parts_request.load_coordinator())
        self.subject_var.set(fields["subject"])
        self.body.configure(state="normal")
        self.body.delete("1.0", "end")
        self.body.insert("1.0", _plain(fields["html_body"]))
        self.body.configure(state="disabled")

    def on_enter(self) -> None:
        self.refresh()

    def submit(self) -> None:
        self.app.close()

    def can_advance(self) -> tuple[bool, str]:
        return True, ""
