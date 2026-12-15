# SPDX-License-Identifier: AGPL-3.0-only
# Copyright (c) ragardner

from __future__ import annotations

import csv
import json
import os
import re
import tkinter as tk
from collections.abc import Callable
from contextlib import suppress
from itertools import islice, repeat
from tkinter import filedialog, ttk

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font
from tksheet import (
    Sheet,
    convert_align,
    move_elements_by_mapping,
)

from .classes import (
    TreeBuilder,
)
from .constants import (
    BF,
    EF,
    EFB,
    ERR_ASK_FNT,
    TF,
    app_title,
    blue_fill,
    changelog_header,
    ctrl_button,
    green_fill,
    lge_font_size,
    menu_accel,
    menu_kwargs,
    mono_font,
    sheet_header_font,
    std_font_size,
    themes,
    top_left_icon,
)
from .fill_column import (
    CELL_CHOICES,
    CELL_EMPTINESS,
    TREE_FIELDS,
    TREE_PLACE,
    TREE_PLACE_CHOICES,
    WHO_CHOICES,
    ascii_int,
    inserted_column_token,
    inserted_tree_field,
    parse_template,
)
from .functions import (
    b32_x_dict,
    bytes_io_wb,
    center,
    clipboard_json_loads,
    csv_str_x_data,
    equalize_sublist_lens,
    full_sheet_to_dict,
    get_json_format,
    get_json_from_file,
    json_saved_id_parent_cols,
    json_to_sheet,
    str_io_csv_writer,
    to_clipboard,
    ws_x_data,
    ws_x_program_data_str,
    xlsx_changelog_header,
)
from .widgets import (
    Button,
    DataFormatSelector,
    Display_Text,
    Entry_With_Scrollbar,
    Ez_Dropdown,
    Fast_Selector,
    Flattened_Column_Selector,
    Frame,
    Id_Parent_Column_Selector,
    Label,
    Normal_Entry,
    Readonly_Entry_With_Scrollbar,
    Scrollbar,
    Single_Column_Selector,
    Status_Bar,
    Working_Text,
    Wrapped_Text_With_Find_And_Yscroll,
    X_Checkbutton,
    row_move_kept_titles,
)


def new_toplevel_chores(toplevel, parent, title, grab=True, resizable=False):
    toplevel.withdraw()
    if grab:
        toplevel.grab_set()
    toplevel.resizable(True, True)
    toplevel.tk.call("wm", "iconphoto", toplevel._w, tk.PhotoImage(format="gif", data=top_left_icon))
    toplevel.title(title)
    if grab:
        toplevel.wm_transient(parent)
    return parent


def show_toplevel_chores(
    toplevel: tk.Tk | tk.Toplevel,
    width: None | int | tk.Misc = None,
    height: None | int | tk.Misc = None,
    wait_window: bool = True,
    focus: None | tk.Misc | Callable = None,
) -> None:
    toplevel.update_idletasks()
    if width is None:
        width = toplevel.winfo_reqwidth()
    elif isinstance(width, tk.Misc):
        width = width.winfo_reqwidth()

    if height is None:
        height = toplevel.winfo_reqheight()
    elif isinstance(height, tk.Misc):
        height = height.winfo_reqheight()

    center(toplevel, width, height)
    toplevel.deiconify()
    toplevel.focus_force()
    if focus is not None:
        focus() if callable(focus) else focus.focus_set()

    if wait_window:
        toplevel.wait_window()


class Export_Flattened_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.theme = theme
        self.C = new_toplevel_chores(toplevel=self, parent=C, title=f"{app_title} - Flatten sheet", resizable=True)

        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            header_font=sheet_header_font,
            outline_thickness=0,
        )

        # Menubar
        self.menubar = tk.Menu(self, **menu_kwargs)
        self.config(menu=self.menubar)

        self.file_menu = tk.Menu(self.menubar, tearoff=0, **menu_kwargs)
        self.menubar.add_cascade(label="File", menu=self.file_menu, **menu_kwargs)
        self.file_menu.add_command(label="Save As", command=self.save_as, **menu_kwargs)

        self.edit_menu = tk.Menu(self.menubar, tearoff=0, **menu_kwargs)
        self.menubar.add_cascade(label="Edit", menu=self.edit_menu, **menu_kwargs)
        self.edit_menu.add_command(
            label="Undo",
            command=self.sheetdisplay.undo,
            image=self.C.icons["ICON_UNDO"],
            accelerator=menu_accel("Z"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Redo",
            command=self.sheetdisplay.redo,
            image=self.C.icons["ICON_REDO"],
            accelerator=menu_accel("Shift", "Z"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Copy",
            command=self.sheetdisplay.copy,
            image=self.C.icons["ICON_COPY"],
            accelerator=menu_accel("C"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Cut",
            command=self.sheetdisplay.cut,
            image=self.C.icons["ICON_CUT"],
            accelerator=menu_accel("X"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Paste",
            command=self.sheetdisplay.paste,
            image=self.C.icons["ICON_PASTE"],
            accelerator=menu_accel("V"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Delete",
            command=self.sheetdisplay.delete,
            image=self.C.icons["ICON_DEL"],
            accelerator="Del",
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_separator()
        self.edit_menu.add_command(
            label="Copy Table as Tab-Separated CSV",
            command=self.clipboard_indent,
            image=self.C.icons["ICON_COPY"],
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Copy Table as Comma-Separated CSV",
            command=self.clipboard_comma,
            image=self.C.icons["ICON_COPY"],
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Copy Table as JSON",
            command=self.clipboard_json,
            image=self.C.icons["ICON_COPY"],
            compound="left",
            **menu_kwargs,
        )

        self.view_menu = tk.Menu(self.menubar, tearoff=0, **menu_kwargs)
        self.menubar.add_cascade(label="Selectors", menu=self.view_menu, **menu_kwargs)

        self.show_controls_var = tk.BooleanVar(value=True)
        self.view_menu.add_checkbutton(
            label="Show Controls", variable=self.show_controls_var, command=self.reconfigure_panels, **menu_kwargs
        )

        self.show_detail_var = tk.BooleanVar(value=False)
        self.view_menu.add_checkbutton(
            label="Show Detail Excluder", variable=self.show_detail_var, command=self.reconfigure_panels, **menu_kwargs
        )
        self.show_end_detail_var = tk.BooleanVar(value=False)
        self.view_menu.add_checkbutton(
            label="Show End Details", variable=self.show_end_detail_var, command=self.reconfigure_panels, **menu_kwargs
        )

        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.USER_HAS_QUIT = False
        self.wb_ = None
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=0)
        self.grid_columnconfigure(2, weight=0)
        self.grid_columnconfigure(3, weight=0)
        self.grid_rowconfigure(0, weight=1)

        self.left_frame = tk.Frame(self, bg=themes[theme].top_left_bg)
        self.left_frame.grid_columnconfigure(0, weight=1)

        self.selector = Single_Column_Selector(self.left_frame, command=self.build_flattened, theme=theme)
        self.selector.enable_me()

        self.selector.set_columns([self.C.headers[h].name for h in self.C.hiers])
        self.selector.grid(row=0, column=0, sticky="nwe", pady=(10, 20), padx=10)

        self.include_details_button = X_Checkbutton(
            self.left_frame,
            text="Include detail columns  ",
            style="x_button.Std.TButton",
            compound="right",
            checked=self.C.xlsx_flattened_detail_columns,
            command=self.build_flattened,
        )
        self.include_details_button.grid(row=1, column=0, sticky="new", pady=(10, 5), padx=10)

        self.justify_left_button = X_Checkbutton(
            self.left_frame,
            text="Justify left  ",
            style="x_button.Std.TButton",
            compound="right",
            checked=self.C.xlsx_flattened_justify,
            command=self.build_flattened,
        )
        self.justify_left_button.grid(row=3, column=0, sticky="new", pady=5, padx=10)

        self.order_button = X_Checkbutton(
            self.left_frame,
            text="Reverse Order  ",
            style="x_button.Std.TButton",
            compound="right",
            checked=self.C.xlsx_flattened_reverse_order,
            command=self.build_flattened,
        )
        self.order_button.grid(row=4, column=0, sticky="new", pady=5, padx=10)

        self.add_index_button = X_Checkbutton(
            self.left_frame,
            text="Add index column  ",
            style="x_button.Std.TButton",
            compound="right",
            checked=self.C.xlsx_flattened_add_index,
            command=self.build_flattened,
        )
        self.add_index_button.grid(row=5, column=0, sticky="new", pady=5, padx=10)

        self.subtract_levels_var = tk.IntVar(value=0)
        self.subtract_frame = tk.Frame(self.left_frame, bg=themes[theme].top_left_bg)
        self.subtract_frame.grid(row=6, column=0, sticky="new", pady=(5, 10), padx=10)
        tk.Label(
            self.subtract_frame,
            text="Remove End IDs:",
            bg=themes[theme].top_left_bg,
            fg=themes[theme].table_fg,
            anchor="w",
        ).pack(side="left")

        def is_numeric(value):
            if value == "":
                return True
            if not value.isdigit():
                return False
            try:
                num = int(value)
                return 0 <= num <= 99999
            except ValueError:
                return False

        validate_cmd = self.register(is_numeric)

        self.subtract_spinbox = ttk.Entry(
            self.subtract_frame,
            textvariable=self.subtract_levels_var,
            validate="key",
            validatecommand=(validate_cmd, "%P"),
            justify="right",
        )
        self.subtract_spinbox.bind("<Return>", self.build_flattened)
        self.subtract_spinbox.pack(side="left", padx=(5, 0), fill="x", expand=True)

        self.build_button = Button(
            self.left_frame,
            text=" Flatten sheet ",
            style="EF.Std.TButton",
            command=self.build_flattened,
        )
        self.build_button.grid(row=7, column=0, pady=10, padx=10, sticky="nsew")

        self.detail_frame = Frame(self, theme=theme)
        self.detail_frame.grid_propagate(0)
        self.detail_frame.grid_rowconfigure(1, weight=1)
        self.detail_frame.grid_columnconfigure(0, weight=1)
        self.detail_frame.grid_columnconfigure(1, weight=0)

        self.detail_label = Label(
            self.detail_frame,
            text="Include Details:",
            font=EFB,
            theme=theme,
        )
        self.detail_label.grid(row=0, column=0, sticky="nsw", padx=10, pady=(10, 0))
        self.detail_label.update_idletasks()

        self.hide_detail_button = tk.Button(
            self.detail_frame,
            text="X",
            command=lambda: (self.show_detail_var.set(False), self.reconfigure_panels()),
            bg=themes[theme].top_left_bg,
            fg=themes[theme].table_fg,
            relief="flat",
        )
        self.hide_detail_button.grid(row=0, column=1, sticky="ne", padx=10, pady=(10, 0))
        self.hide_detail_button.update_idletasks()

        self.detail_col_selector = Fast_Selector(self.detail_frame, theme=theme)
        self.detail_col_selector.grid(row=1, column=0, columnspan=2, sticky="nswe", padx=10, pady=(10, 0))
        detail_names = [
            self.C.headers[h].name
            for h in range(len(self.C.headers))
            if self.C.headers[h].type_ not in ("ID", "Parent")
        ]
        self.detail_col_selector.load_cols(detail_names)

        self.end_detail_frame = Frame(self, theme=theme)
        self.end_detail_frame.grid_propagate(0)
        self.end_detail_frame.grid_rowconfigure(1, weight=1)
        self.end_detail_frame.grid_columnconfigure(0, weight=1)
        self.end_detail_frame.grid_columnconfigure(1, weight=0)

        self.end_detail_label = Label(
            self.end_detail_frame,
            text="End ID Details:",
            font=EFB,
            theme=theme,
        )
        self.end_detail_label.grid(row=0, column=0, sticky="nsw", padx=10, pady=(10, 0))
        self.end_detail_label.update_idletasks()

        self.hide_end_detail_button = tk.Button(
            self.end_detail_frame,
            text="X",
            command=lambda: (self.show_end_detail_var.set(False), self.reconfigure_panels()),
            bg=themes[theme].top_left_bg,
            fg=themes[theme].table_fg,
            relief="flat",
        )
        self.hide_end_detail_button.grid(row=0, column=1, sticky="ne", padx=10, pady=(10, 0))
        self.hide_end_detail_button.update_idletasks()

        self.end_detail_selector = Fast_Selector(self.end_detail_frame, theme=theme)
        self.end_detail_selector.grid(row=1, column=0, columnspan=2, sticky="nswe", padx=10, pady=(10, 0))
        self.end_detail_selector.set_sheet_data([[name] for name in detail_names])

        self.keep_other_columns_button = X_Checkbutton(
            self.end_detail_frame,
            text="Keep other columns",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
            command=self.build_flattened,
        )
        self.keep_other_columns_button.grid(row=2, column=0, columnspan=2, sticky="ew", padx=10, pady=(8, 10))

        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.extra_bindings("begin_edit_cell", self.begin_edit)
        self.sheetdisplay.extra_bindings("end_edit_cell", self.end_edit)
        self.sheetdisplay.headers(newheaders=0)
        self.sheetdisplay.grid(row=0, column=1, rowspan=8, sticky="nswe")

        self.status_bar = Status_Bar(
            self, text="Use the parent column selector to change hierarchy output", theme=theme
        )
        self.status_bar.grid(row=8, column=0, columnspan=2, sticky="nswe")
        # self.build_flattened()
        self.bind("<Escape>", self.cancel)

        show_toplevel_chores(self, width=1200, height=750, wait_window=False)
        self.selector.set_col(self.C.hiers.index(self.C.pc))
        self.reconfigure_panels()
        self.wait_window()

    def reconfigure_panels(self):
        self.left_frame.grid_remove()
        self.detail_frame.grid_remove()
        self.end_detail_frame.grid_remove()
        current_col = 0
        if self.show_controls_var.get():
            self.left_frame.grid(row=0, column=current_col, rowspan=8, sticky="nsw")
            current_col += 1
        if self.show_detail_var.get():
            self.detail_frame.grid(row=0, column=current_col, rowspan=8, sticky="ns")
            current_col += 1
        if self.show_end_detail_var.get():
            self.end_detail_frame.grid(row=0, column=current_col, rowspan=8, sticky="ns")
            current_col += 1
        sheet_col = current_col
        self.sheetdisplay.grid_configure(column=sheet_col)
        current_col += 1
        for c in range(4):
            self.grid_columnconfigure(c, weight=0)
        self.grid_columnconfigure(sheet_col, weight=1)
        self.status_bar.grid_configure(column=0, columnspan=current_col)
        if self.show_detail_var.get() or self.show_end_detail_var.get():
            width = max(
                self.detail_label.winfo_reqwidth() + self.hide_detail_button.winfo_reqwidth(),
                self.end_detail_label.winfo_reqwidth() + self.hide_end_detail_button.winfo_reqwidth(),
                self.keep_other_columns_button.winfo_reqwidth(),
            ) + 70
            if self.show_detail_var.get():
                self.detail_frame.config(width=width)
                self.detail_col_selector.update_display()
            if self.show_end_detail_var.get():
                self.end_detail_frame.config(width=width)
                self.end_detail_selector.update_display()

    def end_edit(self, event=None):
        self.bind("<Escape>", self.cancel)

    def begin_edit(self, event=None):
        self.unbind("<Escape>")
        return event.value

    def start_work(self, msg=""):
        self.status_bar.change_text(msg)
        self.disable_widgets()

    def stop_work(self, msg=""):
        self.status_bar.change_text(msg)
        self.enable_widgets()

    def enable_widgets(self):
        for i in range(self.menubar.index("end") + 1):
            self.menubar.entryconfig(i, state="normal")
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.extra_bindings("begin_edit_cell", self.begin_edit)
        self.sheetdisplay.extra_bindings("end_edit_cell", self.end_edit)
        self.sheetdisplay.basic_bindings(True)
        self.build_button.config(state="normal")
        self.selector.enable_me()

    def disable_widgets(self):
        for i in range(self.menubar.index("end") + 1):
            self.menubar.entryconfig(i, state="disabled")
        self.build_button.config(state="disabled")
        self.sheetdisplay.disable_bindings()
        self.sheetdisplay.extra_bindings("begin_edit_cell", None)
        self.sheetdisplay.extra_bindings("end_edit_cell", None)
        self.sheetdisplay.basic_bindings(False)
        self.selector.disable_me()
        self.update()

    def try_to_close_wb(self):
        with suppress(Exception):
            self.wb_.close()
        with suppress(Exception):
            self.wb_ = None

    def USER_HAS_CLOSED_WINDOW(self, callback=None):
        self.USER_HAS_QUIT = True
        with suppress(Exception):
            self.try_to_close_wb()
        self.destroy()

    def clipboard_json(self):
        self.start_work("Copying to clipboard...")
        to_clipboard(
            self.C.C,
            json.dumps(
                full_sheet_to_dict(
                    self.sheetdisplay.get_sheet_data()[0],
                    self.sheetdisplay.get_sheet_data()[1:],
                    include_headers=True,
                    format_=self.C.json_format,
                ),
                indent=4,
            ),
        )
        self.stop_work("Sheet successfully copied to clipboard as json!")

    def clipboard_indent(self):
        self.start_work("Copying to clipboard...")
        s, writer = str_io_csv_writer(dialect=csv.excel_tab)
        writer.writerows(self.sheetdisplay.get_sheet_data())
        to_clipboard(self.C.C, s.getvalue().rstrip())
        self.stop_work("Sheet successfully copied to clipboard (indent separated)!")

    def clipboard_comma(self):
        self.start_work("Copying to clipboard...")
        s, writer = str_io_csv_writer(dialect=csv.excel)
        writer.writerows(self.sheetdisplay.get_sheet_data())
        to_clipboard(self.C.C, s.getvalue().rstrip())
        self.stop_work("Sheet successfully copied to clipboard (comma separated)!")

    def build_flattened(self, event=None):
        self.start_work("Flattening sheet...")
        self.sheetdisplay.deselect("all")

        selected_cols = self.detail_col_selector.get_selected_rows()
        selected_end_cols = self.end_detail_selector.get_selected_rows()
        finalized_cols = set()
        end_cols = []
        ctr = 0
        for i, h in enumerate(self.C.headers):
            if h.type_ not in ("ID", "Parent"):
                if ctr in selected_cols:
                    finalized_cols.add(i)
                if ctr in selected_end_cols:
                    end_cols.append(i)
                ctr += 1
        self.sheetdisplay.set_sheet_data(
            data=TreeBuilder().build_flattened(
                input_sheet=self.C.sheet.MT.data,
                output_sheet=[],
                nodes=self.C.nodes,
                headers=[f"{hdr.name}" for hdr in self.C.headers],
                ic=int(self.C.ic),
                pc=int(self.C.hiers[self.selector.get_col()]),
                hiers=list(self.C.hiers),
                detail_columns=self.include_details_button.get_checked(),
                justify_left=self.justify_left_button.get_checked(),
                reverse=self.order_button.get_checked(),
                add_index=self.add_index_button.get_checked(),
                empty_cells_to_none=True,
                detail_cols_indices=finalized_cols,
                remove_end_ids=self.subtract_levels_var.get(),
                end_detail_cols_indices=end_cols or None,
                keep_other_columns=self.keep_other_columns_button.get_checked(),
            ),
            verify=False,
        )
        self.stop_work("Sheet successfully flattened!")

    def save_as(self):
        self.start_work("Opened save dialog")
        newfile = filedialog.asksaveasfilename(
            parent=self,
            title="Save as",
            filetypes=[("Excel file", ".xlsx"), ("JSON File", ".json"), ("CSV File", ".csv"), ("TSV File", ".tsv")],
            defaultextension=".xlsx",
            confirmoverwrite=True,
        )
        if not newfile:
            self.stop_work()
            return
        newfile = os.path.normpath(newfile)
        if not newfile.lower().endswith((".csv", ".xlsx", ".json", ".tsv")):
            self.stop_work("Can only save .json/.csv/.xlsx file types")
            return
        self.status_bar.change_text("Saving...")
        try:
            if newfile.lower().endswith(".xlsx"):
                self.wb_ = Workbook(write_only=True)
                ws = self.wb_.create_sheet(title="Sheet1")
                ws.freeze_panes = "A2"
                for row in self.sheetdisplay.get_sheet_data():
                    ws.append(row)
                self.wb_.save(newfile)
                self.try_to_close_wb()
            elif newfile.lower().endswith(".json"):
                with open(newfile, "w", newline="") as fh:
                    fh.write(
                        json.dumps(
                            full_sheet_to_dict(
                                self.sheetdisplay.get_sheet_data()[0],
                                self.sheetdisplay.get_sheet_data()[1:],
                                include_headers=True,
                                format_=self.C.json_format,
                            ),
                            indent=4,
                        )
                    )
            elif newfile.lower().endswith((".tsv", ".csv")):
                with open(newfile, "w", newline="", encoding="utf-8") as fh:
                    writer = csv.writer(
                        fh,
                        dialect=csv.excel_tab if newfile.lower().endswith(".tsv") else csv.excel,
                        lineterminator="\n",
                    )
                    writer.writerows(self.sheetdisplay.get_sheet_data())
        except Exception as error_msg:
            self.try_to_close_wb()
            self.stop_work(f"Error saving file: {error_msg}")
            return
        self.stop_work("Success! Flattened sheet saved")

    def cancel(self, event=None):
        self.USER_HAS_CLOSED_WINDOW()


LEVEL_INDENT_FORMATS = (
    "One detail",
    "Multi-detail",
    "With header",
)


class Export_Level_Indent_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.theme = theme
        self.C = new_toplevel_chores(toplevel=self, parent=C, title=f"{app_title} - Level-indent sheet", resizable=True)
        self.has_header = False
        self.detail_off: set[int] = set()
        self.hidden_detail_col = None
        self.detail_shown: list[tuple[int, str]] = []

        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            header_font=sheet_header_font,
            outline_thickness=0,
        )

        self.menubar = tk.Menu(self, **menu_kwargs)
        self.config(menu=self.menubar)

        self.file_menu = tk.Menu(self.menubar, tearoff=0, **menu_kwargs)
        self.menubar.add_cascade(label="File", menu=self.file_menu, **menu_kwargs)
        self.file_menu.add_command(label="Save As", command=self.save_as, **menu_kwargs)

        self.edit_menu = tk.Menu(self.menubar, tearoff=0, **menu_kwargs)
        self.menubar.add_cascade(label="Edit", menu=self.edit_menu, **menu_kwargs)
        self.edit_menu.add_command(
            label="Undo",
            command=self.sheetdisplay.undo,
            image=self.C.icons["ICON_UNDO"],
            accelerator=menu_accel("Z"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Redo",
            command=self.sheetdisplay.redo,
            image=self.C.icons["ICON_REDO"],
            accelerator=menu_accel("Shift", "Z"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Copy",
            command=self.sheetdisplay.copy,
            image=self.C.icons["ICON_COPY"],
            accelerator=menu_accel("C"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Cut",
            command=self.sheetdisplay.cut,
            image=self.C.icons["ICON_CUT"],
            accelerator=menu_accel("X"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Paste",
            command=self.sheetdisplay.paste,
            image=self.C.icons["ICON_PASTE"],
            accelerator=menu_accel("V"),
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Delete",
            command=self.sheetdisplay.delete,
            image=self.C.icons["ICON_DEL"],
            accelerator="Del",
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_separator()
        self.edit_menu.add_command(
            label="Copy Table as Tab-Separated CSV",
            command=self.clipboard_indent,
            image=self.C.icons["ICON_COPY"],
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Copy Table as Comma-Separated CSV",
            command=self.clipboard_comma,
            image=self.C.icons["ICON_COPY"],
            compound="left",
            **menu_kwargs,
        )
        self.edit_menu.add_command(
            label="Copy Table as JSON",
            command=self.clipboard_json,
            image=self.C.icons["ICON_COPY"],
            compound="left",
            **menu_kwargs,
        )

        self.view_menu = tk.Menu(self.menubar, tearoff=0, **menu_kwargs)
        self.menubar.add_cascade(label="View", menu=self.view_menu, **menu_kwargs)
        self.show_controls_var = tk.BooleanVar(value=True)
        self.view_menu.add_checkbutton(
            label="Show Controls", variable=self.show_controls_var, command=self.reconfigure_panels, **menu_kwargs
        )
        self.show_detail_var = tk.BooleanVar(value=False)
        self.view_menu.add_checkbutton(
            label="Show Detail Excluder", variable=self.show_detail_var, command=self.reconfigure_panels, **menu_kwargs
        )

        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.USER_HAS_QUIT = False
        self.wb_ = None
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=0)
        self.grid_columnconfigure(2, weight=0)
        self.grid_rowconfigure(0, weight=1)

        self.left_frame = tk.Frame(self, bg=themes[theme].top_left_bg)
        self.left_frame.grid_columnconfigure(0, weight=1)

        self.format_label = Label(self.left_frame, text="Data Format: ", font=EFB, theme=theme, anchor="w")
        self.format_label.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 0))
        self.format_dropdown = Ez_Dropdown(self.left_frame, font=EFB)
        self.format_dropdown["values"] = LEVEL_INDENT_FORMATS
        self.format_dropdown.current(0)
        self.format_dropdown.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 10))

        self.hier_label = Label(self.left_frame, text="Hierarchy: ", font=EFB, theme=theme, anchor="w")
        self.hier_label.grid(row=2, column=0, sticky="ew", padx=10, pady=(10, 0))
        self.hier_dropdown = Ez_Dropdown(self.left_frame, font=EFB)
        self.hier_dropdown["values"] = [self.C.headers[h].name for h in self.C.hiers]
        try:
            hier_current = self.C.hiers.index(self.C.pc)
        except ValueError:
            hier_current = 0
        self.hier_dropdown.current(hier_current)
        self.hier_dropdown.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 10))

        self.label_button = None
        next_row = 4
        if self.C.tv_label_col != self.C.ic:
            self.label_button = X_Checkbutton(
                self.left_frame,
                text="Use treeview label  ",
                style="x_button.Std.TButton",
                command=self.build_sheet,
                checked=False,
                compound="right",
            )
            self.label_button.grid(row=next_row, column=0, sticky="ew", padx=10, pady=(10, 5))
            next_row += 1

        self.build_button = Button(
            self.left_frame,
            text=" Build sheet ",
            style="EF.Std.TButton",
            command=self.build_sheet,
        )
        self.build_button.grid(row=next_row, column=0, pady=10, padx=10, sticky="ew")

        self.detail_frame = Frame(self, theme=theme)
        self.detail_frame.grid_propagate(0)
        self.detail_frame.grid_rowconfigure(1, weight=1)
        self.detail_frame.grid_columnconfigure(0, weight=1)
        self.detail_frame.grid_columnconfigure(1, weight=0)
        self.detail_label = Label(self.detail_frame, text="Include Details:", font=EFB, theme=theme)
        self.detail_label.grid(row=0, column=0, sticky="nsw", padx=10, pady=(10, 0))
        self.detail_label.update_idletasks()
        self.hide_detail_button = tk.Button(
            self.detail_frame,
            text="X",
            command=lambda: (self.show_detail_var.set(False), self.reconfigure_panels()),
            bg=themes[theme].top_left_bg,
            fg=themes[theme].table_fg,
            relief="flat",
        )
        self.hide_detail_button.grid(row=0, column=1, sticky="ne", padx=10, pady=(10, 0))
        self.hide_detail_button.update_idletasks()
        self.detail_col_selector = Fast_Selector(self.detail_frame, theme=theme)
        self.detail_col_selector.grid(row=1, column=0, columnspan=2, sticky="nswe", padx=10, pady=(10, 0))
        self.detail_catalog = [
            (i, hdr.name) for i, hdr in enumerate(self.C.headers) if hdr.type_ not in ("ID", "Parent")
        ]
        self.detail_shown = list(self.detail_catalog)
        self.detail_col_selector.load_cols([name for _, name in self.detail_shown])
        self.detail_col_selector.bind("<ButtonRelease-1>", self.build_sheet, add="+")

        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.extra_bindings("begin_edit_cell", self.begin_edit)
        self.sheetdisplay.extra_bindings("end_edit_cell", self.end_edit)
        self.sheetdisplay.grid(row=0, column=1, rowspan=8, sticky="nswe")

        self.status_bar = Status_Bar(self, text="", theme=theme)
        self.status_bar.grid(row=8, column=0, columnspan=2, sticky="nswe")
        self.bind("<Escape>", self.cancel)
        self.format_dropdown.bind("<<ComboboxSelected>>", self.build_sheet)
        self.hier_dropdown.bind("<<ComboboxSelected>>", self.build_sheet)

        show_toplevel_chores(self, width=1200, height=750, wait_window=False)
        self.build_sheet()
        self.reconfigure_panels()
        self.wait_window()

    def _label_col_to_hide(self):
        if self.label_button is not None and self.label_button.get_checked():
            return self.C.tv_label_col
        return None

    def _store_detail_off(self):
        selected = set(self.detail_col_selector.get_selected_rows())
        for row, (idx, _) in enumerate(self.detail_shown):
            if row in selected:
                self.detail_off.discard(idx)
            else:
                self.detail_off.add(idx)

    def _load_detail_selector(self):
        hide = self.hidden_detail_col
        self.detail_shown = [(idx, name) for idx, name in self.detail_catalog if idx != hide]
        self.detail_col_selector.load_cols([name for _, name in self.detail_shown])
        for row, (idx, _) in enumerate(self.detail_shown):
            if idx in self.detail_off:
                self.detail_col_selector.deselect(row=row)

    def _selected_details(self) -> tuple[list[int], list[str]]:
        selected = set(self.detail_col_selector.get_selected_rows())
        cols = []
        names = []
        for row, (idx, name) in enumerate(self.detail_shown):
            if row in selected:
                cols.append(idx)
                names.append(name)
        return cols, names

    def reconfigure_panels(self):
        self.left_frame.grid_remove()
        self.detail_frame.grid_remove()
        current_col = 0
        if self.show_controls_var.get():
            self.left_frame.grid(row=0, column=current_col, rowspan=8, sticky="nsw")
            current_col += 1
        if self.show_detail_var.get():
            self.detail_frame.grid(row=0, column=current_col, rowspan=8, sticky="ns")
            current_col += 1
        sheet_col = current_col
        self.sheetdisplay.grid_configure(column=sheet_col)
        current_col += 1
        for c in range(3):
            self.grid_columnconfigure(c, weight=0)
        self.grid_columnconfigure(sheet_col, weight=1)
        self.status_bar.grid_configure(column=0, columnspan=current_col)
        if self.show_detail_var.get():
            width = self.detail_label.winfo_reqwidth() + self.hide_detail_button.winfo_reqwidth() + 70
            self.detail_frame.config(width=width)
            self.detail_col_selector.update_display()

    def end_edit(self, event=None):
        self.bind("<Escape>", self.cancel)

    def begin_edit(self, event=None):
        self.unbind("<Escape>")
        return event.value

    def start_work(self, msg=""):
        self.status_bar.change_text(msg)
        self.disable_widgets()

    def stop_work(self, msg=""):
        self.status_bar.change_text(msg)
        self.enable_widgets()

    def enable_widgets(self):
        for i in range(self.menubar.index("end") + 1):
            self.menubar.entryconfig(i, state="normal")
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.extra_bindings("begin_edit_cell", self.begin_edit)
        self.sheetdisplay.extra_bindings("end_edit_cell", self.end_edit)
        self.sheetdisplay.basic_bindings(True)
        self.build_button.config(state="normal")
        self.format_dropdown.config(state="readonly")
        self.hier_dropdown.config(state="readonly")
        if self.label_button is not None:
            self.label_button.config(state="normal")

    def disable_widgets(self):
        for i in range(self.menubar.index("end") + 1):
            self.menubar.entryconfig(i, state="disabled")
        self.build_button.config(state="disabled")
        self.format_dropdown.config(state="disabled")
        self.hier_dropdown.config(state="disabled")
        if self.label_button is not None:
            self.label_button.config(state="disabled")
        self.sheetdisplay.disable_bindings()
        self.sheetdisplay.extra_bindings("begin_edit_cell", None)
        self.sheetdisplay.extra_bindings("end_edit_cell", None)
        self.sheetdisplay.basic_bindings(False)
        self.update()

    def try_to_close_wb(self):
        with suppress(Exception):
            self.wb_.close()
        with suppress(Exception):
            self.wb_ = None

    def USER_HAS_CLOSED_WINDOW(self, callback=None):
        self.USER_HAS_QUIT = True
        with suppress(Exception):
            self.try_to_close_wb()
        self.destroy()

    def _json_payload(self) -> dict:
        rows = self.sheetdisplay.get_sheet_data()
        if self.has_header and rows:
            return full_sheet_to_dict(
                rows[0],
                rows[1:],
                include_headers=True,
                format_=self.C.json_format,
            )
        return {"records": rows}

    def clipboard_json(self):
        self.start_work("Copying to clipboard...")
        to_clipboard(self.C.C, json.dumps(self._json_payload(), indent=4))
        self.stop_work("Sheet successfully copied to clipboard as json!")

    def clipboard_indent(self):
        self.start_work("Copying to clipboard...")
        s, writer = str_io_csv_writer(dialect=csv.excel_tab)
        writer.writerows(self.sheetdisplay.get_sheet_data())
        to_clipboard(self.C.C, s.getvalue().rstrip())
        self.stop_work("Sheet successfully copied to clipboard (tab separated)!")

    def clipboard_comma(self):
        self.start_work("Copying to clipboard...")
        s, writer = str_io_csv_writer(dialect=csv.excel)
        writer.writerows(self.sheetdisplay.get_sheet_data())
        to_clipboard(self.C.C, s.getvalue().rstrip())
        self.stop_work("Sheet successfully copied to clipboard (comma separated)!")

    def build_sheet(self, event=None):
        hide = self._label_col_to_hide()
        if hide != self.hidden_detail_col:
            self._store_detail_off()
            self.hidden_detail_col = hide
            self._load_detail_selector()
        fmt = self.format_dropdown.current() + 5
        h = self.C.hiers[self.hier_dropdown.current()]
        cols, names = self._selected_details()
        self.has_header = fmt == 7
        self.sheetdisplay.deselect("all")
        rows = TreeBuilder().build_level_indent(
            sheet=self.C.sheet.MT.data,
            nodes=self.C.nodes,
            ic=int(self.C.ic),
            h=int(h),
            detail_cols=cols,
            detail_names=names,
            fmt=fmt,
            name_col=int(self.C.tv_label_col if hide is not None else self.C.ic),
            auto_sort=bool(self.C.auto_sort_nodes_bool),
            top_iids=list(self.C.topnodes_order.get(h, ())),
        )
        self.sheetdisplay.set_sheet_data(data=rows, verify=False)
        n_items = len(rows) - (1 if self.has_header and rows else 0)
        hier_name = self.C.headers[h].name
        msg = f"{LEVEL_INDENT_FORMATS[fmt - 5]}. {hier_name}. {n_items} items"
        if fmt == 5:
            msg += f". One detail column: {names[0]}" if names else ". No detail column"
        self.status_bar.change_text(msg)

    def save_as(self):
        previous = self.status_bar.text
        self.start_work("Opened save dialog")
        newfile = filedialog.asksaveasfilename(
            parent=self,
            title="Save as",
            filetypes=[("Excel file", ".xlsx"), ("JSON File", ".json"), ("CSV File", ".csv"), ("TSV File", ".tsv")],
            defaultextension=".xlsx",
            confirmoverwrite=True,
        )
        if not newfile:
            self.stop_work(previous)
            return
        newfile = os.path.normpath(newfile)
        if not newfile.lower().endswith((".csv", ".xlsx", ".json", ".tsv")):
            self.stop_work("Can only save .json/.csv/.xlsx file types")
            return
        self.status_bar.change_text("Saving...")
        try:
            if newfile.lower().endswith(".xlsx"):
                self.wb_ = Workbook(write_only=True)
                ws = self.wb_.create_sheet(title="Sheet1")
                ws.freeze_panes = "A2" if self.has_header else None
                for row in self.sheetdisplay.get_sheet_data():
                    ws.append(row)
                self.wb_.save(newfile)
                self.try_to_close_wb()
            elif newfile.lower().endswith(".json"):
                with open(newfile, "w", newline="") as fh:
                    fh.write(json.dumps(self._json_payload(), indent=4))
            elif newfile.lower().endswith((".tsv", ".csv")):
                with open(newfile, "w", newline="", encoding="utf-8") as fh:
                    writer = csv.writer(
                        fh,
                        dialect=csv.excel_tab if newfile.lower().endswith(".tsv") else csv.excel,
                        lineterminator="\n",
                    )
                    writer.writerows(self.sheetdisplay.get_sheet_data())
        except Exception as error_msg:
            self.try_to_close_wb()
            self.stop_work(f"Error saving file: {error_msg}")
            return
        self.stop_work("Success! Level-indent sheet saved")

    def cancel(self, event=None):
        self.USER_HAS_CLOSED_WINDOW()


class Post_Import_Changes_Popup(tk.Toplevel):
    def __init__(self, C, changes, successful, width=800, height=800, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Imported Changes", resizable=True)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            header_font=sheet_header_font,
            outline_thickness=0,
            auto_resize_row_index=True,
        )
        self.sheetdisplay.enable_bindings(
            "single",
            "copy",
            "drag_select",
            "column_width_resize",
            "double_click_column_resize",
            "row_height_resize",
            "double_click_row_resize",
            "row_width_resize",
            "row_select",
            "arrowkeys",
            "ctrl_select",
            "find",
        )
        self.sheetdisplay.headers(newheaders=changelog_header)
        self.sheetdisplay.row_index(0)
        self.sheetdisplay.data_reference(newdataref=changes, reset_col_positions=True, reset_row_positions=True)
        self.sheetdisplay.hide_columns(0)
        for i, b in enumerate(successful):
            if b is None:
                continue
            self.sheetdisplay.highlight(
                self.sheetdisplay.span(i, index=True),
                bg="#40bd59" if b else "#db7463",
                fg="black",
            )
        self.sheetdisplay.grid(row=0, column=0, sticky="nswe")
        unnecessary = sum(b is None for b in successful)
        done = sum(1 for b in successful if b)
        status = f"Successful changes: {done}/{len(successful)}"
        if unnecessary:
            status += f" | Unnecessary: {unnecessary}"
        self.status_bar = Status_Bar(
            self,
            text=status,
            theme=theme,
        )
        self.status_bar.grid(row=1, column=0, sticky="nswe")
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width, height)

    def cancel(self, event=None):
        self.destroy()


class Changelog_Popup(tk.Toplevel):
    def __init__(self, C, width=800, height=800, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Changelog", resizable=True)
        self.USER_HAS_QUIT = False
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.wb_ = None
        self._rows = self.C.changelog.display_rows()
        n_actions = len(self.C.changelog)
        n_rows = len(self._rows)
        self.total_changes = f"Total changes: {n_actions} ({n_rows} rows) | "
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            headers=changelog_header,
            row_index=0,
            startup_select=(n_rows - 1, n_rows, "rows") if n_rows else (0, 0, "rows"),
            data=self._rows,
            row_index_align="w",
            header_font=sheet_header_font,
            outline_thickness=0,
            auto_resize_row_index=True,
            default_column_width=200,
        )
        self.sheetdisplay.column_width(0, width=1)
        self.enable_bindings()
        self.red_bg = "#db7463"
        self.green_bg = "#40bd59"
        self.red_fg = "black"
        self.green_fg = "black"
        self.sheetdisplay.highlight_columns(columns=3, bg=self.red_bg, fg=self.red_fg)
        self.sheetdisplay.highlight_columns(columns=4, bg=self.green_bg, fg=self.green_fg)
        self.sheetdisplay.grid(row=1, column=0, sticky="nswe")
        self.status_bar = Status_Bar(self, text=self.total_changes, theme=theme)
        self.status_bar.grid(row=2, column=0, sticky="nswe")

        self.buttonframe = Frame(self, theme=theme)
        self.buttonframe.grid(row=3, column=0, sticky="nswe")
        self.done_button = Button(self.buttonframe, text="Done", style="EF.Std.TButton", command=self.cancel)
        self.done_button.pack(side="right", fill="x", padx=20, pady=20)
        self.save_text_button = Button(
            self.buttonframe, text="Export all", style="EF.Std.TButton", command=self.save_as
        )
        self.save_text_button.pack(side="right", fill="x", padx=20, pady=20)

        self.export_selected_button = Button(
            self.buttonframe, text="Export selected as", style="EF.Std.TButton", command=self.save_selected_as
        )
        self.export_selected_button.pack(side="right", fill="x", padx=20, pady=20)

        self.prune_button = Button(
            self.buttonframe, text="Prune up to selected", style="EF.Std.TButton", command=self.prune
        )
        self.prune_button.pack(side="right", fill="x", padx=20, pady=20)

        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width, height)

    def prune(self, event=None):
        selectedrows = self.sheetdisplay.get_selected_rows(get_cells_as_rows=True, return_tuple=True)
        if not selectedrows:
            return
        num = len(selectedrows)
        self.start_work(f"Pruning {num} changes...")
        up_to_row = min(selectedrows)
        up_to = self.C.changelog.action_index(up_to_row)
        self.C.snapshot_prune_changelog(up_to)
        self.C.changelog.prune_through(up_to)
        self._rows = self.C.changelog.display_rows()
        self.sheetdisplay.headers(newheaders=changelog_header)
        self.sheetdisplay.row_index(newindex=0)
        self.sheetdisplay.data_reference(
            newdataref=self._rows, reset_col_positions=False, reset_row_positions=True, redraw=False
        )
        n_actions = len(self.C.changelog)
        n_rows = len(self._rows)
        self.total_changes = f"Total changes: {n_actions} ({n_rows} rows) | "
        self.status_bar.config(text=self.total_changes)
        self.C.C.status_bar.change_text(self.C.get_tree_editor_status_bar_text())
        self.sheetdisplay.refresh()
        self.stop_work(f"Success! Pruned {up_to + 1} changes")

    def start_work(self, msg=""):
        self.status_bar.change_text(self.total_changes + msg)
        self.disable_widgets()

    def stop_work(self, msg=""):
        self.status_bar.change_text(self.total_changes + msg)
        self.enable_widgets()

    def enable_bindings(self):
        self.sheetdisplay.enable_bindings(
            "single",
            "copy",
            "right_click_popup_menu",
            "drag_select",
            "select_all",
            "row_width_resize",
            "column_width_resize",
            "double_click_column_resize",
            "row_height_resize",
            "double_click_row_resize",
            "row_select",
            "column_select",
            "arrowkeys",
            "find",
        )

    def enable_widgets(self):
        self.enable_bindings()
        self.save_text_button.config(state="normal")

    def disable_widgets(self):
        self.sheetdisplay.disable_bindings()
        self.save_text_button.config(state="disabled")
        self.update()

    def try_to_close_wb(self):
        with suppress(Exception):
            self.wb_.close()
        with suppress(Exception):
            self.wb_ = None

    def USER_HAS_CLOSED_WINDOW(self, callback=None):
        self.USER_HAS_QUIT = True
        self.try_to_close_wb()
        self.destroy()

    def save_as(self):
        self.start_work("Opened save dialog")
        newfile = filedialog.asksaveasfilename(
            parent=self,
            title="Save as",
            filetypes=[("CSV File", ".csv"), ("TSV File", ".tsv"), ("Excel file", ".xlsx"), ("JSON File", ".json")],
            defaultextension=".csv",
            confirmoverwrite=True,
        )
        if not newfile:
            self.stop_work()
            return
        newfile = os.path.normpath(newfile)
        if not newfile.lower().endswith((".csv", ".xlsx", ".json", ".tsv")):
            self.stop_work("Can only save .csv/.xlsx/.json file types")
            return
        self.status_bar.change_text(f"{self.total_changes}Saving...")
        rows = self.C.changelog.rows()
        try:
            if newfile.lower().endswith(".xlsx"):
                self.wb_ = Workbook(write_only=True)
                ws = self.wb_.create_sheet(title="Changelog")
                ws.append(xlsx_changelog_header(ws))
                for row in rows:
                    ws.append(e if e else None for e in row)
                self.wb_.save(newfile)
                self.try_to_close_wb()
            elif newfile.lower().endswith((".csv", ".tsv")):
                with open(newfile, "w", newline="", encoding="utf-8") as fh:
                    writer = csv.writer(
                        fh,
                        dialect=csv.excel_tab if newfile.lower().endswith(".tsv") else csv.excel,
                        lineterminator="\n",
                    )
                    writer.writerow(changelog_header)
                    writer.writerows(rows)
            elif newfile.lower().endswith(".json"):
                with open(newfile, "w", newline="") as fh:
                    fh.write(
                        json.dumps(
                            full_sheet_to_dict(
                                changelog_header,
                                rows,
                                include_headers=True,
                                format_=self.C.json_format,
                            ),
                            indent=4,
                        )
                    )
        except Exception as error_msg:
            self.try_to_close_wb()
            self.stop_work(f"Error saving file: {error_msg}")
            return
        self.stop_work("Success! Changelog saved")

    def save_selected_as(self):
        selectedrows = self.sheetdisplay.get_selected_rows(get_cells_as_rows=True, return_tuple=True)
        if not selectedrows:
            return
        self.start_work("Opened save dialog")
        newfile = filedialog.asksaveasfilename(
            parent=self,
            title="Save as",
            filetypes=[("CSV File", ".csv"), ("TSV File", ".tsv"), ("Excel file", ".xlsx"), ("JSON File", ".json")],
            defaultextension=".csv",
            confirmoverwrite=True,
        )
        if not newfile:
            self.stop_work()
            return
        newfile = os.path.normpath(newfile)
        if not newfile.lower().endswith((".csv", ".xlsx", ".json", ".tsv")):
            self.stop_work("Can only save .csv/.xlsx/.json file types")
            return
        from_row = min(selectedrows)
        to_row = max(selectedrows) + 1
        rows = [tuple(r) for r in self._rows[from_row:to_row]]
        self.status_bar.change_text(f"{self.total_changes}Saving...")
        try:
            if newfile.lower().endswith(".xlsx"):
                self.wb_ = Workbook(write_only=True)
                ws = self.wb_.create_sheet(title="Changelog")
                ws.append(xlsx_changelog_header(ws))
                for row in rows:
                    ws.append(e if e else None for e in row)
                self.wb_.save(newfile)
                self.try_to_close_wb()
            elif newfile.lower().endswith((".csv", ".tsv")):
                with open(newfile, "w", newline="", encoding="utf-8") as fh:
                    writer = csv.writer(
                        fh,
                        dialect=csv.excel_tab if newfile.lower().endswith(".tsv") else csv.excel,
                        lineterminator="\n",
                    )
                    writer.writerow(changelog_header)
                    writer.writerows(rows)
            elif newfile.lower().endswith(".json"):
                with open(newfile, "w", newline="") as fh:
                    fh.write(
                        json.dumps(
                            full_sheet_to_dict(
                                changelog_header,
                                rows,
                                include_headers=True,
                                format_=self.C.json_format,
                            ),
                            indent=4,
                        )
                    )
        except Exception as error_msg:
            self.try_to_close_wb()
            self.stop_work(f"Error saving file: {error_msg}")
            return
        self.stop_work("Success! Changelog saved")

    def cancel(self, event=None):
        self.USER_HAS_CLOSED_WINDOW()


class Compare_Report_Popup(tk.Toplevel):
    def __init__(self, C, width=800, height=800, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Comparison Report", resizable=True)
        self.USER_HAS_QUIT = False
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.wb_ = None
        self.sheet1name = self.C.sheetname_1
        self.sheet2name = self.C.sheetname_2
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.sheetdisplay1 = Sheet(
            self,
            theme=theme,
            header_font=sheet_header_font,
            default_row_index=None,
            outline_thickness=1,
            default_column_width=250,
            display_selected_fg_over_highlights=True,
            treeview=True,
        )
        self.sheetdisplay1.insert(text="", values=[self.C.report_header])
        self.sheetdisplay1.column_width(0, "text")
        for header_row, rows in self.C.report.items():
            row = len(self.sheetdisplay1.data)
            self.sheetdisplay1.insert(iid=header_row, text="Result", values=[header_row])
            self.sheetdisplay1.highlight(
                self.sheetdisplay1.span((row, 0)),
                bg="#648748",
                fg="white",
            )
            row = len(self.sheetdisplay1.data)
            self.sheetdisplay1.bulk_insert(data=rows, parent=header_row)
            if len(rows[0]) > 1:
                self.sheetdisplay1.highlight(
                    row,
                    bg="#0078d7",
                    fg="white",
                )
        self.sheetdisplay1.grid(row=1, column=0, sticky="nswe")
        self.buttonframe = Frame(self, theme=theme)
        self.buttonframe.grid(row=3, column=0, sticky="nswe")
        self.cancel_button = Button(self.buttonframe, text="Done", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.pack(side="right", padx=(20, 100), pady=20)
        self.save_text_button = Button(
            self.buttonframe,
            text="Save Report",
            style="EF.Std.TButton",
            command=self.save_report,
        )
        self.save_text_button.pack(side="right", padx=(50, 30), pady=20)
        self.enable_widgets()
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width, height)

    def start_work(self, msg=""):
        if msg:
            self.C.C.status_bar.change_text(msg)
        self.disable_widgets()

    def stop_work(self, msg=""):
        if msg:
            self.C.C.status_bar.change_text(msg)
        self.enable_widgets()

    def enable_widgets(self):
        self.sheetdisplay1.enable_bindings(
            "single",
            "copy",
            "rc_popup_menu",
            "select_all",
            "drag_select",
            "column_width_resize",
            "double_click_column_resize",
            "row_height_resize",
            "double_click_row_resize",
            "row_select",
            "column_select",
            "arrowkeys",
            "ctrl_select",
            "find",
        )
        self.save_text_button.config(state="normal")

    def disable_widgets(self):
        self.sheetdisplay1.disable_bindings()
        self.save_text_button.config(state="disabled")
        self.update()

    def try_to_close_wb(self):
        with suppress(Exception):
            self.wb_.close()
        with suppress(Exception):
            self.wb_ = None

    def USER_HAS_CLOSED_WINDOW(self, callback=None):
        self.USER_HAS_QUIT = True
        self.try_to_close_wb()
        self.destroy()

    def save_report(self):
        self.start_work("Opened save dialog")
        newfile = filedialog.asksaveasfilename(
            parent=self,
            title="Save as",
            filetypes=[("Excel file", ".xlsx")],
            defaultextension=".xlsx",
            confirmoverwrite=True,
        )
        if not newfile:
            self.stop_work()
            return
        newfile = os.path.normpath(newfile)
        if not newfile.lower().endswith(".xlsx"):
            self.stop_work("Can only save .xlsx file type")
            return
        white_font = Font(color="00FFFFFF")
        try:
            if newfile.lower().endswith(".xlsx"):
                self.wb_ = Workbook(write_only=True)
                ws = self.wb_.create_sheet(title="Report")
                row_ctr = 3
                for rows in self.C.report.values():
                    ws.row_dimensions.group(
                        row_ctr,
                        row_ctr + len(rows) - 1,
                        outline_level=1,
                        hidden=True,
                    )
                    row_ctr += 1 + len(rows)
                ws.append([self.C.report_header])
                for header_row, rows in self.C.report.items():
                    cell = WriteOnlyCell(ws, value=header_row)
                    cell.fill = green_fill
                    cell.font = white_font
                    ws.append([cell])
                    if len(rows[0]) > 1:
                        row = []
                        for val in rows[0]:
                            cell = WriteOnlyCell(ws, value=val)
                            cell.fill = blue_fill
                            cell.font = white_font
                            row.append(cell)
                        ws.append(row)
                        for row in islice(rows, 1, None):
                            ws.append(e if e != "" else None for e in row)
                    else:
                        for row in rows:
                            ws.append(e if e != "" else None for e in row)
                self.wb_.save(newfile)
                self.try_to_close_wb()
        except Exception as error_msg:
            self.try_to_close_wb()
            self.stop_work(f"Error saving file: {error_msg}")
            return
        self.stop_work("Success! Report saved")

    def cancel(self, event=None):
        self.USER_HAS_CLOSED_WINDOW()


class Edit_Conditional_Formatting_Popup(tk.Toplevel):
    def __init__(self, C, column, width=800, height=800, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.window_destroyed = False
        self.C = new_toplevel_chores(self, C, f"{app_title} - {C.headers[column].name} conditional formatting")
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.column = column
        self.displayed_colors_dct = {
            "Yellow": "yellow",
            "Red, normal": "firebrick1",
            "Brown": "#734021",
            "Orange": "orange",
            "Green, bright": "lawn green",
            "Green, dark": "forest green",
            "Red, bright": "red",
            "Turquoise": "turquoise",
            "Purple": "DarkOrchid1",
            "Pink": "orchid1",
            "Red, soft": "salmon1",
            "Blue, bright": "cyan",
            "Scale 1 (green)": "#509f56",
            "Scale 2": "#64a85b",
            "Scale 3": "#78b160",
            "Scale 4": "#8cba66",
            "Scale 5": "#a0c36c",
            "Scale 6": "#b4cc71",
            "Scale 7": "#c8d576",
            "Scale 8": "#dcde7c",
            "Scale 9": "#f0e782",
            "Scale 10 (yellow)": "#ffec87",
            "Scale 11": "#ffe182",
            "Scale 12": "#ffdc7d",
            "Scale 13": "#ffd77b",
            "Scale 14": "#ffc873",
            "Scale 15": "#ffb469",
            "Scale 16": "#fea05f",
            "Scale 17": "#fc8c55",
            "Scale 18": "#fb784b",
            "Scale 19": "#fa6441",
            "Scale 20 (red)": "#f85037",
        }
        self.internal_colors = {v: k for k, v in self.displayed_colors_dct.items()}

        self.formatting_view = Sheet(
            self,
            theme=theme,
            align="center",
            header_align="center",
            row_index_align="center",
            header_font=sheet_header_font,
            auto_resize_row_index=True,
            auto_resize_columns=200,
        )

        self.formatting_view.dropdown("B", values=[""] + list(self.displayed_colors_dct), state="readonly")

        self.formatting_view.headers(["If cell is:", "Make color:"])

        if len(self.C.headers[self.column].formatting) < 35:
            self.C.headers[self.column].formatting.extend(
                [["", ""] for _ in range(35 - len(self.C.headers[self.column].formatting))]
            )
        self.formatting_view.grid(row=0, column=0, sticky="nswe")
        self.redo_formatting_view()
        self.enable_formatting_view()
        self.bind("<Escape>", self.USER_HAS_CLOSED_WINDOW)
        show_toplevel_chores(self, width, height)

    def enable_formatting_view(self):
        self.formatting_view.basic_bindings(True)
        self.formatting_view.enable_bindings(
            "single",
            "row_drag_and_drop",
            "edit_cell",
            "drag_select",
            "delete",
            "rc_menu",
            "rc_select",
            "column_width_resize",
            "double_click_column_resize",
            "row_select",
            "column_select",
            "ctrl_select",
            "arrowkeys",
            "find",
        )
        self.formatting_view.extra_bindings("delete", self.formatting_view_delete)
        self.formatting_view.extra_bindings("edit_cell", self.formatting_view_edit)
        self.formatting_view.extra_bindings("row_index_drag_drop", self.formatting_view_drag)

    def disable_formatting_view(self):
        self.formatting_view.unbind("<Double-Button-1>")
        self.formatting_view.unbind("<Delete>")
        self.formatting_view.basic_bindings(False)
        self.formatting_view.disable_bindings()
        self.formatting_view.extra_bindings()

    def refresh_formatting_view(self):
        boxes = self.formatting_view.boxes
        self.redo_formatting_view()
        self.formatting_view.boxes = boxes
        self.enable_formatting_view()

    def formatting_view_delete(self, event):
        for cell in event.cells.table:
            if cell[1] == 0:
                self.C.headers[self.column].formatting[cell[0]] = (
                    "",
                    self.C.headers[self.column].formatting[cell[0]][1],
                )
            else:
                self.C.headers[self.column].formatting[cell[0]] = (
                    self.C.headers[self.column].formatting[cell[0]][0],
                    "",
                )
        self.refresh_formatting_view()

    def formatting_view_drag(self, event_data):
        self.C.headers[self.column].formatting = move_elements_by_mapping(
            self.C.headers[self.column].formatting,
            self.formatting_view.full_move_rows_idxs(event_data["moved"]["rows"]["data"]),
        )
        self.redo_formatting_view()

    def formatting_view_edit(self, event):
        self.disable_formatting_view()
        column = event.column
        if column == 0:
            self.C.headers[self.column].formatting[event.row] = (
                event.value or "",
                self.C.headers[self.column].formatting[event.row][1],
            )
            self.refresh_formatting_view()

        elif column == 1:
            self.C.headers[self.column].formatting[event.row] = (
                self.C.headers[self.column].formatting[event.row][0],
                self.displayed_colors_dct[event.value] if event.value else "",
            )
            self.refresh_formatting_view()

    def redo_formatting_view(self):
        self.formatting_view.deselect("all")
        self.formatting_view.dehighlight_cells(all_=True, redraw=False)
        self.formatting_view.dehighlight_cells(canvas="row_index", all_=True, redraw=False)
        cws = self.formatting_view.get_column_widths(canvas_positions=True)
        self.formatting_view.data = [["", ""] for _ in range(35)]
        for rn, (cond, color) in enumerate(self.C.headers[self.column].formatting):
            self.formatting_view.set_cell_data(rn, 0, cond)
            if color:
                self.formatting_view.set_cell_data(rn, 1, self.internal_colors[color])
                self.formatting_view.highlight_cells(row=rn, column=1, bg=color, fg="black")
        self.formatting_view.set_column_widths(column_widths=cws, canvas_positions=True)
        self.formatting_view.refresh()

    def USER_HAS_CLOSED_WINDOW(self, event=None):
        self.window_destroyed = True
        with suppress(Exception):
            self.destroy()


def _limit_sheet_columns(rows, n_cols):
    return [r + list(repeat("", n_cols - len(r))) if len(r) < n_cols else r[:n_cols] for r in rows]


class Sheet_File_Load_Mixin:
    load_column_limit = 2

    def get_clipboard_data(self, event=None):
        self.start_work("Loading...")
        self.reset()
        try:
            temp_data = self.C.clipboard_get()
        except Exception as error_msg:
            self.stop_work(f"Error: Error getting data from clipboard: {error_msg}")
            return
        try:
            self.status_bar.change_text("Loading...")
            j = clipboard_json_loads(temp_data)
            if j is not None:
                self.C.new_sheet = json_to_sheet(j)
            else:
                self.C.new_sheet = csv_str_x_data(temp_data)
        except Exception as error_msg:
            self.stop_work(f"Error: Error transforming clipboard data: {error_msg}")
            return
        if not self.C.new_sheet:
            self.stop_work("Error: No data found on clipboard")
            return
        self.sheetdisplay.deselect()
        self.C.new_sheet = _limit_sheet_columns(self.C.new_sheet, self.load_column_limit)
        self.sheetdisplay.data_reference(
            newdataref=self.C.new_sheet,
            reset_col_positions=False,
        )
        self.sheet_opened = "n/a"
        self.C.new_sheet = []
        self.stop_work("Data successfully loaded from clipboard")

    def try_to_close_wb(self):
        with suppress(Exception):
            self.wb_.close()
        with suppress(Exception):
            self.wb_ = None

    def USER_HAS_CLOSED_WINDOW(self, callback=None):
        self.C.new_sheet = []
        self.try_to_close_wb()
        self.destroy()

    def open_file(self):
        self.start_work("Loading...   ")
        self.reset()
        filepath = filedialog.askopenfilename(parent=self, title="Select file")
        if not filepath:
            self.stop_work("Select a file")
            return
        try:
            filepath = os.path.normpath(filepath)
        except Exception:
            self.stop_work("Error: filepath invalid")
            return
        if not filepath.lower().endswith((".json", ".xlsx", ".xlsm", ".csv", ".tsv")):
            self.stop_work("Error: select json/excel/csv   ")
            return
        check = os.path.isfile(filepath)
        if not check:
            self.stop_work("Error: filepath invalid")
            return
        try:
            self.status_bar.change_text("Loading...")
            if filepath.lower().endswith((".csv", ".tsv")):
                with open(filepath, "r") as fh:
                    temp_data = fh.read()
                self.C.new_sheet = _limit_sheet_columns(csv_str_x_data(temp_data), self.load_column_limit)

            elif filepath.lower().endswith(".json"):
                j = get_json_from_file(filepath)
                json_format = get_json_format(j)
                if not json_format:
                    self.C.new_sheet = []
                    self.stop_work("Error opening file, could not find data of correct format")
                    return
                self.C.new_sheet = json_to_sheet(
                    j,
                    format_=json_format[0],
                    key=json_format[1],
                    get_format=False,
                    return_rowlen=False,
                )
                if not self.C.new_sheet:
                    self.stop_work("Error: File contained no data")
                    self.select_sheet_button.config(state="disabled")
                    return
                self.C.new_sheet = _limit_sheet_columns(self.C.new_sheet, self.load_column_limit)

            elif filepath.lower().endswith((".xlsx", ".xlsm")):
                in_mem = bytes_io_wb(filepath)
                self.wb_ = load_workbook(in_mem, read_only=True, data_only=True)
                wbsheets = self.wb_.sheetnames
                if not wbsheets:
                    self.stop_work("Error: File/sheet contained no data")
                    return
                self.sheet_dropdown["values"] = wbsheets
                self.sheet_dropdown.set_my_value(wbsheets[0])
                self.open_file_display.set_my_value(filepath)
                self.select_sheet_button.config(state="normal")
                self.select_sheet()
                self.stop_work(
                    f"Opened {os.path.basename(self.open_file_display.get_my_value())}, {self.sheet_opened} loaded"
                )
                return

        except Exception as error_msg:
            self.try_to_close_wb()
            self.C.new_sheet = []
            self.stop_work(f"Error: {error_msg}")
            return
        if not self.C.new_sheet and not filepath.lower().endswith((".xlsx", ".xlsm")):
            self.C.new_sheet = []
            self.stop_work("Error: File/sheet contained no data")
            return
        if self.C.new_sheet:
            self.sheetdisplay.data_reference(
                newdataref=self.C.new_sheet,
                reset_col_positions=False,
            )
        self.open_file_display.set_my_value(filepath)
        self.C.new_sheet = []
        self.stop_work(f"Opened {os.path.basename(self.open_file_display.get_my_value())}")

    def select_sheet(self, event=None):
        if getattr(self, "wb_", None) is None:
            self.stop_work("Select a file")
            return
        self.start_work("Loading...")
        self.sheet_opened = self.sheet_dropdown.get_my_value()
        if not self.sheet_opened:
            self.stop_work("Select a sheet to open")
            return
        try:
            ws = self.wb_[self.sheet_opened]
            ws.reset_dimensions()
            self.C.new_sheet = ws_x_data(ws)
        except Exception as error_msg:
            self.C.new_sheet = []
            self.stop_work(f"Error: {error_msg}")
            return
        if not self.C.new_sheet:
            self.stop_work("Error: File/sheet contained no data")
            return
        self.C.new_sheet = _limit_sheet_columns(self.C.new_sheet, self.load_column_limit)
        self.sheetdisplay.data_reference(
            newdataref=self.C.new_sheet,
            reset_col_positions=False,
            redraw=True,
        )
        self.C.new_sheet = []
        self.stop_work(f"Loaded sheet: {self.sheet_opened}")
        self.focus_set()

    def start_work(self, msg=""):
        if msg is not None:
            self.status_bar.change_text(msg)
        self.C.start_work(self.C.get_tree_editor_status_bar_text())

    def stop_work(self, msg=""):
        if msg is not None:
            self.status_bar.change_text(msg)
        self.C.stop_work(self.C.get_tree_editor_status_bar_text())

    def reset(self):
        self.try_to_close_wb()
        self.C.new_sheet = []
        self.open_file_display.set_my_value("")
        self.sheet_dropdown["values"] = []
        self.sheet_dropdown.set("")
        self.select_sheet_button.config(state="disabled")

    def cancel(self, event=None):
        self.USER_HAS_CLOSED_WINDOW()


def rows_in_hierarchy(nodes, rns, hier: int) -> set[int]:
    rows = set()
    for iid, node in nodes.items():
        ps = node.ps
        if hier in ps and ps[hier] is not None and iid in rns:
            rows.add(rns[iid])
    return rows


def apply_replace_mapping(
    sheet,
    mapping,
    rows: set[int] | None,
    cols: set[int] | None = None,
) -> None:
    # rows is None for every row. cols is None for every column.
    # An empty set changes nothing.
    # The per-cell check is removed when the replace finishes.
    if (rows is not None and not rows) or (cols is not None and not cols):
        return
    previous = sheet.MT.edit_validation_func
    if rows is None and cols is None:
        sheet.replace_all(mapping, within=False)
        return

    def keep(event):
        if rows is not None and event.row not in rows:
            return None
        if cols is not None and event.column not in cols:
            return None
        if previous is not None:
            return previous(event)
        return event.value

    sheet.MT.edit_validation_func = keep
    try:
        sheet.replace_all(mapping, within=False)
    finally:
        sheet.MT.edit_validation_func = previous


class Replace_Popup(Sheet_File_Load_Mixin, tk.Toplevel):
    load_column_limit = 2

    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, "Replace using mapping")
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.theme = theme

        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self.status_bar = Readonly_Entry_With_Scrollbar(self, theme=theme, use_status_fg=True)
        self.status_bar.change_text(text="Find & replace all in the whole sheet, case insensitive")
        self.status_bar.my_entry.config(relief="flat", font=("Calibri", std_font_size))
        self.status_bar.grid(row=4, column=0, columnspan=2, sticky="we")

        self.open_file_display = Readonly_Entry_With_Scrollbar(self, font=EF, theme=theme)
        self.open_file_display.grid(row=0, column=0, padx=(10, 10), pady=(10, 5), sticky="nswe")
        self.open_file_button = Button(
            self,
            text="⯇ Open file",
            style="wx_button.Std.TButton",
            command=self.open_file,
        )
        self.open_file_button.grid(row=0, column=1, padx=10, pady=10, sticky="nswe")
        self.sheet_dropdown = Ez_Dropdown(self, font=EF)
        self.sheet_dropdown.bind("<<ComboboxSelected>>", self.select_sheet)
        self.sheet_dropdown.grid(row=1, column=0, padx=10, pady=10, sticky="nswe")
        self.select_sheet_button = Button(
            self,
            text="⯇ Load sheet",
            style="wx_button.Std.TButton",
            state="disabled",
            command=self.select_sheet,
        )
        self.select_sheet_button.grid(row=1, column=1, padx=10, pady=10, sticky="nswe")

        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            headers=["Find (case in-sensitive)", "Replace With"],
            # font=self.C.tree.font(),
            header_font=sheet_header_font,  # self.C.tree.header_font()
            paste_can_expand_y=True,
            paste_insert_column_limit=2,
            data=[["", ""] for r in range(20)],
        )
        self.sheetdisplay.set_all_column_widths()
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.disable_bindings("rc_delete_column", "rc_insert_column")
        self.sheetdisplay.grid(row=2, column=0, sticky="ns")

        self.options_frame = Frame(self, theme=theme)
        self.options_frame.grid(row=2, column=1, sticky="nswe")
        self.options_frame.grid_columnconfigure(0, weight=1)

        self.clipboard_button = Button(
            self.options_frame,
            text=" Get data from clipboard ",
            style="wx_button.Std.TButton",
            state="normal",
            command=self.get_clipboard_data,
        )
        self.clipboard_button.grid(row=0, column=0, padx=10, pady=(10, 20), sticky="nswe")

        self.hier_label = Label(
            self.options_frame,
            text="Replace in",
            font=EFB,
            theme=theme,
            anchor="w",
        )
        self.hier_label.grid(row=1, column=0, padx=10, pady=(0, 5), sticky="we")
        self.hier_dropdown = Ez_Dropdown(self.options_frame, font=EF)
        # Rename IDs sits under All hierarchies so it is visible when the
        # list opens. The stored label cannot match "All hierarchies" or a
        # hierarchy name: ttk reports current() as the first value with that text.
        self._rename_label = self._rename_item_label()
        self._rename_ui = False
        self._column_list_settle = None
        self.hier_dropdown["values"] = [
            "All hierarchies",
            self._rename_label,
            *[self.C.headers[h].name for h in self.C.hiers],
        ]
        self.hier_dropdown.current(0)
        self.hier_dropdown.bind("<<ComboboxSelected>>", self._show_scope)
        self.hier_dropdown.grid(row=2, column=0, padx=10, pady=(0, 10), sticky="ew")

        self.col_label = Label(
            self.options_frame,
            text="Columns",
            font=EFB,
            theme=theme,
            anchor="w",
        )
        self.col_label.grid(row=3, column=0, padx=10, pady=(0, 5), sticky="we")
        self.col_selector = Fast_Selector(self.options_frame, theme=theme)
        self.col_selector.load_cols([h.name for h in self.C.headers])
        self.col_selector.bind("<ButtonRelease-1>", self._show_scope)
        self.col_selector.grid(row=4, column=0, padx=10, pady=(0, 8), sticky="ew")
        self._size_column_list()

        self.confirm_button = Button(
            self.options_frame,
            text="Replace",
            style="EF.Std.TButton",
            command=self.replace,
        )
        self.confirm_button.grid(row=5, column=0, padx=50, pady=(12, 5), sticky="we")

        self.bind("<Escape>", self.cancel)
        self.bind(f"<{ctrl_button}-z>", self.C.undo)
        self.bind(f"<{ctrl_button}-Z>", self.C.undo)
        self.update_idletasks()
        show_toplevel_chores(
            self,
            width=self.winfo_reqwidth(),
            height=self.winfo_reqheight() + 40,
            wait_window=False,
        )
        self.col_selector.update_display()
        self._size_column_list()

    def _size_column_list(self) -> None:
        self.col_selector.update_idletasks()
        positions = self.col_selector.MT.row_positions
        content = int(positions[-1]) + 2 if len(positions) > 1 else 72
        self.col_selector.grid_propagate(False)
        self.col_selector.config(width=240, height=min(220, max(content, 36)))

    def _set_column_list_shown(self, shown: bool) -> None:
        # grid_remove does not redraw. Putting the sheet back does, unless the
        # scrollbars stay out of that first resize: the canvas is briefly a
        # few pixels narrower than the columns, and the two bars then take turns.
        if self._column_list_settle is not None:
            self.after_cancel(self._column_list_settle)
            self._column_list_settle = None
        if shown:
            self.col_selector.xscroll_disabled = True
            self.col_selector.yscroll_disabled = True
            self.col_label.grid(row=3, column=0, padx=10, pady=(0, 5), sticky="we")
            self.col_selector.grid(row=4, column=0, padx=10, pady=(0, 8), sticky="ew")
            self._column_list_settle = self.after(10, self._settle_column_list)
        else:
            self.col_label.grid_remove()
            self.col_selector.grid_remove()

    def _settle_column_list(self) -> None:
        self._column_list_settle = None
        try:
            mapped = self.col_selector.winfo_ismapped()
        except tk.TclError:
            return
        if not mapped:
            return
        self.col_selector.xscroll_disabled = False
        self.col_selector.yscroll_disabled = False
        self.col_selector.MT.main_table_redraw_grid_and_text(True, True)

    def _rename_item_label(self) -> str:
        taken = {"All hierarchies"}
        for hier in self.C.hiers:
            taken.add(self.C.headers[hier].name)
        label = "Rename IDs"
        number = 2
        while label in taken:
            label = f"Rename IDs ({number})"
            number += 1
        return label

    def _rename_mode(self) -> bool:
        return self.hier_dropdown.get_my_value() == self._rename_label

    def _chosen_hierarchy(self) -> int | None:
        # values: All hierarchies, Rename IDs, then one entry per hierarchy.
        # Callers must check _rename_mode() first. Forgetting that check
        # text-replaces every row, because this returns None for the rename item.
        if self._rename_mode():
            return None
        hier_at = self.hier_dropdown.current() - 2
        if hier_at < 0 or hier_at >= len(self.C.hiers):
            return None
        return self.C.hiers[hier_at]

    def _chosen_columns(self) -> set[int] | None:
        # None means every column. A turned-on row is that sheet column.
        all_cols = set(range(len(self.C.headers)))
        selected = set(self.col_selector.get_selected_rows()) & all_cols
        if selected == all_cols:
            return None
        return selected

    def _column_phrase(self) -> str | None:
        chosen = self._chosen_columns()
        if chosen is None:
            return None
        names = [self.C.headers[c].name for c in sorted(chosen)]
        if not names:
            return "0 columns"
        off = [h.name for i, h in enumerate(self.C.headers) if i not in chosen]
        if len(off) == 1 and len(names) > 1:
            return f"all columns except {off[0]}"
        if len(names) == 1:
            return f"the {names[0]} column"
        if len(names) == 2:
            return f"the {names[0]} and {names[1]} columns"
        return f"{len(names)} columns"

    def _scope_text(self) -> str:
        if self._rename_mode():
            return "Rename listed IDs. Each find cell must be the whole ID. Columns are not used."
        cols = self._column_phrase()
        if self._chosen_hierarchy() is None:
            if cols is None:
                return "Find & replace all in the whole sheet, case insensitive"
            return f"Find & replace in {cols}, case insensitive"
        name = self.hier_dropdown.get_my_value()
        if cols is None:
            return f"Find & replace in rows belonging to {name}, case insensitive"
        return f"Find & replace in rows belonging to {name}, in {cols}, case insensitive"

    def _show_scope(self, event=None) -> None:
        # Column clicks also call this. Rewrite the mapping sheet only when
        # the mode actually changes.
        renaming = self._rename_mode()
        if renaming != self._rename_ui:
            self._rename_ui = renaming
            # config, not change_text. change_text runs update_idletasks, and
            # idling while this sheet is being mapped or unmapped never returns.
            self.confirm_button.config(text="Rename" if renaming else "Replace")
            self._set_column_list_shown(not renaming)
            if not renaming:
                self._clear_rename_marks()
            if renaming:
                self.sheetdisplay.headers(["ID", "New name"], reset_col_positions=False)
            else:
                self.sheetdisplay.headers(
                    ["Find (case in-sensitive)", "Replace With"],
                    reset_col_positions=False,
                )
        self.status_bar.change_text(self._scope_text())

    def replace(self):
        if self._rename_mode():
            self._rename_ids()
            return
        self.status_bar.change_text("Loading...")
        self.confirm_button.grid_remove()
        self.update()
        mapping = {r[0].lower(): r[1] for r in self.sheetdisplay.get_sheet_data() if r[0] or r[1]}
        old_len = len(self.C.changelog)
        hier = self._chosen_hierarchy()
        rows = None if hier is None else rows_in_hierarchy(self.C.nodes, self.C.rns, hier)
        apply_replace_mapping(self.C.sheet, mapping, rows, self._chosen_columns())
        new_len = len(self.C.changelog)
        if new_len > old_len:
            n = self.C.changelog[-1].n
            if n > 1:
                self.status_bar.change_text(f"Replaced {n} cells.")
            else:
                self.status_bar.change_text("Replaced 1 cell.")
        else:
            self.status_bar.change_text("Could not find anything to replace.")
        self.confirm_button.grid()

    def _rename_ids(self):
        # Copy the rows before update(). update() processes events, and the
        # mapping sheet is still editable while the button is coming off screen.
        rows = [list(row) for row in self.sheetdisplay.get_sheet_data()]
        self.status_bar.change_text("Renaming...")
        self.confirm_button.grid_remove()
        self.update()
        try:
            report, marks = self.C.rename_mapped_ids(rows)
            self.status_bar.change_text(report)
            self._paint_rename_marks(marks)
        finally:
            self.confirm_button.grid()

    # Same row colors as the changelog: green applied, red left as it was.
    _rename_green = "#40bd59"
    _rename_red = "#db7463"

    def _paint_rename_marks(self, marks) -> None:
        self.sheetdisplay.dehighlight_rows("all", redraw=False)
        green = [i for i, mark in enumerate(marks) if mark is True]
        red = [i for i, mark in enumerate(marks) if mark is False]
        if green:
            self.sheetdisplay.highlight_rows(
                rows=green,
                bg=self._rename_green,
                fg="black",
                redraw=False,
            )
        if red:
            self.sheetdisplay.highlight_rows(
                rows=red,
                bg=self._rename_red,
                fg="black",
                redraw=False,
            )
        self.sheetdisplay.refresh()

    def _clear_rename_marks(self) -> None:
        self.sheetdisplay.dehighlight_rows("all", redraw=False)
        self.sheetdisplay.refresh()

    def get_clipboard_data(self, event=None):
        super().get_clipboard_data(event)
        self._clear_rename_marks()

    def open_file(self):
        super().open_file()
        self._clear_rename_marks()

    def select_sheet(self, event=None):
        super().select_sheet(event)
        self._clear_rename_marks()


class Delete_Ids_Using_List_Popup(Sheet_File_Load_Mixin, tk.Toplevel):
    load_column_limit = 1

    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, "Delete IDs using list")
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.theme = theme

        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self.status_bar = Readonly_Entry_With_Scrollbar(self, theme=theme, use_status_fg=True)
        self.status_bar.change_text(text="Delete listed IDs. Empty cells are ignored.")
        self.status_bar.my_entry.config(relief="flat", font=("Calibri", std_font_size))
        self.status_bar.grid(row=4, column=0, columnspan=2, sticky="we")

        self.open_file_display = Readonly_Entry_With_Scrollbar(self, font=EF, theme=theme)
        self.open_file_display.grid(row=0, column=0, padx=(10, 10), pady=(10, 5), sticky="nswe")
        self.open_file_button = Button(
            self,
            text="⯇ Open file",
            style="wx_button.Std.TButton",
            command=self.open_file,
        )
        self.open_file_button.grid(row=0, column=1, padx=10, pady=10, sticky="nswe")
        self.sheet_dropdown = Ez_Dropdown(self, font=EF)
        self.sheet_dropdown.bind("<<ComboboxSelected>>", self.select_sheet)
        self.sheet_dropdown.grid(row=1, column=0, padx=10, pady=10, sticky="nswe")
        self.select_sheet_button = Button(
            self,
            text="⯇ Load sheet",
            style="wx_button.Std.TButton",
            state="disabled",
            command=self.select_sheet,
        )
        self.select_sheet_button.grid(row=1, column=1, padx=10, pady=10, sticky="nswe")

        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            headers=["ID"],
            header_font=sheet_header_font,
            paste_can_expand_y=True,
            paste_insert_column_limit=1,
            data=[[""] for _ in range(20)],
        )
        self.sheetdisplay.column_width(0, 200)
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.disable_bindings("rc_delete_column", "rc_insert_column")
        self.sheetdisplay.grid(row=2, column=0, sticky="ns")

        self.options_frame = Frame(self, theme=theme)
        self.options_frame.grid(row=2, column=1, sticky="nswe")
        self.options_frame.grid_columnconfigure(0, weight=1)

        self.clipboard_button = Button(
            self.options_frame,
            text=" Get data from clipboard ",
            style="wx_button.Std.TButton",
            state="normal",
            command=self.get_clipboard_data,
        )
        self.clipboard_button.grid(row=0, column=0, padx=10, pady=(10, 20), sticky="nswe")

        self.current_hier_label = Label(
            self.options_frame,
            text="Current hierarchy",
            font=EFB,
            theme=theme,
            anchor="w",
        )
        self.current_hier_label.grid(row=1, column=0, padx=10, pady=(0, 5), sticky="we")

        self.del_id_button = Button(
            self.options_frame,
            text="Delete IDs",
            style="wx_button.Std.TButton",
            command=lambda: self.delete_listed("id"),
        )
        self.del_id_button.grid(row=2, column=0, padx=10, pady=5, sticky="nswe")

        self.del_id_children_button = Button(
            self.options_frame,
            text="Delete IDs + children",
            style="wx_button.Std.TButton",
            command=lambda: self.delete_listed("children"),
        )
        self.del_id_children_button.grid(row=3, column=0, padx=10, pady=5, sticky="nswe")

        self.all_hiers_label = Label(
            self.options_frame,
            text="All hierarchies",
            font=EFB,
            theme=theme,
            anchor="w",
        )
        self.all_hiers_label.grid(row=4, column=0, padx=10, pady=(15, 5), sticky="we")

        self.del_id_all_button = Button(
            self.options_frame,
            text="Delete IDs all hierarchies",
            style="wx_button.Std.TButton",
            command=lambda: self.delete_listed("all"),
        )
        self.del_id_all_button.grid(row=5, column=0, padx=10, pady=5, sticky="nswe")

        self.done_button = Button(
            self.options_frame,
            text="Done",
            style="EF.Std.TButton",
            command=self.cancel,
        )
        self.done_button.grid(row=6, column=0, padx=50, pady=(40, 20), sticky="we")

        self.bind("<Escape>", self.cancel)
        self.bind(f"<{ctrl_button}-z>", self.C.undo)
        self.bind(f"<{ctrl_button}-Z>", self.C.undo)
        show_toplevel_chores(self, width=self, wait_window=False)

    def _collect_ids(self) -> list[str]:
        seen = set()
        ids = []
        for row in self.sheetdisplay.get_sheet_data():
            if not row:
                continue
            text = "" if row[0] is None else str(row[0])
            text = re.sub(r"[\n\t\s]*", "", text) if not self.C.allow_spaces_ids_var else text.strip()
            if not text:
                continue
            ik = text.lower()
            if ik not in seen:
                seen.add(ik)
                ids.append(ik)
        return ids

    def delete_listed(self, kind: str) -> None:
        requested = self._collect_ids()
        if kind == "all":
            valid = [iid for iid in requested if iid in self.C.nodes]
            fn = self.C.del_id_all
        else:
            valid = [iid for iid in requested if iid in self.C.nodes and self.C.nodes[iid].ps[self.C.pc] is not None]
            fn = self.C.del_id_children if kind == "children" else self.C.del_id
        self.status_bar.change_text("Deleting...")
        self.update()
        if valid:
            fn(valid)
        self.status_bar.change_text(f"{len(valid)}/{len(requested)} ids deleted")
        self.focus_force()


class Check_Ids_Using_List_Popup(Sheet_File_Load_Mixin, tk.Toplevel):
    load_column_limit = 1
    green_bg = "#40bd59"
    red_bg = "#db7463"
    result_fg = "black"

    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, "Check IDs using list")
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.theme = theme

        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self.status_bar = Readonly_Entry_With_Scrollbar(self, theme=theme, use_status_fg=True)
        self.status_bar.change_text(text="Check listed terms. Empty cells are ignored.")
        self.status_bar.my_entry.config(relief="flat", font=("Calibri", std_font_size))
        self.status_bar.grid(row=4, column=0, columnspan=2, sticky="we")

        self.open_file_display = Readonly_Entry_With_Scrollbar(self, font=EF, theme=theme)
        self.open_file_display.grid(row=0, column=0, padx=(10, 10), pady=(10, 5), sticky="nswe")
        self.open_file_button = Button(
            self,
            text="⯇ Open file",
            style="wx_button.Std.TButton",
            command=self.open_file,
        )
        self.open_file_button.grid(row=0, column=1, padx=10, pady=10, sticky="nswe")
        self.sheet_dropdown = Ez_Dropdown(self, font=EF)
        self.sheet_dropdown.bind("<<ComboboxSelected>>", self.select_sheet)
        self.sheet_dropdown.grid(row=1, column=0, padx=10, pady=10, sticky="nswe")
        self.select_sheet_button = Button(
            self,
            text="⯇ Load sheet",
            style="wx_button.Std.TButton",
            state="disabled",
            command=self.select_sheet,
        )
        self.select_sheet_button.grid(row=1, column=1, padx=10, pady=10, sticky="nswe")

        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            headers=["Find"],
            header_font=sheet_header_font,
            paste_can_expand_y=True,
            paste_insert_column_limit=1,
            data=[[""] for _ in range(20)],
        )
        self.sheetdisplay.column_width(0, 200)
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.disable_bindings("rc_delete_column", "rc_insert_column")
        self.sheetdisplay.grid(row=2, column=0, sticky="ns")

        self.options_frame = Frame(self, theme=theme)
        self.options_frame.grid(row=2, column=1, sticky="nswe")
        self.options_frame.grid_columnconfigure(0, weight=1)

        self.clipboard_button = Button(
            self.options_frame,
            text=" Get data from clipboard ",
            style="wx_button.Std.TButton",
            state="normal",
            command=self.get_clipboard_data,
        )
        self.clipboard_button.grid(row=0, column=0, padx=10, pady=(10, 20), sticky="nswe")

        self.find_ids_button = X_Checkbutton(
            self.options_frame,
            text="Find IDs",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
            command=lambda: self._ensure_find_mode("ids"),
        )
        self.find_ids_button.grid(row=1, column=0, padx=10, pady=5, sticky="we")
        self.find_details_button = X_Checkbutton(
            self.options_frame,
            text="Find Details",
            style="x_button.Std.TButton",
            compound="right",
            checked=False,
            command=lambda: self._ensure_find_mode("details"),
        )
        self.find_details_button.grid(row=2, column=0, padx=10, pady=5, sticky="we")
        self.exact_match_button = X_Checkbutton(
            self.options_frame,
            text="Exact Match",
            style="x_button.Std.TButton",
            compound="right",
            checked=False,
        )
        self.exact_match_button.grid(row=3, column=0, padx=10, pady=5, sticky="we")
        self.tag_button = X_Checkbutton(
            self.options_frame,
            text="Tag",
            style="x_button.Std.TButton",
            compound="right",
            checked=False,
        )
        self.tag_button.grid(row=4, column=0, padx=10, pady=5, sticky="we")

        self.check_button = Button(
            self.options_frame,
            text="Check",
            style="EF.Std.TButton",
            command=self.check,
        )
        self.check_button.grid(row=5, column=0, padx=50, pady=(40, 5), sticky="we")

        self.done_button = Button(
            self.options_frame,
            text="Done",
            style="EF.Std.TButton",
            command=self.cancel,
        )
        self.done_button.grid(row=6, column=0, padx=50, pady=(5, 20), sticky="we")

        self.bind("<Escape>", self.cancel)
        self.bind(f"<{ctrl_button}-z>", self.C.undo)
        self.bind(f"<{ctrl_button}-Z>", self.C.undo)
        show_toplevel_chores(self, width=self, wait_window=False)

    def _ensure_find_mode(self, which: str) -> None:
        ids_on = self.find_ids_button.get_checked()
        details_on = self.find_details_button.get_checked()
        if ids_on or details_on:
            return
        if which == "ids":
            self.find_details_button.set_checked(True)
        else:
            self.find_ids_button.set_checked(True)

    def get_clipboard_data(self, event=None):
        super().get_clipboard_data(event)
        self._clear_result_highlights()

    def open_file(self):
        super().open_file()
        self._clear_result_highlights()

    def select_sheet(self, event=None):
        super().select_sheet(event)
        self._clear_result_highlights()

    def _clear_result_highlights(self) -> None:
        self.sheetdisplay.dehighlight_rows("all", redraw=True)

    @staticmethod
    def _cell_text(row) -> str:
        if not row:
            return ""
        val = row[0]
        if val is None:
            return ""
        return str(val)

    def check(self) -> None:
        do_tag = self.tag_button.get_checked()
        self.start_work("Tagging..." if do_tag else "Checking...")
        self.update()
        data = self.sheetdisplay.get_sheet_data()
        terms_set = set()
        for row in data:
            text = self._cell_text(row)
            if text:
                terms_set.add(text.lower())
        if not terms_set:
            self._clear_result_highlights()
            self.stop_work("No terms to search")
            self.focus_force()
            return
        find_ids = self.find_ids_button.get_checked()
        find_details = self.find_details_button.get_checked()
        if not find_ids and not find_details:
            self.find_ids_button.set_checked(True)
            find_ids = True
        exact = self.exact_match_button.get_checked()
        idcol_hiers = set(self.C.hiers) | {self.C.ic}
        matched_lower = set()
        ids_to_tag = set()
        ic = self.C.ic
        for r in self.C.sheet.MT.data:
            row_matched = False
            if find_ids:
                cell = r[ic].lower()
                if exact:
                    if cell in terms_set:
                        matched_lower.add(cell)
                        row_matched = True
                else:
                    for term in terms_set:
                        if term in cell:
                            matched_lower.add(term)
                            row_matched = True
            if find_details:
                for i, e in enumerate(r):
                    if i in idcol_hiers:
                        continue
                    cell = e.lower()
                    if exact:
                        if cell in terms_set:
                            matched_lower.add(cell)
                            row_matched = True
                    else:
                        for term in terms_set:
                            if term in cell:
                                matched_lower.add(term)
                                row_matched = True
            if row_matched and do_tag:
                ik = r[ic].lower()
                if ik in self.C.rns:
                    ids_to_tag.add(ik)
        if do_tag and ids_to_tag:
            self.C.tag_ids(selection=ids_to_tag, toggle=False)
        success, fail, empty = [], [], []
        for row in data:
            text = self._cell_text(row)
            if not text:
                empty.append(row if row else [""])
            elif text.lower() in matched_lower:
                success.append(row)
            else:
                fail.append(row)
        self.sheetdisplay.set_sheet_data(
            success + fail + empty,
            reset_col_positions=False,
            reset_row_positions=False,
            reset_highlights=True,
            redraw=False,
        )
        n_ok = len(success)
        n_fail = len(fail)
        if n_ok:
            self.sheetdisplay.highlight_rows(
                rows=range(n_ok),
                bg=self.green_bg,
                fg=self.result_fg,
                redraw=False,
            )
        if n_fail:
            self.sheetdisplay.highlight_rows(
                rows=range(n_ok, n_ok + n_fail),
                bg=self.red_bg,
                fg=self.result_fg,
                redraw=False,
            )
        self.sheetdisplay.refresh()
        n_terms = n_ok + n_fail
        status = f"{n_ok}/{n_terms} terms matched"
        if do_tag:
            status += f", {len(ids_to_tag)} IDs tagged"
        self.stop_work(status)
        self.focus_force()


class View_Id_Popup(tk.Toplevel):
    def __init__(self, C, ids_row, width=800, height=800, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(
            self,
            C,
            f"{app_title} - {C.sheet.MT.data[ids_row['rn']][C.ic]}",
            resizable=True,
        )

        self.USER_HAS_QUIT = False
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self.ids_rn = ids_row["rn"]
        self.changes_made = 0

        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            header_font=sheet_header_font,
            auto_resize_row_index=True,
            row_index_align="w",
            outline_thickness=0,
        )
        self.sheetdisplay.headers(newheaders=["Column Value"])
        self.sheetdisplay.row_index(
            newindex=[
                f"{c}    {' ' * (len(str(len(self.C.headers))) - len(str(c)))}{hdr.name}"
                for c, hdr in enumerate(self.C.headers, 1)
            ]
        )
        self.redo_display(fit=True)
        for c, hdr in enumerate(self.C.headers):
            if hdr.validation:
                self.sheetdisplay.dropdown(
                    (c, 0),
                    values=hdr.validation,
                    edit_data=False,
                    redraw=False,
                )
        self.sheetdisplay.set_width_of_index_to_text()
        self.sheetdisplay.set_xview(0.0)
        self.sheetdisplay.set_yview(0.0)
        self.sheetdisplay.grid(row=1, column=0, sticky="nswe")
        self.status_bar = Status_Bar(self, text="", theme=theme)
        self.status_bar.grid(row=2, column=0, sticky="nswe")
        self._show_status()
        self.bind("<Escape>", self.cancel)
        self.enable_bindings()
        show_toplevel_chores(self, width, height)

    def redo_display(self, event=None, scroll: bool = False, fit: bool = False):
        self.sheetdisplay.data_reference(
            newdataref=[[v] for v in self.C.sheet.MT.data[self.ids_rn]],
            reset_col_positions=False,
            reset_row_positions=False,
            redraw=False,
        )
        self.sheetdisplay.dehighlight_cells(all_=True)
        for tup1, tup2 in self.C.sheet.get_highlighted_cells().items():
            if tup1[0] == self.ids_rn:
                self.sheetdisplay.highlight_cells(row=tup1[1], column=0, bg=tup2[0], fg=tup2[1])
        if fit:
            self.sheetdisplay.set_all_cell_sizes_to_text()
        else:
            self.sheetdisplay.set_all_column_widths(only_set_if_too_small=True, redraw=False)
            self.sheetdisplay.set_all_row_heights(only_set_if_too_small=True, redraw=False)
        self.sheetdisplay.refresh()
        self.sheetdisplay.recreate_all_selection_boxes()
        if scroll:
            ik = self.sheetdisplay.data[self.C.ic][0].lower()
            if self.C.tree.exists(ik):
                self.C.tree.scroll_to_item(ik)

    def cut(self, event=None):
        pass

    def copy(self, event=None):
        self.sheetdisplay.copy()

    def paste(self, event=None):
        pass

    def _sheet_id(self):
        return f"{self.C.sheet.MT.data[self.ids_rn][self.C.ic]}"

    def _show_status(self, message=None):
        name = self._sheet_id()
        self.title(f"{app_title} - {name}")
        if message:
            self.status_bar.change_text(f"ID - {name}   |   {message}")
        else:
            self.status_bar.change_text(f"ID - {name} concise view")

    def _last_edit_message(self):
        if self.C.changelog:
            return f"Last Edit: {self.C.changelog.last_type()}"
        return None

    def _rename_refusal(self, ID, new_name):
        ik = ID.lower()
        nnk = new_name.lower()
        if ik not in self.C.nodes:
            return "ID doesn't exist"
        if nnk in self.C.nodes and ik != nnk:
            return "New name already exists"
        if not nnk:
            return "New name cannot be empty"
        return "New name already exists"

    def undo(self, event=None):
        if not self.changes_made:
            return
        self.C.undo()
        self.redo_display()
        self.changes_made -= 1
        self._show_status(self._last_edit_message())

    def delete(self, event=None):
        pass

    def sheet_begin_edit_cell(self, event=None):
        self.bind("<Escape>", self._restore_escape)
        return event.value

    def _restore_escape(self, event=None):
        self.bind("<Escape>", self.cancel)
        return "break"

    def sheet_end_edit_cell(self, event=None):
        y1 = int(self.ids_rn)
        x1 = event.row
        ID = self.C.sheet.MT.data[self.ids_rn][self.C.ic]
        ik = ID.lower()

        currentdetail = self.C.sheet.MT.data[self.ids_rn][x1]
        newtext = event.value

        if newtext is not None and self.C.headers[x1].type_ in ("ID", "Parent") and not self.C.allow_spaces_ids_var:
            newtext = re.sub(r"[\n\t\s]*", "", newtext)

        if newtext == currentdetail or newtext is None:
            self.bind("<Escape>", self.cancel)
            self._show_status(self._last_edit_message())
            return
        if self.C.headers[x1].type_ == "ID":
            id_ = ID
            ik = id_.lower()
            tree_sel = self.C.tree.selection() if self.C.tree.selection() else False
            if not self.C.change_ID_name(id_, newtext, errors=False):
                self.bind("<Escape>", self.cancel)
                self._show_status(self._rename_refusal(id_, newtext))
                return

            self.C.changelog_append(
                "Rename ID",
                id_,
                id_,
                f"{newtext}",
            )
            new_ik = newtext.lower()
            if ik in self.C.tagged_ids:
                self.C.tagged_ids.discard(ik)
                self.C.tagged_ids.add(new_ik)
                self.C.reset_tagged_ids_dropdowns()
            self.C.disable_paste()
            self.C.rns = {r[self.C.ic].lower(): i for i, r in enumerate(self.C.sheet.data)}
            self.C.redo_tree_display()
            self.C.refresh_formatting(rows=self.C.refresh_rows)
            self.C.refresh_rows = set()
            self.C.redraw_sheets()
            if tree_sel:
                try:
                    self.C.tree.scroll_to_item(tree_sel[0])
                    self.C.tree.selection_set(tree_sel)
                except Exception:
                    self.C.tree.scroll_to_item(newtext.lower())
                    self.C.tree.selection_set(newtext.lower())
            else:
                self.C.move_tree_pos()
            self._changes_made()
            return newtext

        elif self.C.headers[x1].type_ == "Parent":
            self.C.snapshot_paste_id()
            oldparent = f"{self.C.sheet.MT.data[y1][x1]}"

            if self.C.cut_paste_edit_cell(ID, oldparent, x1, newtext):
                self.C.changelog_append(
                    "Cut and paste ID + children" if self.C.nodes[ik].cn[x1] else "Cut and paste ID",
                    ID,
                    oldparent,
                    newtext,
                    self.C.headers[x1].name,
                    self.C.headers[x1].name,
                )
                self.C.redo_tree_display()
                self.C.refresh_formatting(rows=y1, columns=x1)
                self.C.redraw_sheets()
                if self.C.tree.exists(ik):
                    self.C.tree.scroll_to_item(ik)
                    self.C.tree.selection_set(ik)
                self.C.disable_paste()
                self._changes_made(scroll=True)
                return newtext

            else:
                self.C.vs.pop()
                self.C.set_undo_label()
                self.C.snapshot_ctrl_x_v_del_key_id_par()
                self.C.changelog_append(
                    "Edit cell",
                    ID,
                    f"{self.C.sheet.MT.data[y1][x1]}",
                    f"{newtext}",
                    self.C.headers[x1].name,
                )
                self.C.sheet.MT.data[y1][x1] = newtext
                self.C.rebuild_tree()
                self._changes_made(scroll=True)
                shown = self.sheetdisplay.data[x1][0]
                if shown == "" and newtext != "":
                    self._show_status("Parent set to none")
                return shown

        else:
            if not self.C.detail_is_valid_for_col(x1, newtext):
                self.bind("<Escape>", self.cancel)
                self._show_status("Value was not in the column validation")
                return
            self.C.snapshot_ctrl_x_v_del_key()
            self.C.vs[-1]["cells"][(y1, x1)] = f"{self.C.sheet.MT.data[y1][x1]}"
            newtext = self.C.edit_cell_single(y1, x1, newtext)
            self.C.refresh_formatting(rows=y1, columns=x1)
            self.C.refresh_tree_item(ID)
            self.C.disable_paste()
            self.C.redraw_sheets()
            self._changes_made()
            return newtext

    def _changes_made(self, scroll: bool = False):
        self.redo_display(scroll=scroll)
        self.changes_made += 1
        self.C.C.status_bar.change_text(self.C.get_tree_editor_status_bar_text())
        self._show_status(self._last_edit_message())
        self.bind("<Escape>", self.cancel)

    def enable_bindings(self, event=None):
        self.sheetdisplay.basic_bindings(True)
        self.sheetdisplay.enable_bindings(
            "single",
            "copy",
            "edit_cell",
            "drag_select",
            "column_width_resize",
            "double_click_column_resize",
            "row_height_resize",
            "double_click_row_resize",
            "column_select",
            "row_select",
            "arrowkeys",
            "ctrl_select",
            "find",
        )
        self.sheetdisplay.extra_bindings(
            [
                ("begin_edit_cell", self.sheet_begin_edit_cell),
            ]
        )
        self.sheetdisplay.edit_validation(self.sheet_end_edit_cell)
        # self.sheetdisplay.bind(f"<{ctrl_button}-x>", self.cut)
        # self.sheetdisplay.bind(f"<{ctrl_button}-X>", self.cut)
        self.sheetdisplay.bind(f"<{ctrl_button}-c>", self.copy)
        self.sheetdisplay.bind(f"<{ctrl_button}-C>", self.copy)
        # self.sheetdisplay.bind(f"{ctrl_button}-v>", self.paste)
        # self.sheetdisplay.bind(f"{ctrl_button}-V>", self.paste)
        self.sheetdisplay.bind(f"<{ctrl_button}-z>", self.undo)
        self.sheetdisplay.bind(f"<{ctrl_button}-Z>", self.undo)
        # self.sheetdisplay.bind("<Delete>", self.delete)

    def disable_bindings(self, event=None):
        self.sheetdisplay.basic_bindings(False)
        self.sheetdisplay.disable_bindings()
        self.sheetdisplay.extra_bindings()
        # self.sheetdisplay.unbind(f"<{ctrl_button}-x>")
        # self.sheetdisplay.unbind(f"<{ctrl_button}-X>")
        self.sheetdisplay.unbind(f"<{ctrl_button}-c>")
        self.sheetdisplay.unbind(f"<{ctrl_button}-C>")
        # self.sheetdisplay.unbind(f"{ctrl_button}-v>")
        # self.sheetdisplay.unbind(f"{ctrl_button}-V>")
        self.sheetdisplay.unbind(f"<{ctrl_button}-z>")
        self.sheetdisplay.unbind(f"<{ctrl_button}-Z>")
        # self.sheetdisplay.unbind("<Delete>")

    def USER_HAS_CLOSED_WINDOW(self, callback=None):
        self.USER_HAS_QUIT = True
        self.destroy()

    def cancel(self, event=None):
        self.USER_HAS_CLOSED_WINDOW()


class Merge_Sheets_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark", add_rows=False):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Merge sheets", resizable=True)
        self.protocol("WM_DELETE_WINDOW", self.USER_HAS_CLOSED_WINDOW)
        self.USER_HAS_QUIT = False
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.l_frame = Frame(self, theme=theme)
        self.l_frame.grid_rowconfigure(3, weight=1)
        self.l_frame.grid_columnconfigure(0, weight=1)
        self.l_frame.grid(row=0, column=0, sticky="nswe")

        self.r_frame = Frame(self, theme=theme)
        self.r_frame.grid_rowconfigure(0, weight=1)
        self.r_frame.grid_columnconfigure(1, weight=1)

        self.open_file_display = Readonly_Entry_With_Scrollbar(self.l_frame, font=EF, theme=theme)
        self.open_file_display.grid(row=0, column=0, padx=5, pady=5, sticky="nswe")
        self.open_file_button = Button(self.l_frame, text="⯇ Open file", style="EF.Std.TButton", command=self.open_file)
        self.open_file_button.grid(row=0, column=1, padx=10, pady=10, sticky="nswe")
        self.sheet_dropdown = Ez_Dropdown(self.l_frame, font=EF)
        self.sheet_dropdown.bind("<<ComboboxSelected>>", lambda focus: self.focus_set())
        self.sheet_dropdown.grid(row=1, column=0, padx=5, pady=5, sticky="nswe")
        self.select_sheet_button = Button(
            self.l_frame,
            text="⯇ Load sheet",
            style="EF.Std.TButton",
            state="disabled",
            command=self.select_sheet,
        )
        self.select_sheet_button.grid(row=1, column=1, padx=10, pady=(5, 0), sticky="nswe")

        self.data_format_selector = DataFormatSelector(self.l_frame, command=self.flattened_mode_toggle, theme=theme)
        self.data_format_selector.grid(row=2, column=0, padx=5, pady=(20, 5), sticky="nsew")

        self.selector = Id_Parent_Column_Selector(self.l_frame, theme=theme)
        self.flattened_selector = Flattened_Column_Selector(self.l_frame, theme=theme)

        self.clipboard_button = Button(
            self.l_frame,
            text=" Get data from clipboard ",
            style="EF.Std.TButton",
            state="normal",
            command=self.get_clipboard_data,
        )
        self.clipboard_button.grid(row=2, column=1, padx=10, pady=(10, 20), sticky="nswe")

        self.options_frame = Frame(self.l_frame, theme=theme)
        self.options_frame.grid(row=3, column=1, sticky="nswe")

        self.add_new_rows_button = X_Checkbutton(
            self.options_frame,
            text="Add new rows",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
        )
        self.add_new_rows_button.grid(row=0, column=0, padx=10, pady=5, sticky="we")
        self.add_new_rows_button.bind("<1>", self._add_new_rows_pressed, add="+")
        self.add_new_parent_ids_button = X_Checkbutton(
            self.options_frame,
            text="Add new parent ids",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
        )
        self.add_new_parent_ids_button.grid(row=1, column=0, padx=10, pady=5, sticky="we")
        self.add_new_parent_ids_button.bind("<1>", self._add_new_parent_ids_pressed, add="+")
        self.add_new_dcols_button = X_Checkbutton(
            self.options_frame,
            text="Add new detail columns",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
        )
        self.add_new_dcols_button.grid(row=2, column=0, padx=10, pady=5, sticky="we")
        self.add_new_pcols_button = X_Checkbutton(
            self.options_frame,
            text="Add new parent columns",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
        )
        self.add_new_pcols_button.grid(row=3, column=0, padx=10, pady=5, sticky="we")
        self.add_new_pcols_button.bind("<1>", self._add_new_pcols_pressed, add="+")
        self.overwrite_details_button = X_Checkbutton(
            self.options_frame,
            text="Overwrite details",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
        )
        self.overwrite_details_button.grid(row=4, column=0, padx=10, pady=5, sticky="we")
        self.overwrite_parents_button = X_Checkbutton(
            self.options_frame,
            text="Overwrite parents",
            style="x_button.Std.TButton",
            compound="right",
            checked=True,
        )
        self.overwrite_parents_button.grid(row=5, column=0, padx=10, pady=5, sticky="we")
        self.overwrite_parents_button.bind("<1>", self._overwrite_parents_pressed, add="+")

        self.button_frame = Frame(self.l_frame, theme=theme)
        self.button_frame.grid(row=4, column=0, columnspan=2, sticky="e")
        self.button_frame.grid_rowconfigure(0, weight=1)
        self.confirm_button = Button(
            self.button_frame,
            text=" Confirm merge ",
            style="EF.Std.TButton",
            command=self.confirm,
        )
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=20, pady=(20, 20))
        self.cancel_button = Button(self.button_frame, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=20, pady=(20, 20))
        self.status = Status_Bar(self.l_frame, text="Note: Opening files resets current merge sheet", theme=theme)
        self.status.grid(row=5, column=0, columnspan=2, sticky="ew")
        self.result = False
        self.add_new_rows = True
        self.add_new_dcols = False
        self.add_new_pcols = False
        self.overwrite_details = False
        self.overwrite_parents = False
        self.add_new_parent_ids = True
        self.file_opened = ""
        self.sheet_opened = "n/a"
        self.row_len = 0
        self.ic = None
        self.pcols = []
        self.wb_ = None
        self.C.new_sheet = []
        self.rowsel = 0
        self.colsel = 0
        self.region = "header"

        self.showing_left = True
        self.toggle_left_button = Button(
            self.options_frame,
            text="Show Sheet",
            style="BF.Std.TButton",
            command=self.toggle_left_panel,
        )
        self.toggle_left_button.grid(row=6, column=0, padx=10, pady=10, sticky="e")

        self.toggle_left_button2 = Button(
            self.r_frame,
            text="Sheet",
            style="BF.Std.TButton",
            command=self.toggle_left_panel,
        )

        self.sheetdisplay = Sheet(
            self.r_frame,
            theme=theme,
            expand_sheet_if_paste_too_big=True,
            header_font=sheet_header_font,
            outline_thickness=0,
        )
        self.selector.link_sheet(self.sheetdisplay)
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.extra_bindings(
            [
                ("begin_edit_cell", self.begin_edit_cell),
                ("end_edit_cell", self.end_edit_cell),
            ]
        )
        self.sheetdisplay.bind("<<SheetModified>>", self.sheet_modified)
        self.sheetdisplay.headers(newheaders=0)
        self.setup_selectors()
        self.selector.detect_id_col()
        self.selector.detect_par_cols()
        self.flattened_mode_toggle()
        self.sheetdisplay.grid(row=0, column=1, sticky="nswe")
        if add_rows:
            self.toggle_left_panel()
            self.toggle_left_button2.config(text="Show\nOptions")
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, 800, 700)

    def flattened_mode_toggle(self):
        if self.data_format_selector.flattened:
            self.selector.grid_forget()
            self.flattened_selector.grid(row=3, column=0, padx=(0, 5), sticky="nswe")
        elif self.data_format_selector.format_selector_current() >= 5:
            self.selector.grid_forget()
            self.flattened_selector.grid_forget()
        else:
            self.flattened_selector.grid_forget()
            self.selector.grid(row=3, column=0, padx=(0, 5), sticky="nswe")

    def setup_selectors(self, event=None):
        self.sheetdisplay.deselect("all")
        self.C.new_sheet = [[h.name for h in self.C.headers]] + [
            list(repeat("", len(self.C.headers))) for r in range(2000)
        ]
        self.C.new_sheet = self.sheetdisplay.set_sheet_data(self.C.new_sheet, verify=False)
        self.selector.set_columns(self.C.new_sheet[0] if self.C.new_sheet else [])
        self.flattened_selector.set_columns(self.C.new_sheet[0] if self.C.new_sheet else [])

    def toggle_left_panel(self, event=None):
        if self.showing_left:
            self.l_frame.grid_forget()
            self.showing_left = False
            self.toggle_left_button2.grid(row=0, column=0, sticky="ns")
            self.toggle_left_button2.config(text="Show\nOptions")
            self.r_frame.grid(row=0, column=0, sticky="nswe")
        else:
            self.toggle_left_button2.grid_forget()
            self.r_frame.grid_forget()
            self.l_frame.grid(row=0, column=0, sticky="nswe")
            self.showing_left = True
        self.update_idletasks()

    def begin_edit_cell(self, event):
        self.unbind("<Escape>")
        return event.value

    def end_edit_cell(self, event):
        self.bind("<Escape>", self.cancel)

    def sheet_modified(self, event):
        self.C.new_sheet = self.sheetdisplay.MT.data
        self.sheetdisplay.refresh()
        if "move" in event.eventname and not row_move_kept_titles(event):
            self.selector.set_columns(self.C.new_sheet[0])
            self.selector.detect_id_col()
            self.selector.detect_par_cols()
        else:
            self.reset_selectors()
        self.sheetdisplay.focus_set()

    def reset_selectors(self, event=None):
        idcol = self.selector.get_id_col()
        parcols = self.selector.get_par_cols()
        self.selector.set_columns(self.C.new_sheet[0] if self.C.new_sheet else [])
        self.flattened_selector.set_columns(self.C.new_sheet[0] if self.C.new_sheet else [])
        try:
            if idcol is not None and self.C.new_sheet:
                self.selector.set_id_col(idcol)
        except Exception:
            pass
        try:
            if parcols and self.C.new_sheet:
                self.selector.set_par_cols(parcols)
        except Exception:
            pass

    def get_clipboard_data(self, event=None):
        self.start_work("Loading...")
        self.reset()
        try:
            temp_data = self.C.clipboard_get()
        except Exception as error_msg:
            self.stop_work(f"Error: Error getting clipboard data: {error_msg}", sels=True)
            return
        try:
            saved_cols = (None, None)
            j = clipboard_json_loads(temp_data)
            if j is not None:
                self.C.new_sheet = json_to_sheet(j)
                saved_cols = json_saved_id_parent_cols(j)
            else:
                self.C.new_sheet = csv_str_x_data(temp_data)
        except Exception as error_msg:
            self.stop_work(f"Error: Error parsing clipboard data: {error_msg}", sels=True)
            return
        if not self.C.new_sheet:
            self.stop_work("Error: No data found on clipboard", sels=True)
            return
        equalize_sublist_lens(self.C.new_sheet)
        self.ic = None
        self.pcols = []
        self.load_display(self.C.new_sheet[0], *saved_cols)
        self.stop_work("Select ID column and Parent columns")
        self.sheetdisplay.deselect("all")
        self.sheetdisplay.data_reference(
            newdataref=self.C.new_sheet,
            reset_col_positions=True,
            reset_row_positions=True,
            redraw=False,
        )
        self.sheetdisplay.refresh()
        self.file_opened = "n/a - Data obtained from clipboard"
        self.sheet_opened = "n/a"

    def try_to_close_wb(self):
        with suppress(Exception):
            self.wb_.close()
        with suppress(Exception):
            self.wb_ = None

    def USER_HAS_CLOSED_WINDOW(self, callback=None):
        self.C.new_sheet = []
        self.USER_HAS_QUIT = True
        self.try_to_close_wb()
        self.destroy()

    def open_file(self):
        self.start_work("Loading...   ")
        self.reset()
        filepath = filedialog.askopenfilename(parent=self, title="Select file")
        if not filepath:
            self.stop_work("Select a file", sels=True)
            return
        try:
            filepath = os.path.normpath(filepath)
        except Exception:
            self.stop_work("Error: filepath invalid", sels=True)
            return
        if not filepath.lower().endswith((".json", ".xlsx", ".xlsm", ".csv", ".tsv")):
            self.stop_work("Error: select json/excel/csv   ", sels=True)
            return
        check = os.path.isfile(filepath)
        if not check:
            self.stop_work("Error: filepath invalid", sels=True)
            return
        try:
            if filepath.lower().endswith((".csv", ".tsv")):
                with open(filepath, "r") as fh:
                    temp_data = fh.read()
                self.C.new_sheet = csv_str_x_data(temp_data)
                equalize_sublist_lens(self.C.new_sheet)
                self.load_display(self.C.new_sheet[0])
                self.stop_work("Ready to merge sheets")
            elif filepath.lower().endswith(".json"):
                j = get_json_from_file(filepath)
                json_format = get_json_format(j)
                if not json_format:
                    self.C.new_sheet = []
                    self.stop_work("Error opening file, could not find data of correct format", sels=True)
                    return
                self.C.new_sheet = json_to_sheet(
                    j,
                    format_=json_format[0],
                    key=json_format[1],
                    get_format=False,
                    return_rowlen=False,
                )
                if not self.C.new_sheet:
                    self.stop_work("Error: File contained no data", sels=True)
                    self.select_sheet_button.config(state="disabled")
                    return
                equalize_sublist_lens(self.C.new_sheet)
                self.load_display(self.C.new_sheet[0], *json_saved_id_parent_cols(j))
                self.stop_work("Ready to merge sheets")
            elif filepath.lower().endswith((".xlsx", ".xlsm")):
                in_mem = bytes_io_wb(filepath)
                self.wb_ = load_workbook(in_mem, read_only=True, data_only=True)
                wbsheets = self.wb_.sheetnames
                if not wbsheets:
                    self.stop_work("Error: File/sheet contained no data", sels=True)
                    return
                sheetnames = set(self.wb_.sheetnames)
                if "program_data" in sheetnames:
                    ws = self.wb_["program_data"]
                    ws.reset_dimensions()
                    try:
                        d = b32_x_dict(ws_x_program_data_str(ws))
                        self.C.new_sheet = [[h["name"] for h in d["headers"]]] + d["records"]
                        self.wb_.close()
                        self.select_sheet_button.config(state="disabled")
                        self.load_display(
                            cols=self.C.new_sheet[0],
                            idcol=(
                                next(c for c, h in enumerate(d["headers"]) if h["type"] == "ID")
                                if d["headers"]
                                else None
                            ),
                            parcols=(
                                [c for c, h in enumerate(d["headers"]) if h["type"] == "Parent"]
                                if d["headers"]
                                else None
                            ),
                        )
                        self.stop_work("Ready to merge sheets")
                    except Exception:
                        self.C.new_sheet = []
                        self.wb_.close()
                        self.wb_ = load_workbook(in_mem, read_only=True, data_only=True)
                        self.stop_work("Error: Error opening program data")
                        self.sheet_dropdown["values"] = wbsheets
                        self.sheet_dropdown.set_my_value(wbsheets[0])
                        self.stop_work("Error: Error opening program data. Select a sheet to open")
                        self.select_sheet_button.config(state="normal")
                else:
                    self.sheet_dropdown["values"] = wbsheets
                    self.sheet_dropdown.set_my_value(wbsheets[0])
                    self.stop_work("Select a sheet to open")
                    self.select_sheet_button.config(state="normal")
        except Exception as error_msg:
            self.try_to_close_wb()
            self.C.new_sheet = []
            self.stop_work(f"Error: {error_msg}", sels=True)
            return
        if not self.C.new_sheet and not filepath.lower().endswith((".xlsx", ".xlsm")):
            self.C.new_sheet = []
            self.stop_work("Error: File/sheet contained no data", sels=True)
            return
        self.open_file_display.set_my_value(filepath)
        self.file_opened = os.path.basename(self.open_file_display.get_my_value())

    def select_sheet(self):
        self.start_work("Loading...   ")
        self.sheet_opened = self.sheet_dropdown.get_my_value()
        ws = self.wb_[self.sheet_opened]
        ws.reset_dimensions()
        self.C.new_sheet = ws_x_data(ws)
        self.try_to_close_wb()
        self.stop_work("Ready to merge sheets")
        if not self.C.new_sheet:
            self.stop_work("Error: File/sheet contained no data", sels=True)
            self.select_sheet_button.config(state="disabled")
            return
        equalize_sublist_lens(self.C.new_sheet)
        self.select_sheet_button.config(state="disabled")
        self.load_display(self.C.new_sheet[0])

    def load_display(self, cols, idcol=None, parcols=None, set_sheet=True):
        if set_sheet:
            self.sheetdisplay.data_reference(
                newdataref=self.C.new_sheet,
                reset_col_positions=True,
                reset_row_positions=True,
                redraw=True,
            )
        self.selector.set_columns(cols)
        self.flattened_selector.set_columns(cols)
        if idcol is not None and parcols is not None:
            self.selector.set_id_col(idcol)
            self.selector.set_par_cols(parcols)
        else:
            self.selector.detect_id_col()
            self.selector.detect_par_cols()

    def start_work(self, msg=""):
        self.status.change_text(msg)
        self.disable_widgets()

    def stop_work(self, msg="", sels=False):
        self.status.change_text(msg)
        if sels:
            self.setup_selectors()
        self.enable_widgets()

    def enable_widgets(self):
        self.open_file_display.change_my_state("readonly")
        self.open_file_button.config(state="normal")
        self.sheet_dropdown.config(state="readonly")
        self.selector.enable_me()
        self.add_new_rows_button.config(state="normal")
        self.add_new_parent_ids_button.config(state="normal")
        self.add_new_dcols_button.config(state="normal")
        self.add_new_pcols_button.config(state="normal")
        self.overwrite_details_button.config(state="normal")
        self.overwrite_parents_button.config(state="normal")
        self.confirm_button.config(state="normal")
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.extra_bindings(
            [
                ("begin_edit_cell", self.begin_edit_cell),
                ("end_edit_cell", self.end_edit_cell),
            ]
        )

    def disable_widgets(self):
        self.open_file_display.change_my_state("disabled")
        self.open_file_button.config(state="disabled")
        self.sheet_dropdown.config(state="disabled")
        self.select_sheet_button.config(state="disabled")
        self.selector.disable_me()
        self.add_new_rows_button.config(state="disabled")
        self.add_new_parent_ids_button.config(state="disabled")
        self.add_new_dcols_button.config(state="disabled")
        self.add_new_pcols_button.config(state="disabled")
        self.overwrite_details_button.config(state="disabled")
        self.overwrite_parents_button.config(state="disabled")
        self.confirm_button.config(state="disabled")
        self.sheetdisplay.disable_bindings()
        self.sheetdisplay.extra_bindings("unbind_all")
        self.update()

    def reset(self):
        self.try_to_close_wb()
        self.row_len = 0
        self.ic = None
        self.pcols = []
        self.C.new_sheet = []
        self.open_file_display.set_my_value("")
        self.sheet_dropdown["values"] = []
        self.sheet_dropdown.set("")
        self.select_sheet_button.config(state="disabled")
        self.selector.clear_displays()

    def _parent_write_enabled(self):
        return (
            self.add_new_rows_button.get_checked()
            or self.overwrite_parents_button.get_checked()
            or self.add_new_pcols_button.get_checked()
        )

    def _clear_parent_ids_if_no_parent_write(self):
        if self._parent_write_enabled():
            return
        self.add_new_parent_ids_button.set_checked(False)

    def _add_new_rows_pressed(self, event=None):
        # X_Checkbutton.B1 already toggled Add new rows on this click.
        if "normal" not in str(self.add_new_rows_button["state"]):
            return
        self._clear_parent_ids_if_no_parent_write()

    def _overwrite_parents_pressed(self, event=None):
        # X_Checkbutton.B1 already toggled Overwrite parents on this click.
        if "normal" not in str(self.overwrite_parents_button["state"]):
            return
        self._clear_parent_ids_if_no_parent_write()

    def _add_new_pcols_pressed(self, event=None):
        # X_Checkbutton.B1 already toggled Add new parent columns on this click.
        if "normal" not in str(self.add_new_pcols_button["state"]):
            return
        self._clear_parent_ids_if_no_parent_write()

    def _add_new_parent_ids_pressed(self, event=None):
        # X_Checkbutton.B1 already toggled Add new parent ids on this click.
        if "normal" not in str(self.add_new_parent_ids_button["state"]):
            return
        if not self.add_new_parent_ids_button.get_checked():
            return
        if self._parent_write_enabled():
            return
        self.overwrite_parents_button.set_checked(True)

    def confirm(self, event=None):
        self.add_new_rows = self.add_new_rows_button.get_checked()
        self.add_new_dcols = self.add_new_dcols_button.get_checked()
        self.add_new_pcols = self.add_new_pcols_button.get_checked()
        self.overwrite_details = self.overwrite_details_button.get_checked()
        self.overwrite_parents = self.overwrite_parents_button.get_checked()
        self.add_new_parent_ids = self.add_new_parent_ids_button.get_checked()
        self.ic = self.selector.get_id_col()
        self.pcols = self.selector.get_par_cols()
        self.flattened_pcols = self.flattened_selector.get_par_cols()
        self.format_selector_current = self.data_format_selector.format_selector_current()
        if not self.C.new_sheet:
            self.status.change_text("Open a file to load data")
            return
        self.row_len = len(max(self.C.new_sheet, key=len))
        if all(
            x is False
            for x in (
                self.add_new_rows,
                self.add_new_dcols,
                self.add_new_pcols,
                self.overwrite_details,
                self.overwrite_parents,
            )
        ):
            self.status.change_text("Select at least one option")
            return
        if self.data_format_selector.flattened and not self.flattened_pcols:
            self.status.change_text("Select hierarchy columns")
            return
        if self.format_selector_current == 0:
            if self.ic in set(self.pcols):
                self.status.change_text("ID column must be different to all parent columns")
                return
            if self.ic is None:
                self.status.change_text("Select an ID column")
                return
        self.result = True
        self.destroy()

    def cancel(self, event=None):
        self.USER_HAS_CLOSED_WINDOW()


class Get_Clipboard_Data_Popup(tk.Toplevel):
    def __init__(self, C, cols, row_len, theme="dark", idcol=None, parcols=None):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(
            self,
            C,
            f"{app_title} - Overwrite the current sheet using data from the clipboard",
            resizable=True,
        )
        # self.grid_columnconfigure(0,weight=1)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(2, weight=1)
        # self.grid_rowconfigure(2,weight=1,uniform="y")

        self.confirm_button = Button(self, text="Build tree", style="TF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="w", padx=10, pady=(20, 20))

        self.data_format_selector = DataFormatSelector(self, command=self.flattened_mode_toggle, theme=theme)
        self.data_format_selector.grid(row=1, column=0, padx=5, pady=5, sticky="nsew")

        self.selector = Id_Parent_Column_Selector(self)
        self.selector.set_columns(cols)
        self.selector.change_theme(theme)
        self.flattened_selector = Flattened_Column_Selector(self)
        self.flattened_selector.set_columns(cols)
        self.flattened_selector.change_theme(theme)

        self.sheetdisplay = Sheet(
            self,
            theme=theme,
            header_font=sheet_header_font,
            expand_sheet_if_paste_too_big=True,
        )
        self.selector.link_sheet(self.sheetdisplay)
        self.flattened_selector.link_sheet(self.sheetdisplay, self.data_format_selector)
        self.sheetdisplay.enable_bindings("all", "ctrl_select")
        self.sheetdisplay.extra_bindings(
            [
                ("begin_edit_cell", self.begin_edit_cell),
                ("end_edit_cell", self.end_edit_cell),
            ]
        )
        self.sheetdisplay.bind("<<SheetModified>>", self.sheet_modified)
        self.sheetdisplay.headers(newheaders=0)
        self.sheetdisplay.data_reference(newdataref=self.C.new_sheet, redraw=True)
        self.sheetdisplay.grid(row=0, column=1, rowspan=5, sticky="nswe")

        if idcol is not None and parcols is not None:
            self.selector.set_id_col(idcol)
            self.selector.set_par_cols(parcols)
        else:
            self.selector.detect_id_col()
            self.selector.detect_par_cols()

        self.keep_settings_row = Frame(self, theme=theme)
        self.keep_settings_row.grid(row=3, column=0, sticky="ew", padx=10, pady=(8, 8))
        self.keep_column_settings_button = X_Checkbutton(
            self.keep_settings_row,
            text="",
            style="Std.TButton",
            checked=True,
        )
        self.keep_column_settings_button.configure(width=0, padding=0)
        self.keep_column_settings_button.pack(side="right")
        self.keep_settings_label = Label(
            self.keep_settings_row,
            "Keep settings for matching columns",
            EF,
            theme=theme,
            anchor="w",
        )
        self.keep_settings_label.pack(side="left", fill="x", expand=True)
        self.keep_settings_label.bind("<Button-1>", self.keep_column_settings_button.B1)
        self.keep_settings_row.bind("<Button-1>", self.keep_column_settings_button.B1)
        self.status = Status_Bar(self, text="Select ID and Parent columns", theme=theme)
        self.status.grid(row=4, column=0, sticky="we")
        self.result = False
        self.ic = None
        self.pcols = []
        self.keep_column_settings = True
        self.bind("<Escape>", self.cancel)
        self.flattened_mode_toggle()
        show_toplevel_chores(self, height=600)

    def begin_edit_cell(self, event):
        self.unbind("<Escape>")
        return event.value

    def end_edit_cell(self, event):
        self.bind("<Escape>", self.cancel)

    def sheet_modified(self, event):
        self.C.new_sheet = self.sheetdisplay.MT.data
        self.sheetdisplay.refresh()
        if "move" in event.eventname and not row_move_kept_titles(event):
            self.selector.set_columns(self.C.new_sheet[0])
            self.flattened_selector.set_columns(self.C.new_sheet[0])
            self.selector.detect_id_col()
            self.selector.detect_par_cols()
        else:
            self.reset_selectors()
        self.sheetdisplay.focus_set()

    def reset_selectors(self, event=None):
        idcol = self.selector.get_id_col()
        parcols = self.selector.get_par_cols()
        ancparcols = self.flattened_selector.get_par_cols()
        self.selector.set_columns(self.C.new_sheet[0] if self.C.new_sheet else [])
        self.flattened_selector.set_columns(self.C.new_sheet[0] if self.C.new_sheet else [])
        try:
            if idcol is not None and self.C.new_sheet:
                self.selector.set_id_col(idcol)
        except Exception:
            pass
        try:
            if parcols and self.C.new_sheet:
                self.selector.set_par_cols(parcols)
        except Exception:
            pass
        try:
            if ancparcols and self.C.new_sheet:
                self.flattened_selector.set_par_cols(ancparcols)
        except Exception:
            pass

    def flattened_mode_toggle(self):
        if self.data_format_selector.flattened:
            self.selector.grid_forget()
            self.flattened_selector.grid(row=2, column=0, sticky="nsew")
        elif self.data_format_selector.format_selector_current() >= 5:
            self.selector.grid_forget()
            self.flattened_selector.grid_forget()
        else:
            self.flattened_selector.grid_forget()
            self.selector.grid(row=2, column=0, sticky="nsew")

    def confirm(self, event=None):
        self.ic = self.selector.get_id_col()
        self.pcols = self.selector.get_par_cols()
        self.flattened_pcols = self.flattened_selector.get_par_cols()
        self.flattened = self.data_format_selector.flattened
        self.format_selector_current = self.data_format_selector.format_selector_current()
        self.keep_column_settings = self.keep_column_settings_button.get_checked()
        self.C.new_sheet = self.sheetdisplay.get_sheet_data()
        if self.flattened:
            if not self.flattened_pcols:
                self.status.change_text("Select hierarchy columns")
                return
        elif self.format_selector_current == 0:
            if self.ic in set(self.pcols):
                self.status.change_text("ID column must be different to all parent columns")
                return
            if self.ic is None:
                self.status.change_text("Select an ID column")
                return
            if not self.pcols:
                self.status.change_text("Select parent columns")
                return
        self.result = True
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Ask_Confirm_Quit(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Quit")
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.action_label = Label(
            self,
            text="Save changes before closing?",
            font=EFB,
            theme=theme,
        )
        self.action_label.grid(row=0, column=0, sticky="w", pady=20, padx=20)

        self.button_frame = Frame(self, theme=theme)
        self.button_frame.grid(row=1, column=0, columnspan=2, sticky="e", padx=(20, 20), pady=(20, 20))
        self.button_frame.grid_rowconfigure(0, weight=True)

        self.save_button = Button(
            self.button_frame,
            text="Save",
            style="EF.Std.TButton",
            command=self.save,
        )
        self.save_button.grid(row=0, column=0, sticky="e", padx=(0, 20))

        self.dont_save_button = Button(
            self.button_frame,
            text="Discard",
            style="EF.Std.TButton",
            command=self.dont_save,
        )
        self.dont_save_button.grid(row=0, column=1, sticky="e", padx=(20, 10))

        self.cancel_button = Button(
            self.button_frame,
            text="Cancel",
            style="EF.Std.TButton",
            command=self.cancel,
        )
        self.cancel_button.grid(row=0, column=2, sticky="e", padx=(20, 0))

        self.bind("<Return>", self.save)
        self.bind("<Escape>", self.cancel)
        self.option = "cancel"
        show_toplevel_chores(self)

    def save(self, event=None):
        self.option = "save"
        self.destroy()

    def dont_save(self, event=None):
        self.option = "dont_save"
        self.destroy()

    def cancel(self, event=None):
        self.option = "cancel"
        self.destroy()


class Ask_Confirm(tk.Toplevel):
    def __init__(self, C, action, theme="dark", button_text="Confirm"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Confirm Action")
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.action_display = Display_Text(parent=self, text=action, theme=theme, bold=True)
        self.action_display.grid(row=0, column=0, sticky="nswe", pady=(20, 5), padx=30)
        self.action_display.config(height=75)
        self.button_frame = Frame(self, theme=theme)
        self.button_frame.grid(row=1, column=0, sticky="e", padx=20, pady=(10, 20))
        self.button_frame.grid_rowconfigure(0, weight=True)
        self.confirm_button = Button(self.button_frame, text=button_text, style="EF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=(10, 20))
        self.cancel_button = Button(self.button_frame, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=10)
        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        self.boolean = False
        self.action_display.place_cursor()
        show_toplevel_chores(self, width=600)

    def confirm(self, event=None):
        self.boolean = True
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Save_New_Version_Presave_Popup(tk.Toplevel):
    def __init__(self, C, file_location, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Save new version")
        self.grid_columnconfigure(1, weight=1)
        self.file_loc_label = Label(self, text="Your new version\nwill be saved here:", font=EF, theme=theme)
        self.file_loc_label.grid(row=0, column=0, sticky="nswe", padx=(20, 10))
        self.file_loc_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        self.file_loc_display.set_my_value(file_location)
        self.file_loc_display.grid(row=0, column=1, sticky="nswe", pady=(20, 0), padx=(0, 20))
        self.confirm_button = Button(
            self,
            text="Confirm",
            style="EF.Std.TButton",
            command=self.confirm,
        )
        self.confirm_button.grid(row=1, column=1, sticky="e", padx=20, pady=20)
        self.choose_loc_button = Button(
            self,
            text="Choose another location instead",
            style="EF.Std.TButton",
            command=self.choose_loc,
        )
        self.choose_loc_button.grid(row=2, column=1, sticky="e", padx=20, pady=(5, 20))
        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        self.result = False
        self.file_loc_display.place_cursor()
        show_toplevel_chores(self, width=600)

    def choose_loc(self, event=None):
        folder = os.path.normpath(filedialog.askdirectory(parent=self, title="Select a folder"))
        if folder == ".":
            return
        self.file_loc_display.set_my_value(folder)

    def confirm(self, event=None):
        self.result = os.path.normpath(self.file_loc_display.get_my_value())
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Save_New_Version_Postsave_Popup(tk.Toplevel):
    def __init__(self, C, file_location, filename, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", background=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Success! New version saved")
        self.grid_columnconfigure(1, weight=1)
        self.file_loc_label = Label(self, text="Your new version\nwas saved here:", font=EF, theme=theme)
        self.file_loc_label.grid(row=0, column=0, sticky="nswe", padx=(20, 10))
        self.file_loc_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        self.file_loc_display.set_my_value(file_location)
        self.file_loc_display.grid(row=0, column=1, sticky="nswe", pady=(20, 20), padx=(0, 20))
        self.file_name_label = Label(self, text="This is the\n filename:", font=EF, theme=theme)
        self.file_name_label.grid(row=1, column=0, sticky="nswe", padx=(20, 10))
        self.file_name_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        self.file_name_display.set_my_value(filename)
        self.file_name_display.grid(row=1, column=1, sticky="nswe", pady=(20, 20), padx=(0, 20))
        self.confirm_button = Button(self, text="Okay", style="EF.Std.TButton", command=self.cancel)
        self.confirm_button.grid(row=2, column=1, sticky="e", padx=20, pady=(0, 20))
        self.bind("<Return>", self.cancel)
        self.bind("<Escape>", self.cancel)
        self.result = False
        self.file_name_display.place_cursor()
        show_toplevel_chores(self, width=600)

    def cancel(self, event=None):
        self.destroy()


class Save_New_Version_Error_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", background=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Error locating folder")
        self.grid_columnconfigure(0, weight=1)
        self.info_label = Label(
            self,
            text="There was an error locating the saving folder. \n - Would you like to choose where to save a new version?",
            font=EF,
            theme=theme,
        )
        self.info_label.grid(row=0, column=0, sticky="nswe", padx=20, pady=20)
        self.confirm_button = Button(
            self, text="Choose where to save a new version", style="EF.Std.TButton", command=self.confirm
        )
        self.confirm_button.grid(row=1, column=0, columnspan=2, sticky="nswe", padx=20, pady=(0, 20))
        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        self.result = False
        show_toplevel_chores(self, width=600)

    def confirm(self, event=None):
        self.result = True
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Sort_Sheet_Popup(tk.Toplevel):
    def __init__(self, C, headers, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", background=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Sort sheet")
        self.grid_columnconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.sort_decision = {"type": None, "col": None, "order": None}

        self.order_label = Label(self, text="Order:", font=EF, theme=theme)
        self.order_label.grid(row=0, column=0, sticky="nswe", pady=(20, 5), padx=(50, 10))
        self.order_dropdown = Ez_Dropdown(self, EF)
        self.order_dropdown["values"] = ["ASCENDING", "DESCENDING"]
        self.order_dropdown.set_my_value("ASCENDING")
        self.order_dropdown.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 70))
        self.col_label = Label(self, text="Column:", font=EF, theme=theme)
        self.col_label.grid(row=1, column=0, sticky="nswe", pady=5, padx=(50, 10))
        self.col_dropdown = Ez_Dropdown(self, EF)
        self.col_dropdown["values"] = headers
        self.col_dropdown.set_my_value(headers[0])
        self.col_dropdown.grid(row=1, column=1, sticky="nswe", pady=5, padx=(0, 70))
        self.sort_by_col_button = Button(self, style="EF.Std.TButton", text="Sort by column", command=self.sort_by_col)
        self.sort_by_col_button.grid(row=2, column=1, sticky="nswe", pady=(15, 5), padx=70)
        self.divider = Frame(self)
        self.divider.config(bg=themes[theme].table_fg)
        self.divider.config(height=5)
        self.divider.grid(row=3, column=0, columnspan=2, padx=20, pady=(10, 15), sticky="ew")
        self.sort_by_tree_button = Button(
            self, style="EF.Std.TButton", text="Sort by tree walk", command=self.sort_by_tree
        )
        self.sort_by_tree_button.grid(row=4, column=1, sticky="nswe", pady=(20, 20), padx=70)
        self.bind("<Escape>", self.go_back)
        self.order_dropdown.bind("<<ComboboxSelected>>", lambda event: self.focus_set())
        self.col_dropdown.bind("<<ComboboxSelected>>", lambda event: self.focus_set())
        show_toplevel_chores(self, width=600)

    def sort_by_col(self, event=None):
        self.sort_decision = {
            "type": "by column",
            "col": self.col_dropdown.get_my_value(),
            "order": self.order_dropdown.get_my_value(),
        }
        self.destroy()

    def sort_by_tree(self, event=None):
        self.sort_decision["type"] = "by tree"
        self.destroy()

    def go_back(self, event=None):
        self.destroy()


class Edit_Detail_Text_Popup(tk.Toplevel):
    def __init__(self, C, ID, column, current_detail, validation_values=None, set_value=None, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Edit cell")
        if validation_values is None:
            validation_values = []
        self.grid_columnconfigure(1, weight=1)
        self.id_label = Label(self, text="ID:", font=EF, theme=theme)
        self.id_label.grid(row=0, column=0, sticky="nswe", padx=20)
        self.id_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        self.id_display.set_my_value(ID)
        self.id_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.col_label = Label(self, text="Column:", font=EF, theme=theme)
        self.col_label.grid(row=2, column=0, sticky="nswe", padx=20)
        self.col_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        self.col_display.set_my_value(column)
        self.col_display.grid(row=2, column=1, sticky="nswe", pady=5, padx=(0, 20))

        self.bf = Frame(self, theme=theme)
        self.bf.grid(row=4, column=1, sticky="e")
        if validation_values:
            self.validation_dropdown = Ez_Dropdown(self, font=EF)
            self.validation_dropdown["values"] = validation_values
            if set_value is not None:
                self.validation_dropdown.set_my_value(set_value)
            else:
                self.validation_dropdown.set_my_value(validation_values[0])
            self.validation_dropdown.grid(row=3, column=0, columnspan=2, sticky="nswe", padx=20, pady=10)
            self.validation_dropdown.bind("<<ComboboxSelected>>", lambda focus: self.focus_set())
            width_ = 620
            self.confirm_button = Button(self.bf, text="Save", style="EF.Std.TButton", command=self.confirm_validation)
            self.bind("<Return>", self.confirm_validation)
        else:
            self.grid_rowconfigure(3, weight=1)
            self.text_widget = Wrapped_Text_With_Find_And_Yscroll(self, current_detail, "normal", 15, theme=theme)
            self.text_widget.grid(row=3, column=0, sticky="nswe", columnspan=2)
            width_ = 800
            self.confirm_button = Button(self.bf, text="Save", style="EF.Std.TButton", command=self.confirm_normal)
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=20, pady=20)
        self.cancel_button = Button(self.bf, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=20, pady=20)
        self.result = False
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(
            self,
            width=width_,
            focus=None if validation_values else self.text_widget.place_cursor,
        )

    def confirm_normal(self, event=None):
        self.result = True
        self.saved_string = self.text_widget.get_my_value().rstrip()
        self.destroy()

    def confirm_validation(self, event=None):
        self.result = True
        self.saved_string = self.validation_dropdown.get_my_value()
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


def new_id_and_treeview_label(
    allow_spaces_ids: bool,
    label_is_id: bool,
    id_value: str,
    label_value: str = "",
) -> tuple[str, str]:
    result = id_value if allow_spaces_ids else "".join(id_value.strip().split())
    return result, result if label_is_id else label_value


class Add_Top_Id_Popup(tk.Toplevel):
    def __init__(self, C, sheet_selection, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Add top ID")
        self.grid_columnconfigure(1, weight=1)
        self.id_name_label = Label(self, text="ID name:", font=EF, theme=theme)
        self.id_name_label.grid(row=0, column=0, sticky="nswe", padx=20)
        self.id_name_display = Entry_With_Scrollbar(self, theme=theme)
        self.id_name_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.id_tv_label = Label(self, text="ID Treeview Label:", font=EF, theme=theme)
        self.id_tv_display = Entry_With_Scrollbar(self, theme=theme)
        if self.C.tv_label_col != self.C.ic:
            self.id_tv_label.grid(row=1, column=0, sticky="nswe", padx=20)
            self.id_tv_display.grid(row=1, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.enter_sheet_sel_button = Button(
            self,
            text="Enter current sheet selection",
            style="EF.Std.TButton",
            command=self.enter_sheet_sel,
        )
        self.enter_sheet_sel_button.grid(row=2, column=1, sticky="e", padx=(0, 20), pady=5)
        if not sheet_selection:
            self.enter_sheet_sel_button.config(state="disabled")
        else:
            self.sheet_sel = sheet_selection

        self.bf = Frame(self, theme=theme)
        self.bf.grid(row=3, column=0, columnspan=2, sticky="e")

        self.confirm_button = Button(self.bf, text="Add", style="EF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=(0, 20), pady=(30, 20))
        self.cancel_button = Button(self.bf, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=(0, 20), pady=(30, 20))

        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        self.result = False
        show_toplevel_chores(self, width=600, focus=self.id_name_display.place_cursor)

    def confirm(self, event=None):
        self.result, self.id_label = new_id_and_treeview_label(
            self.C.allow_spaces_ids_var,
            self.C.tv_label_col == self.C.ic,
            self.id_name_display.get_my_value(),
            self.id_tv_display.get_my_value(),
        )
        self.destroy()

    def enter_sheet_sel(self, event=None):
        self.id_name_display.set_my_value(self.sheet_sel)
        if self.C.tv_label_col != self.C.ic:
            detail = self.C.sheet.MT.data[self.C.rns[self.sheet_sel.lower()]][self.C.tv_label_col]
            ni = detail.find("\n")
            if ni == -1:
                self.id_tv_display.set_my_value(detail)
            else:
                self.id_tv_display.set_my_value(detail[:ni])

    def cancel(self, event=None):
        self.destroy()


class Add_Child_Or_Sibling_Id_Popup(tk.Toplevel):
    def __init__(self, C, chld_or_sib, desired_parent, sheet_selection, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", background=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(
            self, C, f"{app_title} - Add sibling ID" if chld_or_sib == "sibling" else f"{app_title} - Add child ID"
        )
        self.grid_columnconfigure(1, weight=1)
        self.parent_label = Label(self, text="Parent:", font=EF, theme=theme)
        self.parent_label.grid(row=0, column=0, sticky="nswe", padx=20)
        self.parent_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        if desired_parent:
            self.parent_display.set_my_value(desired_parent)
        else:
            self.parent_display.set_my_value("** No parent - Top ID **")
        self.parent_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.id_name_label = Label(self, text="ID name:", font=EF, theme=theme)
        self.id_name_label.grid(row=1, column=0, sticky="nswe", padx=20)
        self.id_name_display = Entry_With_Scrollbar(self, theme=theme)
        self.id_name_display.grid(row=1, column=1, sticky="nswe", pady=(5, 10), padx=(0, 20))
        self.id_tv_label = Label(self, text="ID Treeview Label:", font=EF, theme=theme)
        self.id_tv_display = Entry_With_Scrollbar(self, theme=theme)
        if self.C.tv_label_col != self.C.ic:
            self.id_tv_label.grid(row=2, column=0, sticky="nswe", padx=20)
            self.id_tv_display.grid(row=2, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.enter_sheet_sel_button = Button(
            self,
            text="Enter current sheet selection",
            style="EF.Std.TButton",
            command=self.enter_sheet_sel,
        )
        self.enter_sheet_sel_button.grid(row=3, column=1, sticky="e", padx=(0, 20), pady=5)
        if not sheet_selection:
            self.enter_sheet_sel_button.config(state="disabled")
        else:
            self.sheet_sel = sheet_selection

        self.bf = Frame(self, theme=theme)
        self.bf.grid(row=4, column=0, columnspan=2, sticky="e")

        self.confirm_button = Button(self.bf, text="Add", style="EF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="nswe", padx=(0, 20), pady=(30, 20))
        self.cancel_button = Button(self.bf, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="nswe", padx=(0, 20), pady=(30, 20))

        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        self.result = False
        show_toplevel_chores(self, width=600, focus=self.id_name_display.place_cursor)

    def confirm(self, event=None):
        self.result, self.id_label = new_id_and_treeview_label(
            self.C.allow_spaces_ids_var,
            self.C.tv_label_col == self.C.ic,
            self.id_name_display.get_my_value(),
            self.id_tv_display.get_my_value(),
        )
        self.destroy()

    def enter_sheet_sel(self, event=None):
        self.id_name_display.set_my_value(self.sheet_sel)
        if self.C.tv_label_col != self.C.ic:
            detail = self.C.sheet.MT.data[self.C.rns[self.sheet_sel.lower()]][self.C.tv_label_col]
            ni = detail.find("\n")
            if ni == -1:
                self.id_tv_display.set_my_value(detail)
            else:
                self.id_tv_display.set_my_value(detail[:ni])

    def cancel(self, event=None):
        self.destroy()


class Edit_Validation_Popup(tk.Toplevel):
    def __init__(self, C, colname, validation, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Edit validation")
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.validation_display = Sheet(
            self,
            name="validation",
            auto_resize_row_index=True,
            header=[f"Valid {colname} values:"],
            header_font=sheet_header_font,
            theme=theme,
            paste_can_expand_y=True,
        )
        if validation:
            self.validation_display.data = [[v] for v in validation]
        self.validation_display.insert_rows(100, create_selections=False)
        self.validation_display.enable_bindings("all", "ctrl_select")
        self.validation_display.disable_bindings(
            "insert_columns",
            "delete_columns",
        )
        self.validation_display.set_all_cell_sizes_to_text()
        self.validation_display.grid(row=0, column=0, sticky="nswe", pady=(0, 20))
        self.button_frame = Frame(self, theme=theme)
        self.button_frame.grid(row=1, column=0, columnspan=2, sticky="e")
        self.button_frame.grid_rowconfigure(0, weight=1)
        self.confirm_button = Button(
            self.button_frame,
            text=" Save validation ",
            style="EF.Std.TButton",
            command=self.confirm,
        )
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=(20, 10), pady=(0, 20))
        self.cancel_button = Button(self.button_frame, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=(10, 20), pady=(0, 20))
        self.new_validation = None
        self.validation_display.select_cell(0, 0)
        show_toplevel_chores(self, 600, 500, focus=self.validation_display)

    def confirm(self, event=None):
        self.new_validation = list(filter(None, (row[0] for row in self.validation_display.data)))
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Rename_Column_Popup(tk.Toplevel):
    def __init__(self, C, current_col_name, type_of_col, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"Rename {type_of_col} column")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(2, weight=1)
        self.col_label = Label(self, text="Current column\nname:", font=EF, theme=theme)
        self.col_label.grid(row=0, column=0, sticky="nswe", padx=20)
        self.col_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        self.col_display.set_my_value(current_col_name)
        self.col_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.new_name_label = Label(self, text="New column\nname:", font=EF, theme=theme)
        self.new_name_label.grid(row=1, column=0, sticky="nswe", padx=20)
        self.new_name_display = Entry_With_Scrollbar(self, theme=theme)
        self.new_name_display.grid(row=1, column=1, sticky="nswe", pady=5, padx=(0, 20))
        self.button_frame = Frame(self, theme=theme)
        self.button_frame.grid(row=2, column=0, columnspan=2, sticky="e")
        self.button_frame.grid_rowconfigure(0, weight=1)
        self.confirm_button = Button(self.button_frame, text="Confirm", style="EF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=(20, 10), pady=(10, 20))
        self.cancel_button = Button(self.button_frame, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=(10, 20), pady=(10, 20))
        self.result = False
        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width=600, focus=self.new_name_display.place_cursor)

    def confirm(self, event=None):
        if self.C.allow_spaces_columns_var:
            self.result = self.new_name_display.get_my_value()
        else:
            self.result = "".join(self.new_name_display.get_my_value().strip().split())
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Add_Hierarchy_Column_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Add Hierarchy Column")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.hier_name_label = Label(self, text="New hierarchy\nname:", font=EF, theme=theme)
        self.hier_name_label.grid(row=0, column=0, sticky="nswe", padx=20)
        self.hier_name_display = Entry_With_Scrollbar(self, theme=theme)
        self.hier_name_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.button_frame = Frame(self, theme=theme)
        self.button_frame.grid(row=1, column=1, sticky="nse")
        self.button_frame.grid_rowconfigure(0, weight=1)
        self.confirm_button = Button(
            self.button_frame,
            text="Add Hierarchy Column",
            style="EF.Std.TButton",
            command=self.confirm,
        )
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=(20, 10), pady=(10, 20))
        self.cancel_button = Button(self.button_frame, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=(10, 20), pady=(10, 20))
        self.result = False
        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width=600, focus=self.hier_name_display.place_cursor)

    def confirm(self, event=None):
        if self.C.allow_spaces_columns_var:
            self.result = self.hier_name_display.get_my_value()
        else:
            self.result = "".join(self.hier_name_display.get_my_value().strip().split())
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Add_Detail_Column_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Add Detail Column")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.detail_name_label = Label(self, text="New detail\ncolumn name:", font=EF, theme=theme)
        self.detail_name_label.grid(row=0, column=0, sticky="nswe", padx=20, pady=(20, 5))
        self.detail_name_display = Entry_With_Scrollbar(self, theme=theme)
        self.detail_name_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.button_frame = Frame(self, theme=theme)
        self.button_frame.grid(row=1, column=1, sticky="nse")
        self.button_frame.grid_rowconfigure(0, weight=1)
        self.confirm_button = Button(
            self.button_frame,
            text="Add Detail Column",
            style="EF.Std.TButton",
            command=self.confirm,
        )
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=(20, 10), pady=(10, 20))
        self.cancel_button = Button(self.button_frame, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=(10, 20), pady=(10, 20))
        self.result = False
        self.type_ = "Text"
        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width=600, focus=self.detail_name_display.place_cursor)

    def confirm(self, event=None):
        if self.C.allow_spaces_columns_var:
            self.result = self.detail_name_display.get_my_value()
        else:
            self.result = "".join(self.detail_name_display.get_my_value().strip().split())
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Fill_Column_Popup(tk.Toplevel):
    def __init__(
        self,
        C,
        headers,
        hier_names,
        current_hier,
        detail_names,
        target_name,
        selection_filters,
        id_name,
        theme="dark",
    ):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Fill column", resizable=True)
        self.theme = theme
        self.headers = list(headers)
        self.selection_filters = selection_filters
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.textbox = Working_Text(self, wrap="word", font=EF, theme=theme)
        self.textbox.config(width=48, height=22)
        self.textbox.grid(row=0, column=0, sticky="nswe", padx=(20, 8), pady=(20, 8))
        self.canvas = tk.Canvas(
            self,
            width=440,
            highlightthickness=0,
            bg=themes[theme].top_left_bg,
        )
        self.canvas.grid(row=0, column=1, sticky="nswe", pady=(12, 8))
        self.options_scroll = Scrollbar(self, self.canvas.yview, "vertical", self.canvas)
        self.options_scroll.grid(row=0, column=2, sticky="ns", padx=(0, 12), pady=(12, 8))
        self.opts = Frame(self.canvas, theme=theme)
        self.opts_window = self.canvas.create_window((0, 0), window=self.opts, anchor="nw")
        self.opts.bind("<Configure>", self._options_configured)
        self.canvas.bind("<Configure>", self._canvas_configured)
        self.opts.grid_columnconfigure(0, weight=1)

        row = 0
        self._section(row, "Column", top=16)
        row += 1
        self.target = self._dropdown(row, detail_names, target_name)
        row += 1
        self._rule(row)
        row += 1
        self._section(row, "Which cells to fill")
        row += 1
        self.emptiness = self._dropdown(row, CELL_CHOICES, CELL_CHOICES[0])
        row += 1
        self.tagged = self._check(row, "Only Tagged")
        if selection_filters:
            row += 1
            self.selected = self._check(row, "Only Selected")
        row += 1
        self._rule(row)
        row += 1
        self._hint(row, "Optional column for filtering by cell contents.")
        row += 1
        match_start = id_name if id_name in self.headers else self.headers[0]
        self.match_column = self._dropdown(row, self.headers, match_start)
        row += 1
        self.cell_starts = self._check(row, "Cell starts with", with_entry=True, entry_width=16)
        row += 1
        self.cell_contains = self._check(row, "Cell contains", with_entry=True, entry_width=16)
        row += 1
        self.cell_ends = self._check(row, "Cell ends with", with_entry=True, entry_width=16)
        row += 1
        self.cell_exact = self._check(row, "Cell is exactly", with_entry=True, entry_width=16)
        row += 1
        self._rule(row)
        row += 1
        self._hint(row, "The options here use this parent column:")
        row += 1
        self.filter_hier = self._dropdown(row, hier_names, current_hier)
        self.filter_hier.grid_configure(pady=(0, 23))
        row += 1
        self.tree_place = self._dropdown(row, TREE_PLACE_CHOICES, TREE_PLACE_CHOICES[0])
        row += 1
        self.in_hierarchy = self._check(row, "In this hierarchy")
        row += 1
        self.depth_on = self._check(row, "Depth equals", with_entry=True)
        self.depth_entry = self.depth_on.entry
        if selection_filters:
            row += 1
            self.descendants = self._check(row, "Descendants of selection")
            row += 1
            self.same_level = self._check(row, "Same level as selection")
        row += 1
        self._rule(row)
        row += 1

        self._section(row, "Add words")
        row += 1
        self._hint(
            row,
            "Adding items using the options below will insert a token that will be replaced with the text the token represents.",
        )
        row += 1
        self._hint(row, "This dropdown chooses which hierarchy the following adds use upon pressing fill.")
        row += 1
        self.fill_hier = self._dropdown(row, hier_names, current_hier)
        row += 1
        self._rule(row)
        row += 1
        self._caption(row, "Insert an ID or a cell")
        row += 1
        self._hint(row, "Choose where to look, what to copy, and then press Add.")
        row += 1
        self.who = self._dropdown(row, WHO_CHOICES, WHO_CHOICES[0])
        self.who.grid_configure(pady=(0, 18))
        row += 1
        self._hint(row, "Choose a column to copy from.")
        row += 1
        self.column = self._dropdown(row, self.headers, self.headers[0])
        row += 1
        self._add_button(row, self.add_column)
        row += 1
        self._rule(row)
        row += 1
        self._caption(row, "Insert label, depth, or path")
        row += 1
        self.tree_field = self._dropdown(row, TREE_FIELDS, TREE_FIELDS[0])
        row += 1
        self._hint(
            row,
            "Depth inserts an item's current depth, 1 being a top/root. "
            "Path is the names from the top down, such as Animals > Cats > Lion.",
        )
        row += 1
        self._add_button(row, self.add_tree_field)

        self._bind_wheel(self.canvas)
        self._bind_wheel(self.opts)

        self.error_label = Label(self, text="", font=BF, theme=theme, anchor="w")
        self.error_label.config(wraplength=920)
        self.error_label.grid(row=1, column=0, columnspan=3, sticky="ew", padx=20)
        self.button_frame = Frame(self, theme=theme)
        self.button_frame.grid(row=2, column=0, columnspan=3, sticky="ew")
        self.button_frame.grid_columnconfigure(0, weight=1)
        self.filling = Label(
            self.button_frame,
            text="Text written into the text box above will be written into the column's cells.",
            font=BF,
            theme=theme,
            anchor="w",
        )
        self.filling.config(wraplength=620)
        self.filling.grid(row=0, column=0, sticky="w", padx=(20, 12), pady=(8, 16))
        Button(self.button_frame, text="Fill column", style="EF.Std.TButton", command=self.confirm).grid(
            row=0, column=1, sticky="e", padx=(8, 10), pady=(8, 16)
        )
        Button(self.button_frame, text="Cancel", style="EF.Std.TButton", command=self.cancel).grid(
            row=0, column=2, sticky="e", padx=(10, 20), pady=(8, 16)
        )
        self.result = None
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width=980, height=640, focus=self.textbox)

    def _section(self, row, text, top=8):
        Label(self.opts, text, TF, theme=self.theme, anchor="center").grid(
            row=row, column=0, sticky="ew", padx=18, pady=(top, 8)
        )

    def _caption(self, row, text):
        Label(self.opts, text, EFB, theme=self.theme, anchor="center").grid(
            row=row, column=0, sticky="ew", padx=18, pady=(12, 4)
        )

    def _hint(self, row, text):
        label = Label(self.opts, text, BF, theme=self.theme, anchor="w")
        label.config(wraplength=390, justify="left")
        label.grid(row=row, column=0, sticky="ew", padx=18, pady=(0, 6))
        return label

    def _rule(self, row):
        ttk.Separator(self.opts, orient="horizontal").grid(row=row, column=0, sticky="ew", padx=22, pady=(16, 12))

    def _dropdown(self, row, values, current):
        dropdown = Ez_Dropdown(self.opts, font=BF, width_=32)
        dropdown["values"] = values
        dropdown.set_my_value(current)
        dropdown.grid(row=row, column=0, sticky="ew", padx=18, pady=(0, 6))
        return dropdown

    def _add_button(self, row, command):
        Button(self.opts, text="Add", style="BF.Std.TButton", command=command).grid(
            row=row, column=0, sticky="e", padx=18, pady=(4, 14)
        )

    def _check(self, row, text, with_entry=False, entry_width=8):
        frame = Frame(self.opts, theme=self.theme)
        frame.grid(row=row, column=0, sticky="ew", padx=18, pady=8)
        button = X_Checkbutton(frame, text="", style="Std.TButton")
        button.configure(width=0, padding=0)
        button.pack(side="right")
        entry = None
        if with_entry:
            entry = Normal_Entry(frame, font=EF, theme=self.theme, width_=entry_width)
            entry.config(
                highlightthickness=1,
                highlightbackground=themes[self.theme].table_fg,
                highlightcolor=themes[self.theme].table_fg,
            )
            entry.pack(side="right", padx=(12, 12))
        label = Label(frame, text, EF, theme=self.theme, anchor="w")
        label.pack(side="left", fill="x", expand=True)
        label.bind("<Button-1>", button.B1)
        frame.bind("<Button-1>", button.B1)
        button.entry = entry
        return button

    def _options_configured(self, event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _canvas_configured(self, event):
        self.canvas.itemconfig(self.opts_window, width=event.width)

    def _bind_wheel(self, widget):
        widget.bind("<MouseWheel>", self._on_wheel, add="+")
        widget.bind("<Button-4>", self._on_wheel, add="+")
        widget.bind("<Button-5>", self._on_wheel, add="+")
        for child in widget.winfo_children():
            self._bind_wheel(child)

    def _on_wheel(self, event):
        number = getattr(event, "num", None)
        if number == 4:
            self.canvas.yview_scroll(-3, "units")
        elif number == 5:
            self.canvas.yview_scroll(3, "units")
        else:
            delta = getattr(event, "delta", 0) or 0
            if delta:
                direction = -1 if delta > 0 else 1
                self.canvas.yview_scroll(direction * max(1, abs(delta) // 120), "units")
        return "break"

    def _insert(self, body):
        with suppress(tk.TclError):
            self.textbox.delete("sel.first", "sel.last")
        self.textbox.insert(tk.INSERT, "{" + body + "}")
        self.textbox.focus_set()

    def add_column(self, event=None):
        # Index 0 is the ID sentinel, even when a header has the same text.
        self._insert(inserted_column_token(self.who.get_my_value(), self.column.get_my_value(), self.headers))

    def add_tree_field(self, event=None):
        self._insert(inserted_tree_field(self.tree_field.get_my_value()))

    def _show_error(self, msg):
        self.error_label.config(text=msg, foreground="red")

    def confirm(self, event=None):
        self.error_label.config(text="")
        template = self.textbox.get("1.0", "end-1c")
        _, err = parse_template(template, self.headers)
        if err:
            self._show_error(err)
            return
        depth = None
        if self.depth_on.get_checked():
            depth = ascii_int(self.depth_entry.get().strip())
            if depth is None or depth < 1:
                self._show_error("Depth must be a whole number starting at 1")
                return
        ok, starts_with = self._checked_match(self.cell_starts)
        if not ok:
            return
        ok, contains = self._checked_match(self.cell_contains)
        if not ok:
            return
        ok, ends_with = self._checked_match(self.cell_ends)
        if not ok:
            return
        ok, exact = self._checked_match(self.cell_exact)
        if not ok:
            return
        self.result = {
            "template": template,
            "emptiness": CELL_EMPTINESS[self.emptiness.get_my_value()],
            "tree_place": TREE_PLACE[self.tree_place.get_my_value()],
            "in_hierarchy": self.in_hierarchy.get_checked(),
            "depth": depth,
            "tagged": self.tagged.get_checked(),
            "selected": self.selection_filters and self.selected.get_checked(),
            "descendants": self.selection_filters and self.descendants.get_checked(),
            "same_level": self.selection_filters and self.same_level.get_checked(),
            "fill_hier": self.fill_hier.get_my_value(),
            "filter_hier": self.filter_hier.get_my_value(),
            "target": self.target.get_my_value(),
            "match_column": self.match_column.get_my_value(),
            "starts_with": starts_with,
            "contains": contains,
            "ends_with": ends_with,
            "exact": exact,
        }
        self.destroy()

    def _checked_match(self, check) -> tuple[bool, str | None]:
        if not check.get_checked():
            return True, None
        text = check.entry.get().strip()
        if text == "":
            self._show_error("Enter the text to match")
            return False, None
        return True, text

    def cancel(self, event=None):
        self.destroy()


class Rename_Id_Popup(tk.Toplevel):
    def __init__(self, C, ID, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Rename ID")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(2, weight=1)
        self.id_label = Label(self, text="Current ID\nname:", font=EF, theme=theme)
        self.id_label.grid(row=0, column=0, sticky="nswe", padx=20)
        self.id_display = Readonly_Entry_With_Scrollbar(self, theme=theme)
        self.id_display.set_my_value(ID)
        self.id_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.new_name_label = Label(self, text="New ID\nname:", font=EF, theme=theme)
        self.new_name_label.grid(row=1, column=0, sticky="nswe", padx=20)
        self.new_name_display = Entry_With_Scrollbar(self, theme=theme)
        self.new_name_display.grid(row=1, column=1, sticky="nswe", pady=5, padx=(0, 20))

        self.bf = Frame(self, theme=theme)
        self.bf.grid(row=2, column=0, columnspan=2, sticky="e")

        self.confirm_button = Button(self.bf, text="Rename", style="EF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=20, pady=(20, 20))
        self.cancel_button = Button(self.bf, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=20, pady=(20, 20))

        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        self.result = False
        show_toplevel_chores(self, width=600, focus=self.new_name_display.place_cursor)

    def confirm(self, event=None):
        if self.C.allow_spaces_ids_var:
            self.result = self.new_name_display.get_my_value()
        else:
            self.result = "".join(self.new_name_display.get_my_value().strip().split())
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Enter_Sheet_Name_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Enter sheet name")
        self.grid_columnconfigure(1, weight=1)
        self.sheet_name_label = Label(self, text="New sheet\nname:", font=EF, theme=theme)
        self.sheet_name_label.grid(row=0, column=0, sticky="nswe", padx=20)
        self.sheet_entry = Entry_With_Scrollbar(self, theme=theme)
        self.sheet_entry.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))

        self.bf = Frame(self, theme=theme)
        self.bf.grid(row=1, column=0, columnspan=2, sticky="e")

        self.confirm_button = Button(self.bf, text="Confirm", style="EF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=20, pady=(20, 20))
        self.cancel_button = Button(self.bf, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=20, pady=(20, 20))

        self.bind("<Return>", self.confirm)
        self.bind("<Escape>", self.cancel)
        self.result = False
        show_toplevel_chores(self, width=600, focus=self.sheet_entry.place_cursor)

    def confirm(self, event=None):
        self.result = self.sheet_entry.get_my_value()
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Error(tk.Toplevel):
    def __init__(self, C, msg, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Error")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.errorlabel = Label(self, text="Error\nmessage:", font=ERR_ASK_FNT, theme=theme)
        self.errorlabel.config(background="red", foreground="white")
        self.errorlabel.grid(row=0, column=0, sticky="nswe", pady=(20, 5), padx=20)
        self.error_display = Display_Text(parent=self, text=msg, theme=theme, bold=True)
        self.error_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.error_display.config(height=75)
        self.confirm_button = Button(self, text="Okay", style="EF.Std.TButton", command=self.cancel)
        self.confirm_button.grid(row=1, column=1, sticky="e", padx=20, pady=(10, 20))
        self.bind("<Return>", self.cancel)
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width=600)

    def cancel(self, event=None):
        self.destroy()


class Error_Sheet(tk.Toplevel):
    def __init__(self, C, sheet_data, theme="dark", highlight_rows=None):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Error")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.errorlabel = Label(self, text="Error\nmessage:", font=EF, theme=theme)
        self.errorlabel.config(background="red", foreground="white")
        self.errorlabel.grid(row=0, column=0, sticky="nswe", pady=(20, 5), padx=20)
        self.error_display = Sheet(
            self,
            theme=theme,
            headers=["To Find (items listed in lower case)", "Replace With"],
            header_font=sheet_header_font,
            data=sheet_data,
            outline_thickness=0,
        )
        self.error_display.grid(row=0, column=1, sticky="nswe", pady=(20, 5), padx=(0, 20))
        self.error_display.enable_bindings(
            "single",
            "copy",
            "drag_select",
            "column_width_resize",
            "double_click_column_resize",
            "row_height_resize",
            "double_click_row_resize",
            "row_width_resize",
            "row_select",
            "arrowkeys",
            "find",
        )
        self.error_display.column_width(column=0, width="text", only_set_if_too_small=False, redraw=False)
        self.error_display.highlight_rows(rows=highlight_rows, bg="#fc8c55", fg="black")
        self.confirm_button = Button(self, text="Okay", style="EF.Std.TButton", command=self.cancel)
        self.confirm_button.grid(row=1, column=1, sticky="e", padx=20, pady=(10, 20))
        self.bind("<Return>", self.cancel)
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, 600, 420)

    def cancel(self, event=None):
        self.destroy()


class Treeview_Id_Finder(tk.Toplevel):
    def __init__(self, C, hiers, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - ID is in multiple hierarchies")
        self.GO = False
        self.selected = 0
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        self.dd_1 = Ez_Dropdown(self, EF)
        self.dd_1["values"] = hiers
        self.dd_1.set_my_value(hiers[0])
        self.dd_1.grid(row=0, column=0, columnspan=2, sticky="nswe", padx=20, pady=(20, 5))

        self.bf = Frame(self, theme=theme)
        self.bf.grid(row=1, column=1, sticky="e")

        self.confirm_button = Button(self.bf, text="Go to hierarchy", style="EF.Std.TButton", command=self.confirm)
        self.confirm_button.grid(row=0, column=0, sticky="e", padx=20, pady=(20, 20))
        self.cancel_button = Button(self.bf, text="Cancel", style="EF.Std.TButton", command=self.cancel)
        self.cancel_button.grid(row=0, column=1, sticky="e", padx=20, pady=(20, 20))

        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width=400)

    def confirm(self, event=None):
        self.selected = self.dd_1.displayed.get()
        self.GO = True
        self.destroy()

    def cancel(self, event=None):
        self.destroy()


class Text_Popup(tk.Toplevel):
    def __init__(
        self,
        C,
        text,
        width_=800,
        height_=600,
        theme="dark",
        use_entry_bg=False,
        wrap="none",
        show_finder=True,
        heading="",
    ):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title}")
        self.theme = theme
        self.word = ""
        self.find_results = []
        self.results_number = 0
        self.addon = ""
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        if show_finder:
            self.find_frame = Frame(self, theme=theme)
            self.find_frame.grid(row=0, column=0, columnspan=2, sticky="nswe")
            self.search_button = Button(self.find_frame, text=" Find:", command=self.find)
            self.search_button.pack(side="left", fill="x")
            self.find_window = Normal_Entry(self.find_frame, font=BF, theme=theme)
            self.find_window.bind("<Return>", self.find)
            self.find_window.pack(side="left", fill="x", expand=True)
            self.find_reset_button = Button(self.find_frame, text="X", command=self.find_reset)
            self.find_reset_button.pack(side="left", fill="x")
            self.find_results_label = Label(self.find_frame, "0/0", BF, theme=theme)
            self.find_results_label.pack(side="left", fill="x")
            self.find_up_button = Button(self.find_frame, text="▲", command=self.find_up)
            self.find_up_button.pack(side="left", fill="x")
            self.find_down_button = Button(self.find_frame, text="▼", command=self.find_down)
            self.find_down_button.pack(side="left", fill="x")
        if heading:
            self.heading_label = Label(self, text=f"{heading}", font=EF, theme=theme)
            self.heading_label.grid(row=1, column=0, columnspan=2, sticky="we")
        self.textbox = Working_Text(
            self,
            wrap=wrap,
            theme=theme,
            use_entry_bg=use_entry_bg,
            override_bg=None,
        )
        self.yscrollb = Scrollbar(self, self.textbox.yview, "vertical", self.textbox)
        self.xscrollb = Scrollbar(self, self.textbox.xview, "horizontal", self.textbox)
        self.textbox.delete(1.0, "end")
        self.textbox.insert(1.0, text)
        self.textbox.config(state="disabled")
        self.textbox.grid(row=2, column=0, padx=(5, 0), sticky="nswe")
        self.yscrollb.grid(row=2, column=1, sticky="nswe")
        if wrap == "none":
            self.xscrollb.grid(row=3, column=0, columnspan=2, sticky="nswe")
        self.buttonframe = Frame(self, theme=theme)
        self.buttonframe.grid(row=4, column=0, columnspan=2, sticky="nswe")
        self.copy_text_button = Button(
            self.buttonframe,
            text="Copy",
            style="EF.Std.TButton",
            command=lambda: self.copy_text(text),
        )
        self.copy_text_button.pack(side="right", fill="x", padx=20, pady=20)
        self.save_text_button = Button(
            self.buttonframe,
            text="Save as",
            style="EF.Std.TButton",
            command=lambda: self.save_text(text),
        )
        self.save_text_button.pack(side="right", fill="x", padx=20, pady=20)
        self.cancel_button = Button(
            self.buttonframe,
            text="Done",
            style="EF.Std.TButton",
            command=self.cancel,
        )
        self.cancel_button.pack(side="right", fill="x", padx=20, pady=20)
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width_, height_)

    def copy_text(self, text):
        to_clipboard(self, text)

    def save_text(self, text):
        newfile = filedialog.asksaveasfilename(
            parent=self,
            title="Save as",
            filetypes=[("Text File", ".txt"), ("CSV File", ".csv")],
            defaultextension=".txt",
            confirmoverwrite=True,
        )
        if not newfile:
            return
        newfile = os.path.normpath(newfile)
        if not newfile.lower().endswith((".csv", ".txt")):
            Error(self, "Can only save .csv/.txt files", theme=self.theme)
            self.grab_set()
            return
        try:
            with open(newfile, "w") as fh:
                fh.writelines(text)
        except Exception:
            Error(self, "Error saving file", theme=self.theme)
            self.grab_set()
            return

    def find(self, event=None):
        self.find_reset(True)
        self.word = self.find_window.get()
        if not self.word:
            return
        self.addon = f"+{len(self.word)}c"
        start = "1.0"
        while start:
            start = self.textbox.search(self.word, index=start, nocase=1, stopindex="end")
            if start:
                end = start + self.addon
                self.find_results.append(start)
                self.textbox.tag_add("i", start, end)
                start = end
        if self.find_results:
            self.textbox.tag_config("i", background="Yellow")
            self.find_results_label.config(text=f"1/{len(self.find_results)}")
            self.textbox.tag_add(
                "c",
                self.find_results[self.results_number],
                self.find_results[self.results_number] + self.addon,
            )
            self.textbox.tag_config("c", background="Orange")
            self.textbox.see(self.find_results[self.results_number])

    def find_up(self, event=None):
        if not self.find_results or len(self.find_results) == 1:
            return
        self.textbox.tag_remove(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        if self.results_number == 0:
            self.results_number = len(self.find_results) - 1
        else:
            self.results_number -= 1
        self.find_results_label.config(text=f"{self.results_number + 1}/{len(self.find_results)}")
        self.textbox.tag_add(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        self.textbox.tag_config("c", background="Orange")
        self.textbox.see(self.find_results[self.results_number])

    def find_down(self, event=None):
        if not self.find_results or len(self.find_results) == 1:
            return
        self.textbox.tag_remove(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        if self.results_number == len(self.find_results) - 1:
            self.results_number = 0
        else:
            self.results_number += 1
        self.find_results_label.config(text=f"{self.results_number + 1}/{len(self.find_results)}")
        self.textbox.tag_add(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        self.textbox.tag_config("c", background="Orange")
        self.textbox.see(self.find_results[self.results_number])

    def find_reset(self, newfind=False):
        self.find_results = []
        self.results_number = 0
        self.addon = ""
        if not newfind:
            self.find_window.delete(0, "end")
        for tag in self.textbox.tag_names():
            self.textbox.tag_delete(tag)
        self.find_results_label.config(text="0/0")

    def cancel(self, event=None):
        self.destroy()


class First_Start_Popup(tk.Toplevel):
    def __init__(
        self,
        C,
        text,
        width_=750,
        height_=590,
        theme="dark",
        use_entry_bg=False,
        wrap="word",
    ):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title}")
        self.theme = theme
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.textbox = Working_Text(
            self,
            wrap=wrap,
            font=("Calibri", lge_font_size, "normal"),
            theme=theme,
            use_entry_bg=use_entry_bg,
            override_bg=None,
            highlightthickness=0,
        )
        self.textbox.delete(1.0, "end")
        self.textbox.insert(1.0, text)
        self.textbox.config(state="disabled")
        self.textbox.grid(row=1, column=0, padx=20, sticky="nswe")
        self.buttonframe = Frame(self, theme=theme)
        self.buttonframe.grid(row=3, column=0, columnspan=2, sticky="nswe")
        self.cancel_button = Button(
            self.buttonframe,
            text="Okay",
            style="EF.Std.TButton",
            command=self.cancel,
        )
        self.cancel_button.pack(side="right", fill="x", padx=20, pady=20)
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, width_, height_)

    def cancel(self, event=None):
        self.destroy()


class License_Popup(tk.Toplevel):
    def __init__(self, C, text, show_buttons=True, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} license")
        self.has_agreed = False
        self.grid_columnconfigure(0, weight=1, uniform="y")
        self.grid_columnconfigure(1, weight=1, uniform="y")
        self.grid_rowconfigure(0, weight=1)
        self.textbox = Working_Text(
            self,
            wrap="word",
            theme=theme,
            use_entry_bg=False,
            override_bg=None,
        )
        self.textbox.config(height=18)
        self.yscrollb = Scrollbar(self, self.textbox.yview, "vertical", self.textbox)
        self.textbox.delete(1.0, "end")
        self.textbox.insert(1.0, text)
        self.textbox.config(state="disabled")
        self.textbox.grid(row=0, column=0, columnspan=2, padx=(20, 0), pady=20, sticky="nswe")
        self.yscrollb.grid(row=0, column=2, padx=(0, 20), pady=20, sticky="nswe")
        if show_buttons:
            self.bframe = Frame(self, theme=theme)
            self.bframe.grid(row=1, column=0, columnspan=3, padx=20, pady=(0, 20), sticky="e")
            self.agree_button = Button(
                self.bframe,
                text="Agree",
                underline=0,
                style="EF.Std.TButton",
                command=self.agree,
            )
            self.agree_button.grid(row=0, column=0, sticky="e", padx=20)
            self.disagree_button = Button(
                self.bframe,
                text="Disagree",
                underline=0,
                style="EF.Std.TButton",
                command=self.disagree,
            )
            self.disagree_button.grid(row=0, column=1, sticky="e", padx=10)
            self.bind("<A>", self.agree)
            self.bind("<a>", self.agree)
            self.bind("<D>", self.disagree)
            self.bind("<d>", self.disagree)
        self.bind("<Escape>", self.disagree)
        show_toplevel_chores(self, 700, 600)

    def agree(self, event=None):
        self.has_agreed = True
        self.destroy()

    def disagree(self, event=None):
        self.destroy()


class Settings_Popup(tk.Toplevel):
    def __init__(self, C, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} - Settings")
        self.grid_rowconfigure(0, weight=1)

        self.general = Frame(self, theme=theme)
        self.general.grid(row=0, column=1, pady=20, padx=20, sticky="nswe")

        self.general_header = Label(self.general, text="General Settings", font=TF, theme=theme, anchor="nw")
        self.general_header.pack(side="top", anchor="nw", fill="x", pady=(0, 20))

        self.auto_resize_indexes_button = X_Checkbutton(
            self.general,
            text="Auto-resize row indexes ",
            style="x_button.Std.TButton",
            command=self.toggle_auto_resize_indexes,
            checked=self.C.auto_resize_indexes,
            compound="right",
        )
        self.auto_resize_indexes_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.auto_select_id_button = X_Checkbutton(
            self.general,
            text="Auto-select sheet ID ",
            style="x_button.Std.TButton",
            command=self.toggle_auto_select,
            checked=self.C.mirror_var,
            compound="right",
        )
        self.auto_select_id_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.allow_spaces_ids_button = X_Checkbutton(
            self.general,
            text="Allow spaces in ID names ",
            style="x_button.Std.TButton",
            command=self.toggle_allow_spaces_ids,
            checked=self.C.allow_spaces_ids_var,
            compound="right",
        )
        self.allow_spaces_ids_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.allow_spaces_columns_button = X_Checkbutton(
            self.general,
            text="Allow spaces in column names ",
            style="x_button.Std.TButton",
            command=self.toggle_allow_spaces_columns,
            checked=self.C.allow_spaces_columns_var,
            compound="right",
        )
        self.allow_spaces_columns_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.auto_sort_tree_button = X_Checkbutton(
            self.general,
            text="Auto-sort tree IDs ",
            style="x_button.Std.TButton",
            command=self.toggle_auto_sort_tree_button,
            checked=self.C.auto_sort_nodes_bool,
            compound="right",
        )
        self.auto_sort_tree_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.show_tv_lvls_button = X_Checkbutton(
            self.general,
            text="Show ID level numbering ",
            style="x_button.Std.TButton",
            command=self.toggle_show_tv_lvls,
            checked=self.C.tv_lvls_bool,
            compound="right",
        )
        self.show_tv_lvls_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.allow_cell_text_overflow_button = X_Checkbutton(
            self.general,
            text="Allow cell text overflow ",
            style="x_button.Std.TButton",
            command=self.toggle_cell_text_overflow,
            checked=self.C.tree.ops.allow_cell_overflow,
            compound="right",
        )
        self.allow_cell_text_overflow_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.username_on_changelog_dates_button = X_Checkbutton(
            self.general,
            text="Add username to changelog dates ",
            style="x_button.Std.TButton",
            command=self.toggle_username_on_changelog_dates,
            checked=self.C.username_on_changelog_dates,
            compound="right",
        )
        self.username_on_changelog_dates_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.layout_label = Label(self.general, text="Layout: ", font=EFB, theme=theme, anchor="nw")
        self.layout_label.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.layout_dropdown = Ez_Dropdown(self.general, font=EF)
        self.layout_dropdown["values"] = [
            "Display Only Tree",
            "Display Only Sheet",
            "50/50 Tree/Sheet",
            "Adjustable Tree/Sheet",
        ]
        if self.C.full_left_bool.get():
            self.layout_dropdown.set_my_value("Display Only Tree")

        elif self.C.full_right_bool.get():
            self.layout_dropdown.set_my_value("Display Only Sheet")

        elif self.C._50_50_bool.get():
            self.layout_dropdown.set_my_value("50/50 Tree/Sheet")

        elif self.C.adjustable_bool.get():
            self.layout_dropdown.set_my_value("Adjustable Tree/Sheet")

        self.layout_dropdown.bind("<<ComboboxSelected>>", self.set_layout)
        self.layout_dropdown.pack(side="top", anchor="nw", fill="x", pady=10)

        self.indent_label = Label(self.general, text="Treeview Level Indent: ", font=EFB, theme=theme, anchor="nw")
        self.indent_label.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.indent_dropdown = Ez_Dropdown(self.general, font=EF)
        self.indent_dropdown["values"] = ["1", "2", "3", "4", "5", "6", "7", "8", "9", "10"]
        self.indent_dropdown.set_my_value(self.C.tree.ops.treeview_indent)

        self.indent_dropdown.bind("<<ComboboxSelected>>", self.set_treeview_indent)
        self.indent_dropdown.pack(side="top", anchor="nw", fill="x", pady=10)

        self.xlsx = Frame(self, theme=theme)
        self.xlsx.grid(row=0, column=1, pady=20, padx=20, sticky="nswe")

        self.xlsx_header = Label(self.xlsx, text="xlsx Save Settings", font=TF, theme=theme, anchor="nw")
        self.xlsx_header.pack(side="top", anchor="nw", fill="x", pady=(0, 20))

        self.xlsx_app_data_button = X_Checkbutton(
            self.xlsx,
            text="Save with app data ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_app_data,
            checked=self.C.save_xlsx_with_program_data,
            compound="right",
        )
        self.xlsx_app_data_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.xlsx_changelog_button = X_Checkbutton(
            self.xlsx,
            text="Save with changelog ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_changelog,
            checked=self.C.save_xlsx_with_changelog,
            compound="right",
        )
        self.xlsx_changelog_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.xlsx_treeview_button = X_Checkbutton(
            self.xlsx,
            text="Save with tree ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_treeview,
            checked=self.C.save_xlsx_with_treeview,
            compound="right",
        )
        self.xlsx_treeview_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.xlsx_flattened_button = X_Checkbutton(
            self.xlsx,
            text="Save with flattened sheet ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_flattened,
            checked=self.C.save_xlsx_with_flattened,
            compound="right",
        )
        self.xlsx_flattened_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.flattened_divider = Frame(self.xlsx)
        self.flattened_divider.config(bg=themes[theme].table_fg, height=4)
        self.flattened_divider.pack(side="top", anchor="nw", fill="x", pady=(20, 0))

        self.flattened_header = Label(
            self.xlsx,
            text="xlsx Flatten Settings",
            font=TF,
            theme=theme,
            anchor="nw",
        )
        self.flattened_header.pack(side="top", anchor="nw", fill="x", pady=20)

        self.xlsx_flattened_details_button = X_Checkbutton(
            self.xlsx,
            text="Include detail columns ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_flattened_details,
            checked=self.C.xlsx_flattened_detail_columns,
            compound="right",
        )
        self.xlsx_flattened_details_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.xlsx_flattened_justify_button = X_Checkbutton(
            self.xlsx,
            text="Justify cells left ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_flattened_justify,
            checked=self.C.xlsx_flattened_justify,
            compound="right",
        )
        self.xlsx_flattened_justify_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.xlsx_flattened_reverse_button = X_Checkbutton(
            self.xlsx,
            text="Reverse order ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_flattened_reverse,
            checked=self.C.xlsx_flattened_reverse_order,
            compound="right",
        )
        self.xlsx_flattened_reverse_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.xlsx_flattened_index_button = X_Checkbutton(
            self.xlsx,
            text="Add index column ",
            style="x_button.Std.TButton",
            command=self.toggle_xlsx_flattened_index,
            checked=self.C.xlsx_flattened_add_index,
            compound="right",
        )
        self.xlsx_flattened_index_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.json = Frame(self, theme=theme)
        self.json.grid(row=0, column=1, pady=20, padx=20, sticky="nswe")

        self.json_header = Label(self.json, text="json Save Settings", font=TF, theme=theme, anchor="nw")
        self.json_header.pack(side="top", anchor="nw", fill="x", pady=(0, 20))

        self.json_app_data_button = X_Checkbutton(
            self.json,
            text="Save with app data ",
            style="x_button.Std.TButton",
            command=self.toggle_json_app_data,
            checked=self.C.save_json_with_program_data,
            compound="right",
        )
        self.json_app_data_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.json_format_label = Label(self.json, text="json Format: ", font=EFB, theme=theme, anchor="nw")
        self.json_format_label.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.json_format_dropdown = Ez_Dropdown(self.json, font=EF)
        self.json_format_dropdown["values"] = [
            """1) {"Header": [Column], ...}""",
            """2) [{"Header": value,..}, ...]""",
            """3) [["Header", "Header"], ["id1", "par1"]]""",
            """4) 'tab delimited csv'""",
        ]
        self.json_format_dropdown.set_my_value(self.json_format_dropdown["values"][self.C.json_format - 1])

        self.json_format_dropdown.bind("<<ComboboxSelected>>", self.set_json_format)
        self.json_format_dropdown.pack(side="top", anchor="nw", fill="x", pady=10)

        self.appearance = Frame(self, theme=theme)
        self.appearance.grid(row=0, column=1, pady=20, padx=20, sticky="nswe")

        self.appearance_header = Label(
            self.appearance,
            text="Appearance Settings",
            font=TF,
            theme=theme,
            anchor="nw",
        )
        self.appearance_header.pack(side="top", anchor="nw", fill="x", pady=(0, 20))

        self.theme_label = Label(self.appearance, text="Theme:", font=EFB, theme=theme, anchor="nw")
        self.theme_label.pack(side="top", anchor="nw", fill="x")

        self.theme_dropdown = Ez_Dropdown(self.appearance, font=EF)
        self.theme_dropdown["values"] = [
            "Light Green",
            "Light Blue",
            "Dark",
            "Dark Blue",
            "Black",
        ]
        if self.C.light_green_theme_bool:
            self.theme_dropdown.set_my_value("Light Green")

        elif self.C.light_blue_theme_bool:
            self.theme_dropdown.set_my_value("Light Blue")

        elif self.C.dark_theme_bool:
            self.theme_dropdown.set_my_value("Dark")

        elif self.C.dark_blue_theme_bool:
            self.theme_dropdown.set_my_value("Dark Blue")

        elif self.C.black_theme_bool:
            self.theme_dropdown.set_my_value("Black")

        self.theme_dropdown.bind("<<ComboboxSelected>>", self.set_theme)
        self.theme_dropdown.pack(side="top", anchor="nw", fill="x", pady=10)

        # alternate row color dropdown box code

        # self.alternate_color_label = Label(self.appearance, text="Alternate row color:", font=EFB, theme=theme, anchor="nw")
        # self.alternate_color_label.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        # self.alternate_color_dropdown = Ez_Dropdown(self.appearance, font=EF)
        # self.alternate_color_dropdown["values"] = [
        #     "",
        #     "#f6f9fb",
        #     "#14141b",
        # ]
        # self.alternate_color_dropdown.set_my_value(self.C.tree.ops.alternate_color)
        # self.alternate_color_dropdown.bind("<<ComboboxSelected>>", self.set_alternate_color)
        # self.alternate_color_dropdown.pack(side="top", anchor="nw", fill="x", pady=10)

        # alternate row color button code

        self.alternate_color_button = X_Checkbutton(
            self.appearance,
            text="Alternate row colors ",
            style="x_button.Std.TButton",
            command=self.toggle_alternate_color,
            checked=bool(self.C.tree.ops.alternate_color),
            compound="right",
        )
        self.alternate_color_button.pack(side="top", anchor="nw", fill="x", pady=10)

        self.table_alignment_label = Label(
            self.appearance,
            text="Table text alignment:",
            font=EFB,
            theme=theme,
            anchor="nw",
        )
        self.table_alignment_label.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.table_alignment_dropdown = Ez_Dropdown(self.appearance, font=EF)
        self.table_alignment_dropdown.bind("<<ComboboxSelected>>", self.set_table_alignment)
        self.table_alignment_dropdown["values"] = ("Left", "Center", "Right")
        x = self.C.tree.table_align()
        if x == "w":
            self.table_alignment_dropdown.set_my_value("Left")
        elif x == "center":
            self.table_alignment_dropdown.set_my_value("Center")
        elif x == "e":
            self.table_alignment_dropdown.set_my_value("Right")
        self.table_alignment_dropdown.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.index_alignment_label = Label(
            self.appearance,
            "Index text alignment:",
            font=EFB,
            anchor="nw",
            theme=theme,
        )
        self.index_alignment_label.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.index_alignment_dropdown = Ez_Dropdown(self.appearance, font=EF)
        self.index_alignment_dropdown.bind("<<ComboboxSelected>>", self.set_index_alignment)
        self.index_alignment_dropdown["values"] = ("Left", "Center", "Right")
        x = self.C.sheet.row_index_align()
        if x == "w":
            self.index_alignment_dropdown.set_my_value("Left")
        elif x == "center":
            self.index_alignment_dropdown.set_my_value("Center")
        elif x == "e":
            self.index_alignment_dropdown.set_my_value("Right")
        self.index_alignment_dropdown.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.header_alignment_label = Label(
            self.appearance,
            "Header text alignment:",
            font=EFB,
            anchor="nw",
            theme=theme,
        )
        self.header_alignment_label.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.header_alignment_dropdown = Ez_Dropdown(self.appearance, font=EF)
        self.header_alignment_dropdown.bind("<<ComboboxSelected>>", self.set_header_alignment)
        self.header_alignment_dropdown["values"] = ("Left", "Center", "Right")
        x = self.C.tree.header_align()
        if x == "w":
            self.header_alignment_dropdown.set_my_value("Left")
        elif x == "center":
            self.header_alignment_dropdown.set_my_value("Center")
        elif x == "e":
            self.header_alignment_dropdown.set_my_value("Right")
        self.header_alignment_dropdown.pack(side="top", anchor="nw", fill="x", pady=(10, 0))

        self.page_chooser_frame = Frame(self, theme=theme)
        self.page_chooser_frame.config(bg=themes[theme].top_left_fg)
        self.page_chooser_frame.grid(row=0, column=0, sticky="nswe")

        self.general_button = Button(
            self.page_chooser_frame,
            text="General",
            style="ERR_ASK_FNT.Std.TButton",
            command=self.goto_general,
        )
        self.general_button.pack(side="top", padx=20, pady=(20, 0), fill="x")

        self.xlsx_button = Button(
            self.page_chooser_frame,
            text="xlsx Save Options",
            style="ERR_ASK_FNT.Std.TButton",
            command=self.goto_xlsx,
        )
        self.xlsx_button.pack(side="top", padx=20, pady=(20, 0), fill="x")

        self.json_button = Button(
            self.page_chooser_frame,
            text="json Save Options",
            style="ERR_ASK_FNT.Std.TButton",
            command=self.goto_json,
        )
        self.json_button.pack(side="top", padx=20, pady=(20, 0), fill="x")

        self.appearance_button = Button(
            self.page_chooser_frame,
            text="Appearance",
            style="ERR_ASK_FNT.Std.TButton",
            command=self.goto_appearance,
        )
        self.appearance_button.pack(side="top", padx=20, pady=(20, 0), fill="x")

        self.general.tkraise()
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self)

    def toggle_cell_text_overflow(self):
        self.C.tree.set_options(allow_cell_overflow=self.allow_cell_text_overflow_button.get_checked())
        self.C.sheet.set_options(allow_cell_overflow=self.allow_cell_text_overflow_button.get_checked())

    def toggle_username_on_changelog_dates(self):
        self.C.username_on_changelog_dates = self.username_on_changelog_dates_button.get_checked()
        self.C.C.save_cfg()

    def toggle_auto_resize_indexes(self):
        self.C.toggle_auto_resize_index(self.auto_resize_indexes_button.get_checked())

    def toggle_auto_select(self):
        self.C.toggle_mirror(self.auto_select_id_button.get_checked())

    def toggle_allow_spaces_ids(self):
        self.C.allow_spaces_ids_var = self.allow_spaces_ids_button.get_checked()

    def toggle_allow_spaces_columns(self):
        self.C.allow_spaces_columns_var = self.allow_spaces_columns_button.get_checked()

    def toggle_auto_sort_tree_button(self):
        self.C.toggle_sort_all_nodes(self.auto_sort_tree_button.get_checked())

    def toggle_show_tv_lvls(self):
        self.C.tv_lvls_bool = self.show_tv_lvls_button.get_checked()
        self.C.refresh_tree_labels()

    def set_layout(self, event=None):
        layout = self.layout_dropdown.get_my_value()
        if "Only Tree" in layout:
            self.C.set_display_option("left")
        elif "Only Sheet" in layout:
            self.C.set_display_option("right")
        elif "50" in layout:
            self.C.set_display_option("50/50")
        elif "Adjustable" in layout:
            self.C.set_display_option("adjustable")
        self.C.C.status_bar.change_text(self.C.get_tree_editor_status_bar_text())

    def set_treeview_indent(self, event=None):
        indent = self.indent_dropdown.get_my_value()
        self.C.tree.set_options(treeview_indent=indent)

    def toggle_xlsx_app_data(self):
        self.C.save_xlsx_with_program_data = self.xlsx_app_data_button.get_checked()
        self.C.C.save_cfg()

    def toggle_xlsx_changelog(self):
        self.C.save_xlsx_with_changelog = self.xlsx_changelog_button.get_checked()
        self.C.C.save_cfg()

    def toggle_xlsx_treeview(self):
        self.C.save_xlsx_with_treeview = self.xlsx_treeview_button.get_checked()
        self.C.C.save_cfg()

    def toggle_xlsx_flattened(self):
        self.C.save_xlsx_with_flattened = self.xlsx_flattened_button.get_checked()
        self.C.C.save_cfg()

    def toggle_xlsx_flattened_details(self):
        self.C.xlsx_flattened_detail_columns = self.xlsx_flattened_details_button.get_checked()
        self.C.C.save_cfg()

    def toggle_xlsx_flattened_justify(self):
        self.C.xlsx_flattened_justify = self.xlsx_flattened_justify_button.get_checked()
        self.C.C.save_cfg()

    def toggle_xlsx_flattened_reverse(self):
        self.C.xlsx_flattened_reverse_order = self.xlsx_flattened_reverse_button.get_checked()
        self.C.C.save_cfg()

    def toggle_xlsx_flattened_index(self):
        self.C.xlsx_flattened_add_index = self.xlsx_flattened_index_button.get_checked()
        self.C.C.save_cfg()

    def toggle_json_app_data(self):
        self.C.save_json_with_program_data = self.json_app_data_button.get_checked()
        self.C.C.save_cfg()

    def set_json_format(self, event=None):
        self.C.json_format = int(self.json_format_dropdown.get_my_value()[0])
        self.C.C.save_cfg()

    def set_theme(self, event=None):
        theme = self.theme_dropdown.get_my_value().lower().replace(" ", "_")
        self.toggle_alternate_color()
        self.page_chooser_frame.config(bg=themes[theme].top_left_fg)
        self.config(bg=themes[theme].top_left_bg)
        self.general.config(bg=themes[theme].top_left_bg)
        self.xlsx.config(bg=themes[theme].top_left_bg)
        self.json.config(bg=themes[theme].top_left_bg)
        self.appearance.config(bg=themes[theme].top_left_bg)
        self.general_header.change_theme(theme)
        self.xlsx_header.change_theme(theme)
        self.json_header.change_theme(theme)
        self.appearance_header.change_theme(theme)
        self.json_format_label.change_theme(theme)
        self.theme_label.change_theme(theme)
        self.flattened_header.change_theme(theme)
        self.flattened_divider.config(bg=themes[theme].table_fg)
        self.table_alignment_label.change_theme(theme)
        self.index_alignment_label.change_theme(theme)
        self.header_alignment_label.change_theme(theme)
        # self.alternate_color_label.change_theme(theme)
        self.layout_label.change_theme(theme)
        self.indent_label.change_theme(theme)
        self.C.change_theme(theme)

    def set_table_alignment(self, event=None):
        align = convert_align(self.table_alignment_dropdown.get_my_value())
        self.C.tree.table_align(align, redraw=False)
        self.C.sheet.table_align(align, redraw=False)
        self.C.redraw_sheets()

    def set_index_alignment(self, event=None):
        align = convert_align(self.index_alignment_dropdown.get_my_value())
        # self.C.tree.index_align(align, redraw=False)
        self.C.sheet.index_align(align, redraw=False)
        self.C.redraw_sheets()

    def set_header_alignment(self, event=None):
        align = convert_align(self.header_alignment_dropdown.get_my_value())
        self.C.tree.header_align(align, redraw=False)
        self.C.sheet.header_align(align, redraw=False)
        self.C.redraw_sheets()

    def set_alternate_color(self, event=None):
        color = self.alternate_color_dropdown.get_my_value()
        self.C.tree.set_options(alternate_color=color)
        self.C.tree.set_options(show_horizontal_grid=not color)

    def toggle_alternate_color(self, event=None):
        on = self.alternate_color_button.get_checked()
        if on:
            color = "#f6f9fb" if self.theme_dropdown.get_my_value().lower().startswith("light") else "#14141b"
        else:
            color = ""
        self.C.tree.set_options(alternate_color=color)
        self.C.tree.set_options(show_horizontal_grid=not color)

    def goto_general(self):
        self.general.tkraise()

    def goto_xlsx(self):
        self.xlsx.tkraise()

    def goto_json(self):
        self.json.tkraise()

    def goto_appearance(self):
        self.appearance.tkraise()

    def cancel(self, event=None):
        self.destroy()


class Help_Popup(tk.Toplevel):
    def __init__(self, C, text, theme="dark"):
        tk.Toplevel.__init__(self, C, width="1", height="1", bg=themes[theme].top_left_bg)
        self.C = new_toplevel_chores(self, C, f"{app_title} help", grab=False)
        self.word = ""
        self.findpos_start = "1.0"
        self.findpos_end = "1.0"
        self.find_results = []
        self.results_number = 0
        self.addon = ""
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        self.find_frame = Frame(self, theme=theme)
        self.find_frame.grid(row=0, column=0, columnspan=3, sticky="nswe")
        self.search_button = Button(self.find_frame, text=" Find:", command=self.find)
        self.search_button.pack(side="left", fill="x")
        self.find_window = Normal_Entry(self.find_frame, font=BF, theme=theme)
        self.find_window.bind("<Return>", self.find)
        self.find_window.pack(side="left", fill="x", expand=True)
        self.find_reset_button = Button(self.find_frame, text="X", command=self.find_reset)
        self.find_reset_button.pack(side="left", fill="x")
        self.find_results_label = Label(self.find_frame, "0/0", BF, theme=theme)
        self.find_results_label.pack(side="left", fill="x")
        self.find_up_button = Button(self.find_frame, text="▲", command=self.find_up)
        self.find_up_button.pack(side="left", fill="x")
        self.find_down_button = Button(self.find_frame, text="▼", command=self.find_down)
        self.find_down_button.pack(side="left", fill="x")
        self.buttonframe = Frame(self, theme=theme)
        self.buttonframe.grid(row=1, column=0, rowspan=2, padx=10, pady=10, sticky="nswe")

        self.basics = Button(
            self.buttonframe,
            text="Basics",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("programbasics"),
        )
        self.basics.pack(side="top", pady=2, fill="x")

        self.tutorials = Button(
            self.buttonframe,
            text="Tutorials",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("tutorials"),
        )
        self.tutorials.pack(side="top", pady=2, fill="x")

        self.menubar = Button(
            self.buttonframe,
            text="Guides",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("treeviewmenu"),
        )
        self.menubar.pack(side="top", pady=2, fill="x")

        self.columns = Button(
            self.buttonframe,
            text="Columns",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("columns"),
        )
        self.columns.pack(side="top", pady=2, fill="x")

        self.buttons = Button(
            self.buttonframe,
            text="Tree Buttons",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("treeviewbuttons"),
        )
        self.buttons.pack(side="top", pady=2, fill="x")

        self.functions = Button(
            self.buttonframe,
            text="Tree Functions",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("treeviewfunctions"),
        )
        self.functions.pack(side="top", pady=2, fill="x")

        self.treecomparehelp = Button(
            self.buttonframe,
            text="Tree Compare",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("treecompare"),
        )
        self.treecomparehelp.pack(side="top", pady=2, fill="x")

        self.xlsx_files = Button(
            self.buttonframe,
            text="XLSX Files",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("xlsxfiles"),
        )
        self.xlsx_files.pack(side="top", pady=2, fill="x")

        self.program_data = Button(
            self.buttonframe,
            text="JSON FILES",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("jsonfiles"),
        )
        self.program_data.pack(side="top", pady=2, fill="x")

        self.lib = Button(
            self.buttonframe,
            text="Bundled Libraries",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("lib"),
        )
        self.lib.pack(side="top", pady=2, fill="x")

        self.api = Button(
            self.buttonframe,
            text="API",
            style="EF.Std.TButton",
            command=lambda: self.scrollto("api"),
        )
        self.api.pack(side="top", pady=2, fill="x")

        self.textbox = Working_Text(
            self,
            font=mono_font,
            wrap="word",
            theme=theme,
            use_entry_bg=False,
            override_bg=None,
        )
        self.yscrollb = Scrollbar(self, self.textbox.yview, "vertical", self.textbox)
        self.textbox.delete(1.0, "end")
        self.textbox.insert(1.0, text)
        self.textbox.config(state="disabled")
        self.textbox.grid(row=1, column=1, sticky="nswe")
        self.yscrollb.grid(row=1, column=2, sticky="nswe")
        self.textbox.focus_set()
        self.bind("<Escape>", self.cancel)
        show_toplevel_chores(self, 1199, 700)

    def scrollto(self, option):
        if option == "programbasics":
            self.textbox.see(self.textbox.search("# PROGRAM BASICS", "1.0").split(".")[0] + ".0")
        elif option == "tutorials":
            self.textbox.see(self.textbox.search("# HELPFUL TIPS AND TUTORIALS", "1.0").split(".")[0] + ".0")
        elif option == "columns":
            self.textbox.see(self.textbox.search("# MANAGING COLUMNS", "1.0").split(".")[0] + ".0")
        elif option == "treeviewmenu":
            self.textbox.see(self.textbox.search("# GUIDES", "1.0").split(".")[0] + ".0")
        elif option == "treeviewbuttons":
            self.textbox.see(self.textbox.search("# TREE BUTTONS", "1.0").split(".")[0] + ".0")
        elif option == "treeviewfunctions":
            self.textbox.see(self.textbox.search("# TREE FUNCTIONS", "1.0").split(".")[0] + ".0")
        elif option == "treecompare":
            self.textbox.see(self.textbox.search("# TREE COMPARE", "1.0").split(".")[0] + ".0")
        elif option == "xlsxfiles":
            self.textbox.see(self.textbox.search("# XLSX FILES", "1.0").split(".")[0] + ".0")
        elif option == "jsonfiles":
            self.textbox.see(self.textbox.search("# JSON FILES", "1.0").split(".")[0] + ".0")
        elif option == "api":
            self.textbox.see(self.textbox.search("# USING THE API", "1.0").split(".")[0] + ".0")
        elif option == "lib":
            self.textbox.see(self.textbox.search("# BUNDLED LIBRARIES", "1.0").split(".")[0] + ".0")

    def find(self, event=None):
        self.find_reset(True)
        self.word = self.find_window.get()
        if not self.word:
            return
        self.addon = f"+{len(self.word)}c"
        start = "1.0"
        while start:
            start = self.textbox.search(self.word, index=start, nocase=1, stopindex="end")
            if start:
                end = start + self.addon
                self.find_results.append(start)
                self.textbox.tag_add("i", start, end)
                start = end
        if self.find_results:
            self.textbox.tag_config("i", background="Yellow")
            self.find_results_label.config(text=f"1/{len(self.find_results)}")
            self.textbox.tag_add(
                "c",
                self.find_results[self.results_number],
                self.find_results[self.results_number] + self.addon,
            )
            self.textbox.tag_config("c", background="Orange")
            self.textbox.see(self.find_results[self.results_number])

    def find_up(self, event=None):
        if not self.find_results or len(self.find_results) == 1:
            return
        self.textbox.tag_remove(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        if self.results_number == 0:
            self.results_number = len(self.find_results) - 1
        else:
            self.results_number -= 1
        self.find_results_label.config(text=f"{self.results_number + 1}/{len(self.find_results)}")
        self.textbox.tag_add(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        self.textbox.tag_config("c", background="Orange")
        self.textbox.see(self.find_results[self.results_number])

    def find_down(self, event=None):
        if not self.find_results or len(self.find_results) == 1:
            return
        self.textbox.tag_remove(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        if self.results_number == len(self.find_results) - 1:
            self.results_number = 0
        else:
            self.results_number += 1
        self.find_results_label.config(text=f"{self.results_number + 1}/{len(self.find_results)}")
        self.textbox.tag_add(
            "c",
            self.find_results[self.results_number],
            self.find_results[self.results_number] + self.addon,
        )
        self.textbox.tag_config("c", background="Orange")
        self.textbox.see(self.find_results[self.results_number])

    def find_reset(self, newfind=False):
        self.find_results = []
        self.results_number = 0
        self.addon = ""
        if not newfind:
            self.find_window.delete(0, "end")
        for tag in self.textbox.tag_names():
            self.textbox.tag_delete(tag)
        self.find_results_label.config(text="0/0")

    def cancel(self, event=None):
        self.destroy()
