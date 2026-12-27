import locale
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from rapidocr import RapidOCR

from excel_exporter import export_to_excel
from ocr_engine import boxes_to_table, preprocess_image
from translations import LICENSE_TEXT, TRANSLATIONS


IMAGE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff")


def detect_system_language():
    candidates = []
    try:
        locale_name = locale.getlocale()[0]
        if locale_name:
            candidates.append(locale_name)
    except (ValueError, TypeError, IndexError):
        pass
    for env_name in ("LANG", "LC_ALL", "LC_MESSAGES", "LANGUAGE"):
        env_value = os.environ.get(env_name)
        if env_value:
            candidates.append(env_value)
    for candidate in candidates:
        code = candidate.replace("-", "_").split(".")[0].split("_")[0].upper()
        if code in TRANSLATIONS:
            return code
    return "EN"


class GeschwindOCRApp:
    def __init__(self, root):
        self.root = root
        self.lang = detect_system_language()
        self.lang_var = tk.StringVar(value=self.lang)
        self.engine_ready = False
        self.ocr_engine = None
        self.selected_files = []
        self.is_processing = False
        self.active_df = None
        self.edit_entry = None
        self._edit_commit = None
        self.root.geometry("1040x700")
        self.root.minsize(860, 580)
        self.build_ui()
        self.apply_language()
        threading.Thread(target=self.init_ocr_engine, daemon=True).start()

    def t(self, key):
        return TRANSLATIONS[self.lang][key]

    def build_ui(self):
        top_frame = ttk.Frame(self.root, padding=(10, 8))
        top_frame.pack(fill=tk.X)
        self.status_label = ttk.Label(
            top_frame, foreground="#d9534f", font=("Segoe UI", 10, "bold")
        )
        self.status_label.pack(side=tk.LEFT)

        lang_frame = ttk.Frame(top_frame)
        lang_frame.pack(side=tk.RIGHT)
        ttk.Label(lang_frame, text="🌐").pack(side=tk.LEFT, padx=(0, 4))
        self.combo_lang = ttk.Combobox(
            lang_frame,
            textvariable=self.lang_var,
            values=list(TRANSLATIONS.keys()),
            state="readonly",
            width=5,
        )
        self.combo_lang.pack(side=tk.LEFT)
        self.combo_lang.bind("<<ComboboxSelected>>", self.on_language_changed)

        self.settings_frame = ttk.LabelFrame(self.root, padding=8)
        self.settings_frame.pack(fill=tk.X, padx=10, pady=4)
        self.lbl_doc_type = ttk.Label(self.settings_frame)
        self.lbl_doc_type.grid(row=0, column=0, sticky=tk.W, padx=5, pady=4)
        self.template_idx = 0
        self.combo_template = ttk.Combobox(
            self.settings_frame, state="readonly", width=40
        )
        self.combo_template.grid(row=0, column=1, sticky=tk.W, padx=5, pady=4)
        self.combo_template.bind(
            "<<ComboboxSelected>>",
            lambda e: setattr(
                self, "template_idx", self.combo_template.current()
            ),
        )

        self.lbl_perf_mode = ttk.Label(self.settings_frame)
        self.lbl_perf_mode.grid(row=0, column=2, sticky=tk.W, padx=12, pady=4)
        self.perf_idx = 1
        self.combo_perf = ttk.Combobox(
            self.settings_frame, state="readonly", width=30
        )
        self.combo_perf.grid(row=0, column=3, sticky=tk.W, padx=5, pady=4)
        self.combo_perf.bind(
            "<<ComboboxSelected>>",
            lambda e: setattr(self, "perf_idx", self.combo_perf.current()),
        )

        self.deskew_var = tk.BooleanVar(value=True)
        self.chk_deskew = ttk.Checkbutton(
            self.settings_frame, variable=self.deskew_var
        )
        self.chk_deskew.grid(row=0, column=4, sticky=tk.W, padx=12, pady=4)

        btn_frame = ttk.Frame(self.root, padding=(10, 6))
        btn_frame.pack(fill=tk.X)
        self.btn_files = ttk.Button(
            btn_frame, command=self.select_files, state=tk.DISABLED
        )
        self.btn_files.pack(side=tk.LEFT, padx=3)
        self.btn_folder = ttk.Button(
            btn_frame, command=self.select_folder, state=tk.DISABLED
        )
        self.btn_folder.pack(side=tk.LEFT, padx=3)
        self.btn_clear = ttk.Button(btn_frame, command=self.clear_list)
        self.btn_clear.pack(side=tk.LEFT, padx=3)
        self.btn_about = ttk.Button(
            btn_frame, command=self.show_about_dialog
        )
        self.btn_about.pack(side=tk.LEFT, padx=3)
        self.btn_export = ttk.Button(
            btn_frame, command=self.save_excel, state=tk.DISABLED
        )
        self.btn_export.pack(side=tk.RIGHT, padx=3)
        self.btn_start = ttk.Button(
            btn_frame, command=self.start_processing, state=tk.DISABLED
        )
        self.btn_start.pack(side=tk.RIGHT, padx=3)

        main_paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)

        left_panel = ttk.Frame(main_paned)
        main_paned.add(left_panel, weight=1)
        self.file_list_frame = ttk.LabelFrame(left_panel, padding=4)
        self.file_list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 4))
        self.listbox_files = tk.Listbox(
            self.file_list_frame, selectmode=tk.EXTENDED, height=8
        )
        self.listbox_files.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_left = ttk.Scrollbar(
            self.file_list_frame,
            orient=tk.VERTICAL,
            command=self.listbox_files.yview,
        )
        sb_left.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox_files.config(yscrollcommand=sb_left.set)

        self.log_frame = ttk.LabelFrame(left_panel, padding=4)
        self.log_frame.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        self.txt_log = tk.Text(
            self.log_frame,
            wrap=tk.WORD,
            state=tk.DISABLED,
            font=("Consolas", 9),
            height=8,
        )
        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_log = ttk.Scrollbar(
            self.log_frame, orient=tk.VERTICAL, command=self.txt_log.yview
        )
        sb_log.pack(side=tk.RIGHT, fill=tk.Y)
        self.txt_log.config(yscrollcommand=sb_log.set)

        self.preview_frame = ttk.LabelFrame(main_paned, padding=5)
        main_paned.add(self.preview_frame, weight=3)
        tree_container = ttk.Frame(self.preview_frame)
        tree_container.pack(fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(tree_container, show="headings")
        vsb = ttk.Scrollbar(
            tree_container, orient=tk.VERTICAL, command=self.tree.yview
        )
        hsb = ttk.Scrollbar(
            tree_container, orient=tk.HORIZONTAL, command=self.tree.xview
        )
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)
        self.tree.bind("<Double-1>", self.edit_cell)
        self.tree.bind("<Delete>", self.delete_selected_rows)
        self.tree.bind("<Button-3>", self.show_column_context_menu)

        bottom_frame = ttk.Frame(self.root, padding=(10, 6))
        bottom_frame.pack(fill=tk.X)
        self.progress = ttk.Progressbar(bottom_frame, mode="determinate")
        self.progress.pack(fill=tk.X)

    def on_language_changed(self, event=None):
        self.lang = self.lang_var.get()
        self.apply_language()

    def apply_language(self):
        self.root.title(self.t("title"))
        self.status_label.config(
            text=self.t("ready") if self.engine_ready else self.t("loading"),
            foreground="#28a745" if self.engine_ready else "#d9534f",
        )
        self.settings_frame.config(text=self.t("settings"))
        self.lbl_doc_type.config(text=self.t("doc_type"))
        self.lbl_perf_mode.config(text=self.t("perf_mode"))
        self.chk_deskew.config(text=self.t("deskew_chk"))
        self.combo_template.config(values=self.t("doc_options"))
        self.combo_template.current(self.template_idx)
        self.combo_perf.config(values=self.t("perf_options"))
        self.combo_perf.current(self.perf_idx)
        self.btn_files.config(text=self.t("btn_files"))
        self.btn_folder.config(text=self.t("btn_folder"))
        self.btn_clear.config(text=self.t("btn_clear"))
        self.btn_about.config(text=self.t("btn_about"))
        self.btn_start.config(text=self.t("btn_start"))
        self.btn_export.config(text=self.t("btn_export"))
        self.file_list_frame.config(text=self.t("list_title"))
        self.log_frame.config(text=self.t("log_title"))
        self.preview_frame.config(text=self.t("preview_title"))

    def show_about_dialog(self):
        dialog = tk.Toplevel(self.root)
        dialog.title(self.t("about_title"))
        dialog.geometry("540x360")
        dialog.resizable(False, False)
        ttk.Label(
            dialog,
            text=self.t("about_desc"),
            wraplength=500,
            justify=tk.LEFT,
            font=("Segoe UI", 10, "bold"),
            padding=12,
        ).pack(fill=tk.X)
        txt = tk.Text(dialog, wrap=tk.WORD, font=("Consolas", 9), height=12)
        txt.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))
        txt.insert(tk.END, LICENSE_TEXT)
        txt.config(state=tk.DISABLED)

    def append_log(self, message):
        self.txt_log.config(state=tk.NORMAL)
        self.txt_log.insert(tk.END, message + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state=tk.DISABLED)

    def init_ocr_engine(self):
        try:
            self.ocr_engine = RapidOCR()
            self.root.after(0, self.on_engine_ready)
        except Exception as e:
            error_message = str(e)
            self.root.after(
                0, lambda msg=error_message: self.on_engine_error(msg)
            )

    def on_engine_ready(self):
        self.engine_ready = True
        self.status_label.config(text=self.t("ready"), foreground="#28a745")
        self.btn_files.config(state=tk.NORMAL)
        self.btn_folder.config(state=tk.NORMAL)
        self.btn_start.config(state=tk.NORMAL)
        self.append_log("[OK] ONNX OCR Engine Ready.")

    def on_engine_error(self, error_message):
        self.status_label.config(text="OCR Engine Error", foreground="#d9534f")
        self.append_log(f"[ERROR] OCR Init Error: {error_message}")
        messagebox.showerror("Error", f"OCR Init Error: {error_message}")

    def select_files(self):
        files = filedialog.askopenfilenames(
            filetypes=[
                (
                    "Image Files",
                    "*.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff",
                )
            ]
        )
        if files:
            added = 0
            for file_path in files:
                if file_path not in self.selected_files:
                    self.selected_files.append(file_path)
                    self.listbox_files.insert(tk.END, os.path.basename(file_path))
                    added += 1
            self.append_log(
                f"[+] +{added} | Total: {len(self.selected_files)}"
            )

    def select_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            added = 0
            try:
                file_names = sorted(os.listdir(folder), key=str.casefold)
            except OSError as e:
                messagebox.showerror("Error", str(e))
                return
            for file_name in file_names:
                if not file_name.lower().endswith(IMAGE_EXTENSIONS):
                    continue
                full_path = os.path.join(folder, file_name)
                if os.path.isfile(full_path) and full_path not in self.selected_files:
                    self.selected_files.append(full_path)
                    self.listbox_files.insert(tk.END, file_name)
                    added += 1
            self.append_log(f"[+] +{added} | Total: {len(self.selected_files)}")

    def clear_list(self):
        if self.is_processing:
            return
        self.selected_files.clear()
        self.listbox_files.delete(0, tk.END)
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = ()
        self.active_df = None
        self.btn_export.config(state=tk.DISABLED)
        self.progress["value"] = 0

    def start_processing(self):
        if not self.selected_files:
            messagebox.showwarning("!", self.t("warn_no_file"))
            return
        if self.is_processing:
            return
        if not self.engine_ready:
            messagebox.showwarning("!", self.t("loading"))
            return
        if self._edit_commit:
            self._edit_commit()
        self.is_processing = True
        self.active_df = None
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = ()
        self.btn_start.config(state=tk.DISABLED)
        self.btn_export.config(state=tk.DISABLED)
        self.btn_files.config(state=tk.DISABLED)
        self.btn_folder.config(state=tk.DISABLED)
        self.btn_clear.config(state=tk.DISABLED)
        self.progress["maximum"] = max(1, len(self.selected_files))
        self.progress["value"] = 0
        threading.Thread(target=self.run_ocr_loop, daemon=True).start()

    def run_ocr_loop(self):
        all_rows = []
        files = list(self.selected_files)
        total_files = len(files)
        tpl_idx = self.template_idx
        perf_idx = self.perf_idx
        deskew_enabled = self.deskew_var.get()
        use_cls = tpl_idx in (1, 2)
        col_names = dict(self.t("cols"))
        for idx, file_path in enumerate(files, start=1):
            file_name = os.path.basename(file_path)
            self.root.after(
                0,
                lambda f=file_name, i=idx, t=total_files: self.append_log(
                    f"[{i}/{t}] {f}"
                ),
            )
            try:
                processed_img = preprocess_image(
                    file_path, tpl_idx, perf_idx, deskew_enabled
                )
                if processed_img is None:
                    self.root.after(
                        0,
                        lambda f=file_name: self.append_log(
                            f"  -> SKIPPED (unreadable image): {f}"
                        ),
                    )
                    self.root.after(0, lambda i=idx: self.progress.configure(value=i))
                    continue
                result = self.ocr_engine(processed_img, use_cls=use_cls)
                extracted_rows = []
                if result.boxes is not None and len(result.boxes) > 0:
                    extracted_rows = boxes_to_table(
                        file_name,
                        result.boxes,
                        result.txts,
                        result.scores,
                        template_idx=tpl_idx,
                        col_names=col_names,
                    )
                    all_rows.extend(extracted_rows)
                self.root.after(
                    0,
                    lambda r=len(extracted_rows): self.append_log(f"  -> {r} rows"),
                )
            except Exception as e:
                self.root.after(
                    0, lambda err=str(e): self.append_log(f"  -> ERR: {err}")
                )
            self.root.after(0, lambda i=idx: self.progress.configure(value=i))
        if all_rows:
            self.active_df = pd.DataFrame(all_rows).fillna("")
            self.root.after(0, self.populate_preview)
        else:
            self.active_df = None
            self.root.after(0, self.populate_preview)
            self.root.after(
                0, lambda: messagebox.showwarning("!", self.t("no_text_msg"))
            )
        self.root.after(0, self.on_processing_finished)

    def populate_preview(self):
        self.tree.delete(*self.tree.get_children())
        if self.active_df is None or self.active_df.empty:
            self.tree["columns"] = ()
            self.btn_export.config(state=tk.DISABLED)
            return
        columns = list(self.active_df.columns)
        self.tree["columns"] = columns
        cols = self.t("cols")
        wide_cols = {cols["text"], cols["desc"]}
        for col in columns:
            self.tree.heading(col, text=col)
            width = 240 if col in wide_cols else 140
            self.tree.column(col, width=width, minwidth=80, anchor=tk.W)
        for _, row in self.active_df.iterrows():
            self.tree.insert("", tk.END, values=list(row))
        self.btn_export.config(state=tk.NORMAL)
        self.append_log("[OK] Preview ready. Double-click cells to edit.")

    def delete_selected_rows(self, event=None):
        if self._edit_commit:
            return
        selected = self.tree.selection()
        if not selected:
            return
        for item in selected:
            self.tree.delete(item)
        if not self.tree.get_children():
            self.active_df = None
            self.btn_export.config(state=tk.DISABLED)

    def show_column_context_menu(self, event):
        col_id = self.tree.identify_column(event.x)
        if not col_id:
            return
        col_idx = int(col_id.replace("#", "")) - 1
        columns = list(self.tree["columns"])
        if len(columns) <= 1 or col_idx < 0 or col_idx >= len(columns):
            return
        target_col = columns[col_idx]
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(
            label=f"✕ {target_col}",
            command=lambda: self.delete_column(col_idx),
        )
        menu.tk_popup(event.x_root, event.y_root)

    def delete_column(self, col_idx):
        columns = list(self.tree["columns"])
        if len(columns) <= 1:
            return
        remaining_cols = [c for i, c in enumerate(columns) if i != col_idx]
        current_rows = []
        for rid in self.tree.get_children():
            vals = list(self.tree.item(rid, "values"))
            new_vals = [v for i, v in enumerate(vals) if i != col_idx]
            current_rows.append(new_vals)
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = remaining_cols
        cols = self.t("cols")
        wide_cols = {cols["text"], cols["desc"]}
        for col in remaining_cols:
            self.tree.heading(col, text=col)
            width = 240 if col in wide_cols else 140
            self.tree.column(col, width=width, minwidth=80, anchor=tk.W)
        for row_vals in current_rows:
            self.tree.insert("", tk.END, values=row_vals)

    def edit_cell(self, event):
        if self._edit_commit:
            self._edit_commit()
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell":
            return
        row_id = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        col_idx = int(col_id.replace("#", "")) - 1
        bbox = self.tree.bbox(row_id, col_id)
        if not bbox:
            return
        x, y, w, h = bbox
        current_val = self.tree.item(row_id, "values")[col_idx]
        self.edit_entry = ttk.Entry(self.tree)
        self.edit_entry.place(x=x, y=y, width=w, height=h)
        self.edit_entry.insert(0, current_val)
        self.edit_entry.selection_range(0, tk.END)
        self.edit_entry.focus()

        def save_edit(e=None):
            if not self.edit_entry:
                return
            new_val = self.edit_entry.get()
            values = list(self.tree.item(row_id, "values"))
            values[col_idx] = new_val
            self.tree.item(row_id, values=values)
            entry = self.edit_entry
            self.edit_entry = None
            self._edit_commit = None
            entry.destroy()

        def cancel_edit(e=None):
            if self.edit_entry:
                entry = self.edit_entry
                self.edit_entry = None
                self._edit_commit = None
                entry.destroy()

        self._edit_commit = save_edit
        self.edit_entry.bind("<Return>", save_edit)
        self.edit_entry.bind("<FocusOut>", save_edit)
        self.edit_entry.bind("<Escape>", cancel_edit)

    def save_excel(self):
        if self._edit_commit:
            self._edit_commit()
        row_ids = self.tree.get_children()
        if not row_ids:
            messagebox.showwarning("!", self.t("warn_no_data"))
            return
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel File", "*.xlsx")],
            initialfile="Geschwind_OCR_Table.xlsx",
            title=self.t("save_title"),
        )
        if not save_path:
            return
        try:
            columns = list(self.tree["columns"])
            rows = [self.tree.item(rid, "values") for rid in row_ids]
            export_to_excel(save_path, columns, rows)
            self.append_log(f"[SAVED] {save_path}")
            messagebox.showinfo(self.t("done_title"), self.t("done_msg"))
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def on_processing_finished(self):
        self.is_processing = False
        state = tk.NORMAL if self.engine_ready else tk.DISABLED
        self.btn_start.config(state=state)
        self.btn_files.config(state=state)
        self.btn_folder.config(state=state)
        self.btn_clear.config(state=tk.NORMAL)
        export_state = tk.NORMAL if self.tree.get_children() else tk.DISABLED
        self.btn_export.config(state=export_state)
        self.append_log("[DONE] Processing finished.")


if __name__ == "__main__":
    root = tk.Tk()
    style = ttk.Style()
    if "clam" in style.theme_names():
        style.theme_use("clam")
    app = GeschwindOCRApp(root)
    root.mainloop()
