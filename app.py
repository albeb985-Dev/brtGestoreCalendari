import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from engine import TARGET_FIELDS, load_config, save_config, run_merge


class GareMergerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Unione Gare PGS & FIPAV")
        self.geometry("820x700")
        self.minsize(720, 600)

        self.cfg = load_config()
        self.group_vars = {}
        self.output_col_vars = {}
        self.transcoding_map = {}
        self._build_ui()
        self._load_values_to_ui()

    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # Percorsi Template e File Complessivo
        frm_files = ttk.LabelFrame(self, text="File Template e File Output")
        frm_files.pack(fill="x", **pad)

        self.var_template = tk.StringVar()
        self.var_output = tk.StringVar()

        ttk.Label(frm_files, text="Template (.xlsx):").grid(row=0, column=0, sticky="w", padx=6, pady=4)
        ttk.Entry(frm_files, textvariable=self.var_template, width=56).grid(row=0, column=1, padx=4, pady=4)
        ttk.Button(frm_files, text="Sfoglia...", command=self._browse_template).grid(row=0, column=2, padx=4)

        ttk.Label(frm_files, text="Output (.xlsx):").grid(row=1, column=0, sticky="w", padx=6, pady=4)
        ttk.Entry(frm_files, textvariable=self.var_output, width=56).grid(row=1, column=1, padx=4, pady=4)
        ttk.Button(frm_files, text="Salva come...", command=self._browse_output).grid(row=1, column=2, padx=4)

        # Notebook principale
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, **pad)

        tab_out = ttk.Frame(self.notebook)
        self.notebook.add(tab_out, text="File Output (3 Fogli)")
        self._build_output_tab(tab_out)

        for gname in ("PGS", "FIPAV"):
            tab = ttk.Frame(self.notebook)
            self.notebook.add(tab, text=f"Setup {gname}")
            self._build_group_tab(tab, gname)

        tab_trans = ttk.Frame(self.notebook)
        self.notebook.add(tab_trans, text="Trascodifica Campi")
        self._build_transcoding_tab(tab_trans)

        # Pulsanti azione
        frm_btn = ttk.Frame(self)
        frm_btn.pack(fill="x", padx=8, pady=6)
        ttk.Button(frm_btn, text="Salva Setup", command=self._on_save).pack(side="left", padx=4)
        ttk.Button(frm_btn, text="Genera File Output", command=self._on_run).pack(side="right", padx=4)

        # Log
        frm_log = ttk.LabelFrame(self, text="Log elaborazione")
        frm_log.pack(fill="both", expand=False, **pad)
        self.txt_log = tk.Text(frm_log, height=7, state="disabled")
        self.txt_log.pack(fill="both", expand=True, padx=4, pady=4)

    def _build_output_tab(self, parent):
        self.var_target_sheet = tk.StringVar()
        self.var_pgs_sheet = tk.StringVar()
        self.var_fipav_sheet = tk.StringVar()
        self.var_out_header_row = tk.StringVar()
        self.var_start_row = tk.StringVar()
        self.var_mio_comune = tk.StringVar()
        self.var_occ_inizio = tk.StringVar()
        self.var_occ_fine = tk.StringVar()

        frm_top = ttk.Frame(parent)
        frm_top.pack(fill="x", padx=8, pady=8)

        ttk.Label(frm_top, text="Foglio Totale:").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_target_sheet, width=18).grid(row=0, column=1, sticky="w", padx=(4, 14))

        ttk.Label(frm_top, text="Foglio PGS:").grid(row=0, column=2, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_pgs_sheet, width=18).grid(row=0, column=3, sticky="w", padx=(4, 14))

        ttk.Label(frm_top, text="Foglio FIPAV:").grid(row=0, column=4, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_fipav_sheet, width=18).grid(row=0, column=5, sticky="w", padx=4)

        ttk.Label(frm_top, text="Riga intestazioni:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_out_header_row, width=6).grid(row=1, column=1, sticky="w", padx=4)

        ttk.Label(frm_top, text="Riga inizio dati:").grid(row=1, column=2, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_start_row, width=6).grid(row=1, column=3, sticky="w", padx=4)

        ttk.Label(frm_top, text="Mio Comune:").grid(row=1, column=4, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_mio_comune, width=18).grid(row=1, column=5, sticky="w", padx=4)

        ttk.Label(frm_top, text="Anticipo inizio (h):").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_occ_inizio, width=6).grid(row=2, column=1, sticky="w", padx=4)

        ttk.Label(frm_top, text="Durata fine (h):").grid(row=2, column=2, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=self.var_occ_fine, width=6).grid(row=2, column=3, sticky="w", padx=4)

        frm_cols = ttk.LabelFrame(
            parent,
            text="Colonna di destinazione nei 3 fogli per ciascun dato (lettera A, B... o nome intestazione; vuoto = non scrivere)",
        )
        frm_cols.pack(fill="both", expand=True, padx=8, pady=4)

        for idx, field in enumerate(TARGET_FIELDS):
            var = tk.StringVar()
            self.output_col_vars[field] = var
            r = idx // 2
            c = (idx % 2) * 2
            ttk.Label(frm_cols, text=f"{field}:").grid(row=r, column=c, sticky="w", padx=(12, 4), pady=5)
            ttk.Entry(frm_cols, textvariable=var, width=22).grid(row=r, column=c + 1, sticky="w", padx=(0, 16), pady=5)

    def _build_group_tab(self, parent, group_name: str):
        vars_dict = {
            "folder_path": tk.StringVar(),
            "sheet_name": tk.StringVar(),
            "header_row": tk.StringVar(),
            "data_start_row": tk.StringVar(),
            "columns": {f: tk.StringVar() for f in TARGET_FIELDS if f != "Tipo"},
        }
        self.group_vars[group_name] = vars_dict

        frm_top = ttk.Frame(parent)
        frm_top.pack(fill="x", padx=8, pady=6)

        ttk.Label(frm_top, text="Cartella (.xlsx / .csv):").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=vars_dict["folder_path"], width=50).grid(row=0, column=1, padx=4)
        ttk.Button(
            frm_top,
            text="Cartella...",
            command=lambda g=group_name: self._browse_folder(g),
        ).grid(row=0, column=2, padx=4)

        ttk.Label(frm_top, text="Nome foglio (.xlsx, opz.):").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(frm_top, textvariable=vars_dict["sheet_name"], width=22).grid(row=1, column=1, sticky="w", padx=4)

        frm_rows = ttk.Frame(frm_top)
        frm_rows.grid(row=2, column=0, columnspan=3, sticky="w", pady=3)
        ttk.Label(frm_rows, text="Riga intestazioni:").pack(side="left")
        ttk.Entry(frm_rows, textvariable=vars_dict["header_row"], width=6).pack(side="left", padx=(4, 16))
        ttk.Label(frm_rows, text="Riga inizio dati:").pack(side="left")
        ttk.Entry(frm_rows, textvariable=vars_dict["data_start_row"], width=6).pack(side="left", padx=4)

        frm_cols = ttk.LabelFrame(
            parent,
            text="Origine dati (nome colonna, lettera A, B..., cella fissa es. A1, o vuoto se assente)",
        )
        frm_cols.pack(fill="both", expand=True, padx=8, pady=4)

        for idx, (field, var) in enumerate(vars_dict["columns"].items()):
            r = idx // 2
            c = (idx % 2) * 2
            ttk.Label(frm_cols, text=f"{field}:").grid(row=r, column=c, sticky="w", padx=(10, 4), pady=4)
            ttk.Entry(frm_cols, textvariable=var, width=22).grid(row=r, column=c + 1, sticky="w", padx=(0, 14), pady=4)

    def _build_transcoding_tab(self, parent):
        frm_input = ttk.Frame(parent)
        frm_input.pack(fill="x", padx=8, pady=8)

        self.var_trans_orig = tk.StringVar()
        self.var_trans_dest = tk.StringVar()

        ttk.Label(frm_input, text="Nome nel file:").grid(row=0, column=0, sticky="w", padx=(0, 4), pady=4)
        ttk.Entry(frm_input, textvariable=self.var_trans_orig, width=26).grid(row=0, column=1, padx=(0, 12), pady=4)

        ttk.Label(frm_input, text="Nome trascodificato:").grid(row=0, column=2, sticky="w", padx=(0, 4), pady=4)
        ttk.Entry(frm_input, textvariable=self.var_trans_dest, width=26).grid(row=0, column=3, padx=(0, 12), pady=4)

        ttk.Button(frm_input, text="Aggiungi / Aggiorna", command=self._on_add_transcoding).grid(row=0, column=4, padx=4)
        ttk.Button(frm_input, text="Rimuovi selezionato", command=self._on_del_transcoding).grid(row=0, column=5, padx=4)

        frm_tree = ttk.Frame(parent)
        frm_tree.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        self.tree_trans = ttk.Treeview(frm_tree, columns=("orig", "dest"), show="headings", height=10)
        self.tree_trans.heading("orig", text="Nome nel file")
        self.tree_trans.heading("dest", text="Nome trascodificato")
        self.tree_trans.column("orig", width=320)
        self.tree_trans.column("dest", width=320)
        self.tree_trans.pack(side="left", fill="both", expand=True)
        self.tree_trans.bind("<<TreeviewSelect>>", self._on_select_transcoding)

        sb = ttk.Scrollbar(frm_tree, orient="vertical", command=self.tree_trans.yview)
        sb.pack(side="right", fill="y")
        self.tree_trans.configure(yscrollcommand=sb.set)

    def _refresh_transcoding_tree(self):
        for item in self.tree_trans.get_children():
            self.tree_trans.delete(item)
        for orig, dest in self.transcoding_map.items():
            self.tree_trans.insert("", "end", values=(orig, dest))

    def _on_select_transcoding(self, _event=None):
        sel = self.tree_trans.selection()
        if not sel:
            return
        vals = self.tree_trans.item(sel[0], "values")
        if len(vals) >= 2:
            self.var_trans_orig.set(vals[0])
            self.var_trans_dest.set(vals[1])

    def _on_add_transcoding(self):
        orig = self.var_trans_orig.get().strip()
        dest = self.var_trans_dest.get().strip()
        if not orig or not dest:
            messagebox.showwarning("Attenzione", "Inserisci sia il nome nel file che il nome trascodificato.")
            return
        self.transcoding_map[orig] = dest
        self._refresh_transcoding_tree()
        self.var_trans_orig.set("")
        self.var_trans_dest.set("")

    def _on_del_transcoding(self):
        sel = self.tree_trans.selection()
        if not sel:
            return
        for item in sel:
            vals = self.tree_trans.item(item, "values")
            if vals:
                self.transcoding_map.pop(vals[0], None)
        self._refresh_transcoding_tree()

    def _browse_template(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.var_template.set(path)

    def _browse_output(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.var_output.set(path)

    def _browse_folder(self, group_name: str):
        folder = filedialog.askdirectory()
        if folder:
            self.group_vars[group_name]["folder_path"].set(folder)

    def _load_values_to_ui(self):
        self.var_template.set(str(self.cfg.get("template_path") or ""))
        self.var_output.set(self.cfg.get("output_path") or "output_gare.xlsx")
        self.var_target_sheet.set(self.cfg.get("target_sheet") or "Totale")
        self.var_pgs_sheet.set(self.cfg.get("pgs_sheet") or "PGS")
        self.var_fipav_sheet.set(self.cfg.get("fipav_sheet") or "FIPAV")
        self.var_out_header_row.set(str(self.cfg.get("output_header_row") or 1))
        self.var_start_row.set(str(self.cfg.get("output_start_row") or 2))
        self.var_mio_comune.set(str(self.cfg.get("mio_comune") or ""))
        self.var_occ_inizio.set(str(self.cfg.get("occupazione_inizio_ore") if self.cfg.get("occupazione_inizio_ore") not in (None, "") else 1))
        self.var_occ_fine.set(str(self.cfg.get("occupazione_fine_ore") if self.cfg.get("occupazione_fine_ore") not in (None, "") else 1.5))

        default_letters = ["A", "B", "C", "D", "E", "F", "G", "H", "I"]
        out_cols = self.cfg.get("output_columns") or {}
        for idx, field in enumerate(TARGET_FIELDS):
            fallback = default_letters[idx] if idx < len(default_letters) else ""
            val = out_cols[field] if field in out_cols else fallback
            self.output_col_vars[field].set(str(val or ""))

        groups_cfg = self.cfg.get("groups") or {}
        for gname, gvars in self.group_vars.items():
            gcfg = groups_cfg.get(gname) or {}
            gvars["folder_path"].set(str(gcfg.get("folder_path") or ""))
            gvars["sheet_name"].set(str(gcfg.get("sheet_name") or ""))
            gvars["header_row"].set(str(gcfg.get("header_row") or 1))
            gvars["data_start_row"].set(str(gcfg.get("data_start_row") or 2))
            cols = gcfg.get("columns") or {}
            for field, fvar in gvars["columns"].items():
                fvar.set(str(cols.get(field) or ""))

        raw_trans = self.cfg.get("campo_transcoding") or {}
        self.transcoding_map = {
            str(k).strip(): str(v).strip()
            for k, v in raw_trans.items()
            if str(k).strip() and str(v).strip()
        }
        self._refresh_transcoding_tree()

    def _collect_ui_to_config(self) -> dict:
        cfg = {
            "template_path": self.var_template.get().strip(),
            "output_path": self.var_output.get().strip(),
            "target_sheet": self.var_target_sheet.get().strip() or "Totale",
            "pgs_sheet": self.var_pgs_sheet.get().strip() or "PGS",
            "fipav_sheet": self.var_fipav_sheet.get().strip() or "FIPAV",
            "output_header_row": int(self.var_out_header_row.get().strip() or 1),
            "output_start_row": int(self.var_start_row.get().strip() or 2),
            "mio_comune": self.var_mio_comune.get().strip(),
            "occupazione_inizio_ore": float((self.var_occ_inizio.get().strip() or "1").replace(",", ".")),
            "occupazione_fine_ore": float((self.var_occ_fine.get().strip() or "1.5").replace(",", ".")),
            "campo_transcoding": dict(self.transcoding_map),
            "output_columns": {
                field: var.get().strip() for field, var in self.output_col_vars.items()
            },
            "groups": {},
        }
        for gname, gvars in self.group_vars.items():
            cfg["groups"][gname] = {
                "folder_path": gvars["folder_path"].get().strip(),
                "sheet_name": gvars["sheet_name"].get().strip() or None,
                "header_row": int(gvars["header_row"].get().strip() or 1),
                "data_start_row": int(gvars["data_start_row"].get().strip() or 2),
                "columns": {f: v.get().strip() for f, v in gvars["columns"].items()},
            }
        return cfg

    def _log(self, msg: str):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", msg + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")
        self.update_idletasks()

    def _on_save(self):
        try:
            self.cfg = self._collect_ui_to_config()
            save_config(self.cfg)
            self._log("Configurazione salvata in config.json.")
        except Exception as exc:
            messagebox.showerror("Errore salvataggio", str(exc))

    def _on_run(self):
        try:
            self.cfg = self._collect_ui_to_config()
            save_config(self.cfg)
            self.txt_log.configure(state="normal")
            self.txt_log.delete("1.0", "end")
            self.txt_log.configure(state="disabled")
            run_merge(self.cfg, log_fn=self._log)
            messagebox.showinfo("Fatto", "File output (Totale, PGS, FIPAV) generato con successo.")
        except Exception as exc:
            self._log(f"ERRORE: {exc}")
            messagebox.showerror("Errore elaborazione", str(exc))


if __name__ == "__main__":
    GareMergerApp().mainloop()
