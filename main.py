import locale
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from rapidocr import RapidOCR

from excel_exporter import excele_aktar
from ocr_engine import goruntu_on_isleme, kutulari_tabloya_donustur
from translations import CEVIRILER, LISANS_METNI


class GeschwindOCRUygulamasi:
    def __init__(self, root):
        self.root = root
        raw_lang = (locale.getlocale()[0] or os.environ.get("LANG") or os.environ.get("LC_ALL") or "EN")[:2].upper()
        self.dil = raw_lang if raw_lang in CEVIRILER else "EN"
        self.dil_var = tk.StringVar(value=self.dil)
        self.motor_hazir = False
        self.ocr_engine = None
        self.secili_dosyalar = []
        self.islem_devam_ediyor = False
        self.aktif_df = None
        self.edit_entry = None
        self.root.geometry("1040x700")
        self.root.minsize(860, 580)
        self.arayuz_olustur()
        self.dili_uygula()
        threading.Thread(target=self.motoru_baslat, daemon=True).start()

    def t(self, anahtar):
        return CEVIRILER[self.dil][anahtar]

    def arayuz_olustur(self):
        # Üst Çubuk
        ust_frame = ttk.Frame(self.root, padding=(10, 8))
        ust_frame.pack(fill=tk.X)
        self.durum_etiketi = ttk.Label(
            ust_frame, foreground="#d9534f", font=("Segoe UI", 10, "bold")
        )
        self.durum_etiketi.pack(side=tk.LEFT)

        dil_frame = ttk.Frame(ust_frame)
        dil_frame.pack(side=tk.RIGHT)
        ttk.Label(dil_frame, text="🌐").pack(side=tk.LEFT, padx=(0, 4))
        self.combo_dil = ttk.Combobox(
            dil_frame,
            textvariable=self.dil_var,
            values=list(CEVIRILER.keys()),
            state="readonly",
            width=5,
        )
        self.combo_dil.pack(side=tk.LEFT)
        self.combo_dil.bind("<<ComboboxSelected>>", self.dil_degisti)

        # Ayarlar Paneli
        self.ayar_frame = ttk.LabelFrame(self.root, padding=8)
        self.ayar_frame.pack(fill=tk.X, padx=10, pady=4)
        self.lbl_doc_type = ttk.Label(self.ayar_frame)
        self.lbl_doc_type.grid(row=0, column=0, sticky=tk.W, padx=5, pady=4)
        self.belge_turu_idx = 0
        self.combo_belge = ttk.Combobox(
            self.ayar_frame, state="readonly", width=36
        )
        self.combo_belge.grid(row=0, column=1, sticky=tk.W, padx=5, pady=4)
        self.combo_belge.bind(
            "<<ComboboxSelected>>",
            lambda e: setattr(
                self, "belge_turu_idx", self.combo_belge.current()
            ),
        )

        self.lbl_perf_mode = ttk.Label(self.ayar_frame)
        self.lbl_perf_mode.grid(row=0, column=2, sticky=tk.W, padx=12, pady=4)
        self.perf_modu_idx = 1
        self.combo_perf = ttk.Combobox(
            self.ayar_frame, state="readonly", width=30
        )
        self.combo_perf.grid(row=0, column=3, sticky=tk.W, padx=5, pady=4)
        self.combo_perf.bind(
            "<<ComboboxSelected>>",
            lambda e: setattr(self, "perf_modu_idx", self.combo_perf.current()),
        )

        self.deskew_var = tk.BooleanVar(value=True)
        self.chk_deskew = ttk.Checkbutton(
            self.ayar_frame, variable=self.deskew_var
        )
        self.chk_deskew.grid(row=0, column=4, sticky=tk.W, padx=12, pady=4)

        # Aksiyon Butonları
        btn_frame = ttk.Frame(self.root, padding=(10, 6))
        btn_frame.pack(fill=tk.X)
        self.btn_dosya = ttk.Button(
            btn_frame, command=self.dosya_sec, state=tk.DISABLED
        )
        self.btn_dosya.pack(side=tk.LEFT, padx=3)
        self.btn_klasor = ttk.Button(
            btn_frame, command=self.klasor_sec, state=tk.DISABLED
        )
        self.btn_klasor.pack(side=tk.LEFT, padx=3)
        self.btn_temizle = ttk.Button(btn_frame, command=self.listeyi_temizle)
        self.btn_temizle.pack(side=tk.LEFT, padx=3)
        self.btn_hakkinda = ttk.Button(
            btn_frame, command=self.hakkinda_penceresi
        )
        self.btn_hakkinda.pack(side=tk.LEFT, padx=3)
        self.btn_export = ttk.Button(
            btn_frame, command=self.excele_kaydet, state=tk.DISABLED
        )
        self.btn_export.pack(side=tk.RIGHT, padx=3)
        self.btn_baslat = ttk.Button(
            btn_frame, command=self.islemi_baslat, state=tk.DISABLED
        )
        self.btn_baslat.pack(side=tk.RIGHT, padx=3)

        # Ana İçerik Alanı
        orta_paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        orta_paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)

        # Sol Panel
        sol_panel = ttk.Frame(orta_paned)
        orta_paned.add(sol_panel, weight=1)
        self.sol_liste_frame = ttk.LabelFrame(sol_panel, padding=4)
        self.sol_liste_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 4))
        self.listbox_dosyalar = tk.Listbox(
            self.sol_liste_frame, selectmode=tk.EXTENDED, height=8
        )
        self.listbox_dosyalar.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_sol = ttk.Scrollbar(
            self.sol_liste_frame,
            orient=tk.VERTICAL,
            command=self.listbox_dosyalar.yview,
        )
        sb_sol.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox_dosyalar.config(yscrollcommand=sb_sol.set)

        self.sag_log_frame = ttk.LabelFrame(sol_panel, padding=4)
        self.sag_log_frame.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        self.txt_log = tk.Text(
            self.sag_log_frame,
            wrap=tk.WORD,
            state=tk.DISABLED,
            font=("Consolas", 9),
            height=8,
        )
        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_sag = ttk.Scrollbar(
            self.sag_log_frame, orient=tk.VERTICAL, command=self.txt_log.yview
        )
        sb_sag.pack(side=tk.RIGHT, fill=tk.Y)
        self.txt_log.config(yscrollcommand=sb_sag.set)

        # Sağ Panel: Canlı Düzenlenebilir Tablo (Treeview)
        self.preview_frame = ttk.LabelFrame(orta_paned, padding=5)
        orta_paned.add(self.preview_frame, weight=3)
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
        self.tree.bind("<Double-1>", self.hucre_duzenle)
        self.tree.bind("<Delete>", self.secili_satirlari_sil)
        self.tree.bind("<Button-3>", self.sutun_sag_tik_menu)

        # Alt İlerleme Çubuğu
        alt_frame = ttk.Frame(self.root, padding=(10, 6))
        alt_frame.pack(fill=tk.X)
        self.progress = ttk.Progressbar(alt_frame, mode="determinate")
        self.progress.pack(fill=tk.X)

    def dil_degisti(self, event=None):
        self.dil = self.dil_var.get()
        self.dili_uygula()

    def dili_uygula(self):
        self.root.title(self.t("title"))
        self.durum_etiketi.config(
            text=self.t("ready") if self.motor_hazir else self.t("loading")
        )
        self.ayar_frame.config(text=self.t("settings"))
        self.lbl_doc_type.config(text=self.t("doc_type"))
        self.lbl_perf_mode.config(text=self.t("perf_mode"))
        self.chk_deskew.config(text=self.t("deskew_chk"))
        self.combo_belge.config(values=self.t("doc_options"))
        self.combo_belge.current(self.belge_turu_idx)
        self.combo_perf.config(values=self.t("perf_options"))
        self.combo_perf.current(self.perf_modu_idx)
        self.btn_dosya.config(text=self.t("btn_files"))
        self.btn_klasor.config(text=self.t("btn_folder"))
        self.btn_temizle.config(text=self.t("btn_clear"))
        self.btn_hakkinda.config(text=self.t("btn_about"))
        self.btn_baslat.config(text=self.t("btn_start"))
        self.btn_export.config(text=self.t("btn_export"))
        self.sol_liste_frame.config(text=self.t("list_title"))
        self.sag_log_frame.config(text=self.t("log_title"))
        self.preview_frame.config(text=self.t("preview_title"))

    def hakkinda_penceresi(self):
        pencere = tk.Toplevel(self.root)
        pencere.title(self.t("about_title"))
        pencere.geometry("540x360")
        pencere.resizable(False, False)
        ttk.Label(
            pencere,
            text=self.t("about_desc"),
            wraplength=500,
            justify=tk.LEFT,
            font=("Segoe UI", 10, "bold"),
            padding=12,
        ).pack(fill=tk.X)
        txt = tk.Text(pencere, wrap=tk.WORD, font=("Consolas", 9), height=12)
        txt.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))
        txt.insert(tk.END, LISANS_METNI)
        txt.config(state=tk.DISABLED)

    def log_yaz(self, mesaj):
        self.txt_log.config(state=tk.NORMAL)
        self.txt_log.insert(tk.END, mesaj + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state=tk.DISABLED)

    def motoru_baslat(self):
        try:
            self.ocr_engine = RapidOCR()
            self.root.after(0, self.motor_hazir_ui)
        except Exception as e:
            self.root.after(
                0, lambda: messagebox.showerror("Error", f"OCR Init Error: {e}")
            )

    def motor_hazir_ui(self):
        self.motor_hazir = True
        self.durum_etiketi.config(text=self.t("ready"), foreground="#28a745")
        self.btn_dosya.config(state=tk.NORMAL)
        self.btn_klasor.config(state=tk.NORMAL)
        self.btn_baslat.config(state=tk.NORMAL)
        self.log_yaz("[OK] ONNX OCR Engine Ready.")

    def dosya_sec(self):
        dosyalar = filedialog.askopenfilenames(
            filetypes=[
                (
                    "Image Files",
                    "*.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff",
                )
            ]
        )
        if dosyalar:
            for d in dosyalar:
                if d not in self.secili_dosyalar:
                    self.secili_dosyalar.append(d)
                    self.listbox_dosyalar.insert(tk.END, os.path.basename(d))
            self.log_yaz(
                f"[+] +{len(dosyalar)} | Total: {len(self.secili_dosyalar)}"
            )

    def klasor_sec(self):
        klasor = filedialog.askdirectory()
        if klasor:
            uzantilar = (".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff")
            eklenen = 0
            for dosya_adi in sorted(os.listdir(klasor)):
                if dosya_adi.lower().endswith(uzantilar):
                    tam_yol = os.path.join(klasor, dosya_adi)
                    if tam_yol not in self.secili_dosyalar:
                        self.secili_dosyalar.append(tam_yol)
                        self.listbox_dosyalar.insert(tk.END, dosya_adi)
                        eklenen += 1
            self.log_yaz(f"[+] +{eklenen} | Total: {len(self.secili_dosyalar)}")

    def listeyi_temizle(self):
        if self.islem_devam_ediyor:
            return
        self.secili_dosyalar.clear()
        self.listbox_dosyalar.delete(0, tk.END)
        self.tree.delete(*self.tree.get_children())
        self.aktif_df = None
        self.btn_export.config(state=tk.DISABLED)
        self.progress["value"] = 0

    def islemi_baslat(self):
        if not self.secili_dosyalar:
            messagebox.showwarning("!", self.t("warn_no_file"))
            return
        if self.islem_devam_ediyor:
            return
        self.islem_devam_ediyor = True
        self.btn_baslat.config(state=tk.DISABLED)
        self.btn_export.config(state=tk.DISABLED)
        self.btn_dosya.config(state=tk.DISABLED)
        self.btn_klasor.config(state=tk.DISABLED)
        self.progress["maximum"] = len(self.secili_dosyalar)
        self.progress["value"] = 0
        threading.Thread(target=self.ocr_islem_dongusu, daemon=True).start()

    def ocr_islem_dongusu(self):
        tum_veriler = []
        belge_idx = self.belge_turu_idx
        perf_idx = self.perf_modu_idx
        deskew_aktif = self.deskew_var.get()
        tablo_modu = belge_idx in (0, 2)
        use_cls = belge_idx in (1, 2)

        for idx, yol in enumerate(self.secili_dosyalar, start=1):
            dosya_adi = os.path.basename(yol)
            self.root.after(
                0,
                lambda d=dosya_adi, i=idx: self.log_yaz(
                    f"[{i}/{len(self.secili_dosyalar)}] {d}"
                ),
            )
            try:
                islenmis_img = goruntu_on_isleme(
                    yol, belge_idx, perf_idx, deskew_aktif
                )
                if islenmis_img is None:
                    continue
                result = self.ocr_engine(islenmis_img, use_cls=use_cls)
                if result.boxes is not None and len(result.boxes) > 0:
                    if tablo_modu:
                        tablo_satirlari = kutulari_tabloya_donustur(
                            dosya_adi, result.boxes, result.txts, result.scores
                        )
                        tum_veriler.extend(tablo_satirlari)
                        self.root.after(
                            0,
                            lambda r=len(tablo_satirlari): self.log_yaz(
                                f"  -> {r} table rows"
                            ),
                        )
                    else:
                        for box, text, score in zip(
                            result.boxes, result.txts, result.scores
                        ):
                            x_min = int(min(pt[0] for pt in box))
                            y_center = int(sum(pt[1] for pt in box) / len(box))
                            satir_grubu = round(y_center / 18) * 18
                            tum_veriler.append({
                                "File_Name": dosya_adi,
                                "Satir_Y": satir_grubu,
                                "Column_X": x_min,
                                "Okunan_Metin": text,
                                "Guven_Skoru": round(float(score), 4),
                            })
                        self.root.after(
                            0,
                            lambda c=len(result.txts): self.log_yaz(
                                f"  -> {c} blocks"
                            ),
                        )
            except Exception as e:
                self.root.after(
                    0, lambda err=str(e): self.log_yaz(f"  -> ERR: {err}")
                )
            self.root.after(0, lambda i=idx: self.progress.configure(value=i))

        if tum_veriler:
            df = pd.DataFrame(tum_veriler).fillna("")
            if not tablo_modu:
                df = df.sort_values(by=["File_Name", "Satir_Y", "Column_X"])
            self.aktif_df = df
            self.root.after(0, self.onizlemeyi_doldur)
        else:
            self.root.after(
                0, lambda: messagebox.showwarning("!", self.t("no_text_msg"))
            )
        self.root.after(0, self.islem_bitti_ui)

    def onizlemeyi_doldur(self):
        self.tree.delete(*self.tree.get_children())
        if self.aktif_df is None or self.aktif_df.empty:
            return
        sutunlar = list(self.aktif_df.columns)
        self.tree["columns"] = sutunlar
        for col in sutunlar:
            self.tree.heading(col, text=col)
            genislik = 160 if col != "File_Name" else 140
            self.tree.column(col, width=genislik, minwidth=80, anchor=tk.W)
        for _, row in self.aktif_df.iterrows():
            self.tree.insert("", tk.END, values=list(row))
        self.btn_export.config(state=tk.NORMAL)
        self.log_yaz("[OK] Preview ready. Double-click cells to edit.")

    def secili_satirlari_sil(self, event=None):
        """Tabloda seçili olan satır(lar)ı Delete tuşuyla siler."""
        if self.edit_entry:
            return
        secili = self.tree.selection()
        if not secili:
            return
        for item in secili:
            self.tree.delete(item)
        if not self.tree.get_children():
            self.btn_export.config(state=tk.DISABLED)

    def sutun_sag_tik_menu(self, event):
        """Sağ tıklanan sütunu silmek için açılır menü gösterir."""
        col_id = self.tree.identify_column(event.x)
        if not col_id:
            return
        col_idx = int(col_id.replace("#", "")) - 1
        sutunlar = list(self.tree["columns"])
        if len(sutunlar) <= 1 or col_idx < 0 or col_idx >= len(sutunlar):
            return
        hedef_sutun = sutunlar[col_idx]
        menu = tk.Menu(self.root, tearoff=0)
        menu.add_command(
            label=f"✕ {hedef_sutun}",
            command=lambda: self.sutunu_sil(col_idx),
        )
        menu.tk_popup(event.x_root, event.y_root)

    def sutunu_sil(self, col_idx):
        """Belirtilen indeksteki sütunu tablodan tamamen kaldırır."""
        sutunlar = list(self.tree["columns"])
        if len(sutunlar) <= 1:
            return
        kalan_sutunlar = [c for i, c in enumerate(sutunlar) if i != col_idx]
        mevcut_satirlar = []
        for rid in self.tree.get_children():
            vals = list(self.tree.item(rid, "values"))
            yeni_vals = [v for i, v in enumerate(vals) if i != col_idx]
            mevcut_satirlar.append(yeni_vals)

        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = kalan_sutunlar
        for col in kalan_sutunlar:
            self.tree.heading(col, text=col)
            genislik = 160 if col != "File_Name" else 140
            self.tree.column(col, width=genislik, minwidth=80, anchor=tk.W)
        for row_vals in mevcut_satirlar:
            self.tree.insert("", tk.END, values=row_vals)

    def hucre_duzenle(self, event):
        """Önizleme tablosunda çift tıklanan hücreyi yerinde düzenlemeye açar."""
        if self.edit_entry:
            self.edit_entry.destroy()
            self.edit_entry = None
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
        mevcut_deger = self.tree.item(row_id, "values")[col_idx]
        self.edit_entry = ttk.Entry(self.tree)
        self.edit_entry.place(x=x, y=y, width=w, height=h)
        self.edit_entry.insert(0, mevcut_deger)
        self.edit_entry.focus()

        def kaydet(e=None):
            if not self.edit_entry:
                return
            yeni_deger = self.edit_entry.get()
            degerler = list(self.tree.item(row_id, "values"))
            degerler[col_idx] = yeni_deger
            self.tree.item(row_id, values=degerler)
            self.edit_entry.destroy()
            self.edit_entry = None

        def iptal(e=None):
            if self.edit_entry:
                self.edit_entry.destroy()
                self.edit_entry = None

        self.edit_entry.bind("<Return>", kaydet)
        self.edit_entry.bind("<FocusOut>", kaydet)
        self.edit_entry.bind("<Escape>", iptal)

    def excele_kaydet(self):
        """Önizleme tablosundaki güncel (düzenlenmiş) verileri Excel modülüne aktarır."""
        satir_idler = self.tree.get_children()
        if not satir_idler:
            messagebox.showwarning("!", self.t("warn_no_data"))
            return
        kayit_yolu = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel File", "*.xlsx")],
            initialfile="Geschwind_OCR_Tablo.xlsx",
            title=self.t("save_title"),
        )
        if not kayit_yolu:
            return
        try:
            sutunlar = list(self.tree["columns"])
            veriler = [self.tree.item(rid, "values") for rid in satir_idler]
            excele_aktar(kayit_yolu, sutunlar, veriler)
            self.log_yaz(f"[SAVED] {kayit_yolu}")
            messagebox.showinfo(self.t("done_title"), self.t("done_msg"))
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def islem_bitti_ui(self):
        self.islem_devam_ediyor = False
        self.btn_baslat.config(state=tk.NORMAL)
        self.btn_dosya.config(state=tk.NORMAL)
        self.btn_klasor.config(state=tk.NORMAL)


if __name__ == "__main__":
    root = tk.Tk()
    style = ttk.Style()
    if "clam" in style.theme_names():
        style.theme_use("clam")
    app = GeschwindOCRUygulamasi(root)
    root.mainloop()
