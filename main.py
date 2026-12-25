import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import cv2
import numpy as np
import pandas as pd
from rapidocr import RapidOCR

CEVIRILER = {
    "TR": {
        "title": "Geschwind OCR - Hızlı Belge & Excel Tablo Dönüştürücü",
        "loading": "OCR Motoru hazırlanıyor, lütfen bekleyin...",
        "ready": "Sistem Hazır (ONNX Motoru Aktif)",
        "settings": "Belge Türü ve Performans Ayarları",
        "doc_type": "Belge Türü:",
        "doc_options": [
            "Excel Tablosu (Yan Yana Sütunlu Tablo)",
            "Genel Belge / Serbest Metin (Liste)",
            "Fatura / Fiş (Düşük Kontrast + Tablo)",
            "Kimlik / Kart / Küçük Yazılar",
            "Kitap / Makale / Ekran Görüntüsü",
        ],
        "perf_mode": "Performans Modu:",
        "perf_options": [
            "Yüksek Hız (Düşük RAM / Eski PC)",
            "Dengeli (Önerilen)",
            "Maksimum Kalite (Yavaş)",
        ],
        "btn_files": "Görsel(ler) Seç",
        "btn_folder": "Klasör Seç (Toplu)",
        "btn_clear": "Listeyi Temizle",
        "btn_about": "Hakkında & Lisanslar",
        "btn_start": "OCR Başlat ve Excel'e Aktar",
        "list_title": "İşlenecek Dosyalar",
        "log_title": "Canlı Çıktı ve İşlem Günlüğü",
        "save_title": "Excel Tablosunu Nereye Kaydedelim?",
        "warn_no_file": "Lütfen önce en az bir görsel seçin.",
        "done_title": "Tamamlandı",
        "done_msg": "OCR işlemi bitti ve Excel tablosu oluşturuldu!",
        "no_text_msg": "Hiçbir görselden metin çıkarılamadı.",
        "about_title": "Hakkında ve Açık Kaynak Lisansları",
        "about_desc": (
            "Geschwind OCR\nBelgeleri, faturaları ve görselleri saniyeler"
            " içinde düzenlenebilir Excel tablolarına (.xlsx) dönüştüren hafif"
            " ve hızlı OCR aracı."
        ),
    },
    "EN": {
        "title": "Geschwind OCR - Fast Document & Excel Table Converter",
        "loading": "Initializing OCR Engine, please wait...",
        "ready": "System Ready (ONNX Engine Active)",
        "settings": "Document Type & Performance Settings",
        "doc_type": "Document Type:",
        "doc_options": [
            "Excel Table (Multi-Column Grid)",
            "General Document / Plain Text (List)",
            "Invoice / Receipt (Contrast Boost + Table)",
            "ID Card / Small Text",
            "Book / Article / Screenshot",
        ],
        "perf_mode": "Performance Mode:",
        "perf_options": [
            "High Speed (Low RAM / Old PC)",
            "Balanced (Recommended)",
            "Maximum Quality (Slow)",
        ],
        "btn_files": "Select Image(s)",
        "btn_folder": "Select Folder (Batch)",
        "btn_clear": "Clear List",
        "btn_about": "About & Licenses",
        "btn_start": "Start OCR & Export to Excel",
        "list_title": "Files to Process",
        "log_title": "Live Output & Process Log",
        "save_title": "Save Excel Table As",
        "warn_no_file": "Please select at least one image first.",
        "done_title": "Completed",
        "done_msg": "OCR process finished and Excel table created!",
        "no_text_msg": "No text could be extracted from the images.",
        "about_title": "About & Open Source Licenses",
        "about_desc": (
            "Geschwind OCR\nA lightweight and fast OCR tool that converts"
            " documents, receipts, and images into editable Excel spreadsheets"
            " (.xlsx) in seconds."
        ),
    },
    "DE": {
        "title": "Geschwind OCR - Schneller Dokument- & Excel-Tabellen-Konverter",
        "loading": "OCR-Engine wird gestartet, bitte warten...",
        "ready": "System Bereit (ONNX-Engine Aktiv)",
        "settings": "Dokumenttyp & Leistungseinstellungen",
        "doc_type": "Dokumenttyp:",
        "doc_options": [
            "Excel-Tabelle (Mehrspaltige Tabelle)",
            "Allgemeines Dokument / Freitext (Liste)",
            "Rechnung / Beleg (Kontrast + Tabelle)",
            "Ausweis / Karte / Kleiner Text",
            "Buch / Artikel / Screenshot",
        ],
        "perf_mode": "Leistungsmodus:",
        "perf_options": [
            "Hohe Geschwindigkeit (Wenig RAM / Alter PC)",
            "Ausgewogen (Empfohlen)",
            "Maximale Qualität (Langsam)",
        ],
        "btn_files": "Bild(er) auswählen",
        "btn_folder": "Ordner auswählen (Stapel)",
        "btn_clear": "Liste leeren",
        "btn_about": "Über & Lizenzen",
        "btn_start": "OCR starten & nach Excel exportieren",
        "list_title": "Zu verarbeitende Dateien",
        "log_title": "Live-Ausgabe & Protokoll",
        "save_title": "Excel-Tabelle speichern unter",
        "warn_no_file": "Bitte wählen Sie zuerst mindestens ein Bild aus.",
        "done_title": "Abgeschlossen",
        "done_msg": (
            "OCR-Vorgang beendet und Excel-Tabelle erfolgreich erstellt!"
        ),
        "no_text_msg": "Aus den Bildern konnte kein Text extrahiert werden.",
        "about_title": "Über & Open-Source-Lizenzen",
        "about_desc": (
            "Geschwind OCR\nEin leichtes und schnelles OCR-Tool, das Dokumente,"
            " Rechnungen und Bilder in Sekundenschnelle in bearbeitbare"
            " Excel-Tabellen (.xlsx) umwandelt."
        ),
    },
}

LISANS_METNI = """Kullanılan Açık Kaynak Kütüphaneler / Third-Party Libraries:

- RapidOCR — Apache License 2.0 (Copyright RapidAI)
- ONNX Runtime — MIT License (Copyright Microsoft Corporation)
- OpenCV (opencv-python) — Apache License 2.0 (Copyright OpenCV Team)
- Pandas — BSD 3-Clause License (Copyright PyData Development Team)
- NumPy — BSD 3-Clause License (Copyright NumPy Developers)
- OpenPyXL — MIT License (Copyright Eric Gazoni, Charlie Clark)
- Python & Tkinter — PSF License (Python Software Foundation)
"""


def kutulari_tabloya_donustur(dosya_adi, boxes, txts, scores):
    """2D koordinat analizi ile metinleri gerçek satır ve yan yana sütunlara ayırır."""
    ogeler = []
    for box, text, score in zip(boxes, txts, scores):
        if text is None or not str(text).strip():
            continue
        box_arr = np.asarray(box, dtype=float)
        x_min = float(np.min(box_arr[:, 0]))
        x_max = float(np.max(box_arr[:, 0]))
        y_min = float(np.min(box_arr[:, 1]))
        y_max = float(np.max(box_arr[:, 1]))
        y_center = (y_min + y_max) / 2.0
        height = max(10.0, y_max - y_min)
        ogeler.append({
            "x_min": x_min,
            "x_max": x_max,
            "y_center": y_center,
            "height": height,
            "text": str(text).strip(),
            "score": float(score) if score is not None else 0.0,
        })

    if not ogeler:
        return []

    # 1. Dikey merkeze (y_center) göre yukarıdan aşağıya sırala
    ogeler.sort(key=lambda item: item["y_center"])

    # 2. Dinamik yükseklik toleransı ile aynı satırdaki öğeleri grupla
    satirlar = []
    for oge in ogeler:
        yerlesti = False
        for satir in satirlar:
            ort_y = sum(x["y_center"] for x in satir) / len(satir)
            ort_h = sum(x["height"] for x in satir) / len(satir)
            tolerans = max(16.0, ort_h * 0.65)
            if abs(oge["y_center"] - ort_y) <= tolerans:
                satir.append(oge)
                yerlesti = True
                break
        if not yerlesti:
            satirlar.append([oge])

    # 3. Her satırın kendi içinde soldan sağa (x_min) sırala ve çok yakın parçaları birleştir
    temiz_satirlar = []
    for satir in satirlar:
        satir.sort(key=lambda item: item["x_min"])
        birlesik = []
        for oge in satir:
            if birlesik and (oge["x_min"] - birlesik[-1]["x_max"]) < 12:
                birlesik[-1]["text"] += " " + oge["text"]
                birlesik[-1]["x_max"] = max(birlesik[-1]["x_max"], oge["x_max"])
            else:
                birlesik.append(dict(oge))
        temiz_satirlar.append(birlesik)

    # 4. Belge genelindeki sütun X eksenlerini (kümeleme) belirle
    tum_x = sorted([oge["x_min"] for satir in temiz_satirlar for oge in satir])
    sutun_merkezleri = []
    for x in tum_x:
        if not sutun_merkezleri or abs(x - sutun_merkezleri[-1]) > 55:
            sutun_merkezleri.append(x)
        else:
            sutun_merkezleri[-1] = (sutun_merkezleri[-1] + x) / 2.0

    # 5. Her öğeyi en yakın sütun numarasına yerleştir
    tablo_satirlari = []
    for satir in temiz_satirlar:
        satir_sozluk = {"Dosya_Adi": dosya_adi}
        for i in range(len(sutun_merkezleri)):
            satir_sozluk[f"Sutun_{i+1}"] = ""

        for oge in satir:
            en_yakin_idx = int(
                np.argmin([abs(oge["x_min"] - sx) for sx in sutun_merkezleri])
            )
            anahtar = f"Sutun_{en_yakin_idx+1}"
            if satir_sozluk[anahtar]:
                satir_sozluk[anahtar] += " | " + oge["text"]
            else:
                satir_sozluk[anahtar] = oge["text"]

        tablo_satirlari.append(satir_sozluk)

    return tablo_satirlari


class GeschwindOCRUygulamasi:

    def __init__(self, root):
        self.root = root
        self.dil = "TR"
        self.motor_hazir = False
        self.ocr_engine = None
        self.secili_dosyalar = []
        self.islem_devam_ediyor = False

        self.root.geometry("860x620")
        self.root.minsize(740, 520)

        self.arayuz_olustur()
        self.dili_uygula()
        threading.Thread(target=self.motoru_baslat, daemon=True).start()

    def t(self, anahtar):
        return CEVIRILER[self.dil][anahtar]

    def arayuz_olustur(self):
        ust_frame = ttk.Frame(self.root, padding=10)
        ust_frame.pack(fill=tk.X)

        self.durum_etiketi = ttk.Label(
            ust_frame, foreground="#d9534f", font=("Segoe UI", 10, "bold")
        )
        self.durum_etiketi.pack(side=tk.LEFT)

        dil_frame = ttk.Frame(ust_frame)
        dil_frame.pack(side=tk.RIGHT)
        ttk.Label(dil_frame, text="🌐").pack(side=tk.LEFT, padx=(0, 4))
        self.dil_var = tk.StringVar(value="TR")
        self.combo_dil = ttk.Combobox(
            dil_frame,
            textvariable=self.dil_var,
            values=["TR", "EN", "DE"],
            state="readonly",
            width=5,
        )
        self.combo_dil.pack(side=tk.LEFT)
        self.combo_dil.bind("<<ComboboxSelected>>", self.dil_degisti)

        self.ayar_frame = ttk.LabelFrame(self.root, padding=10)
        self.ayar_frame.pack(fill=tk.X, padx=10, pady=5)

        self.lbl_doc_type = ttk.Label(self.ayar_frame)
        self.lbl_doc_type.grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.belge_turu_idx = 0
        self.combo_belge = ttk.Combobox(
            self.ayar_frame, state="readonly", width=38
        )
        self.combo_belge.grid(row=0, column=1, sticky=tk.W, padx=5, pady=5)
        self.combo_belge.bind(
            "<<ComboboxSelected>>",
            lambda e: setattr(
                self, "belge_turu_idx", self.combo_belge.current()
            ),
        )

        self.lbl_perf_mode = ttk.Label(self.ayar_frame)
        self.lbl_perf_mode.grid(row=0, column=2, sticky=tk.W, padx=15, pady=5)
        self.perf_modu_idx = 1
        self.combo_perf = ttk.Combobox(
            self.ayar_frame, state="readonly", width=32
        )
        self.combo_perf.grid(row=0, column=3, sticky=tk.W, padx=5, pady=5)
        self.combo_perf.bind(
            "<<ComboboxSelected>>",
            lambda e: setattr(
                self, "perf_modu_idx", self.combo_perf.current()
            ),
        )

        btn_frame = ttk.Frame(self.root, padding=10)
        btn_frame.pack(fill=tk.X)
        self.btn_dosya = ttk.Button(
            btn_frame, command=self.dosya_sec, state=tk.DISABLED
        )
        self.btn_dosya.pack(side=tk.LEFT, padx=4)
        self.btn_klasor = ttk.Button(
            btn_frame, command=self.klasor_sec, state=tk.DISABLED
        )
        self.btn_klasor.pack(side=tk.LEFT, padx=4)
        self.btn_temizle = ttk.Button(
            btn_frame, command=self.listeyi_temizle
        )
        self.btn_temizle.pack(side=tk.LEFT, padx=4)
        self.btn_hakkinda = ttk.Button(
            btn_frame, command=self.hakkinda_penceresi
        )
        self.btn_hakkinda.pack(side=tk.LEFT, padx=4)
        self.btn_baslat = ttk.Button(
            btn_frame, command=self.islemi_baslat, state=tk.DISABLED
        )
        self.btn_baslat.pack(side=tk.RIGHT, padx=4)

        orta_frame = ttk.Frame(self.root, padding=10)
        orta_frame.pack(fill=tk.BOTH, expand=True)

        self.sol_liste_frame = ttk.LabelFrame(orta_frame, padding=5)
        self.sol_liste_frame.pack(
            side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5)
        )
        self.listbox_dosyalar = tk.Listbox(
            self.sol_liste_frame, selectmode=tk.EXTENDED
        )
        self.listbox_dosyalar.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_sol = ttk.Scrollbar(
            self.sol_liste_frame,
            orient=tk.VERTICAL,
            command=self.listbox_dosyalar.yview,
        )
        sb_sol.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox_dosyalar.config(yscrollcommand=sb_sol.set)

        self.sag_log_frame = ttk.LabelFrame(orta_frame, padding=5)
        self.sag_log_frame.pack(
            side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0)
        )
        self.txt_log = tk.Text(
            self.sag_log_frame, wrap=tk.WORD, state=tk.DISABLED, font=("Consolas", 9)
        )
        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb_sag = ttk.Scrollbar(
            self.sag_log_frame, orient=tk.VERTICAL, command=self.txt_log.yview
        )
        sb_sag.pack(side=tk.RIGHT, fill=tk.Y)
        self.txt_log.config(yscrollcommand=sb_sag.set)

        alt_frame = ttk.Frame(self.root, padding=10)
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
        self.combo_belge.config(values=self.t("doc_options"))
        self.combo_belge.current(self.belge_turu_idx)
        self.combo_perf.config(values=self.t("perf_options"))
        self.combo_perf.current(self.perf_modu_idx)
        self.btn_dosya.config(text=self.t("btn_files"))
        self.btn_klasor.config(text=self.t("btn_folder"))
        self.btn_temizle.config(text=self.t("btn_clear"))
        self.btn_hakkinda.config(text=self.t("btn_about"))
        self.btn_baslat.config(text=self.t("btn_start"))
        self.sol_liste_frame.config(text=self.t("list_title"))
        self.sag_log_frame.config(text=self.t("log_title"))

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
                0, lambda err=str(e): messagebox.showerror("Error", f"OCR Init Error: {err}")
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
            eklenen = 0
            for d in dosyalar:
                if d not in self.secili_dosyalar:
                    self.secili_dosyalar.append(d)
                    self.listbox_dosyalar.insert(tk.END, os.path.basename(d))
                    eklenen += 1
            self.log_yaz(f"[+] +{eklenen} | Total: {len(self.secili_dosyalar)}")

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
        self.progress["value"] = 0

    def goruntu_on_isleme(self, dosya_yolu, belge_idx, perf_idx):
        img_array = np.fromfile(dosya_yolu, np.uint8)
        img = cv2.imdecode(img_array, cv2.IMREAD_COLOR)
        if img is None:
            return None
        max_boyut = [1024, 1600, 2400][perf_idx]
        h, w = img.shape[:2]
        if max(h, w) > max_boyut:
            oran = max_boyut / float(max(h, w))
            img = cv2.resize(
                img, (int(w * oran), int(h * oran)), interpolation=cv2.INTER_AREA
            )
        if belge_idx == 2:
            gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
            clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
            img = clahe.apply(gray)
        elif belge_idx == 3:
            kernel = np.array([[0, -1, 0], [-1, 5, -1], [0, -1, 0]])
            img = cv2.filter2D(img, -1, kernel)
        return img

    def islemi_baslat(self):
        if not self.secili_dosyalar:
            messagebox.showwarning("!", self.t("warn_no_file"))
            return
        if self.islem_devam_ediyor:
            return
        kayit_yolu = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel File", "*.xlsx")],
            initialfile="Geschwind_OCR_Tablo.xlsx",
            title=self.t("save_title"),
        )
        if not kayit_yolu:
            return
        self.islem_devam_ediyor = True
        self.btn_baslat.config(state=tk.DISABLED)
        self.btn_dosya.config(state=tk.DISABLED)
        self.btn_klasor.config(state=tk.DISABLED)
        self.progress["maximum"] = len(self.secili_dosyalar)
        self.progress["value"] = 0
        threading.Thread(
            target=self.ocr_islem_dongusu, args=(kayit_yolu,), daemon=True
        ).start()

    def ocr_islem_dongusu(self, kayit_yolu):
        tum_veriler = []
        belge_idx = self.belge_turu_idx
        perf_idx = self.perf_modu_idx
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
                islenmis_img = self.goruntu_on_isleme(yol, belge_idx, perf_idx)
                if islenmis_img is None:
                    self.root.after(
                        0, lambda: self.log_yaz("  -> ERR: Image could not be read")
                    )
                    continue

                result = self.ocr_engine(islenmis_img, use_cls=use_cls)
                boxes = getattr(result, "boxes", None)
                txts = getattr(result, "txts", None)
                scores = getattr(result, "scores", None)

                if boxes is not None and len(boxes) > 0 and txts is not None:
                    if scores is None:
                        scores = [0.0] * len(txts)

                    if tablo_modu:
                        tablo_satirlari = kutulari_tabloya_donustur(
                            dosya_adi, boxes, txts, scores
                        )
                        tum_veriler.extend(tablo_satirlari)
                        self.root.after(
                            0,
                            lambda r=len(tablo_satirlari): self.log_yaz(
                                f"  -> {r} table rows"
                            ),
                        )
                    else:
                        eklenen_blok = 0
                        for box, text, score in zip(boxes, txts, scores):
                            if text is None or not str(text).strip():
                                continue
                            box_arr = np.asarray(box, dtype=float)
                            x_min = int(np.min(box_arr[:, 0]))
                            y_center = int(np.mean(box_arr[:, 1]))
                            satir_grubu = round(y_center / 18) * 18
                            tum_veriler.append({
                                "Dosya_Adi": dosya_adi,
                                "Satir_Y": satir_grubu,
                                "Sutun_X": x_min,
                                "Okunan_Metin": str(text).strip(),
                                "Guven_Skoru": round(float(score), 4),
                            })
                            eklenen_blok += 1
                        self.root.after(
                            0, lambda c=eklenen_blok: self.log_yaz(f"  -> {c} blocks")
                        )
                else:
                    self.root.after(0, lambda: self.log_yaz("  -> 0 blocks"))
            except Exception as e:
                self.root.after(0, lambda err=str(e): self.log_yaz(f"  -> ERR: {err}"))
            self.root.after(0, lambda i=idx: self.progress.configure(value=i))

        if tum_veriler:
            try:
                df = pd.DataFrame(tum_veriler).fillna("")
                if tablo_modu:
                    # Sütunları Dosya_Adi ve sıralı Sutun_1, Sutun_2... şeklinde düzenle
                    sutun_sirasi = ["Dosya_Adi"] + sorted(
                        [c for c in df.columns if c.startswith("Sutun_")],
                        key=lambda name: int(name.split("_")[1]),
                    )
                    kalan_sutunlar = [c for c in df.columns if c not in sutun_sirasi]
                    df = df[sutun_sirasi + kalan_sutunlar]
                else:
                    df = df.sort_values(by=["Dosya_Adi", "Satir_Y", "Sutun_X"])

                with pd.ExcelWriter(kayit_yolu, engine="openpyxl") as writer:
                    df.to_excel(writer, index=False, sheet_name="Geschwind_OCR")
                    worksheet = writer.sheets["Geschwind_OCR"]
                    for col in worksheet.columns:
                        max_len = max(
                            len(str(cell.value or "")) for cell in col
                        )
                        col_letter = col[0].column_letter
                        worksheet.column_dimensions[col_letter].width = min(
                            max_len + 4, 50
                        )

                self.root.after(
                    0, lambda: self.log_yaz(f"\n[SAVED] {kayit_yolu}")
                )
                self.root.after(
                    0,
                    lambda: messagebox.showinfo(
                        self.t("done_title"), self.t("done_msg")
                    ),
                )
            except Exception as e:
                self.root.after(
                    0, lambda err=str(e): messagebox.showerror("Error", str(e))
                )
        else:
            self.root.after(
                0, lambda: messagebox.showwarning("!", self.t("no_text_msg"))
            )

        self.root.after(0, self.islem_bitti_ui)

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
