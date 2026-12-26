import os
import threading
import locale

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import cv2
import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from rapidocr import RapidOCR

CEVIRILER = {
    "TR": {
        "title": "Geschwind OCR v2.0 - Akıllı Belge & Excel Tablo Dönüştürücü",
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
        "deskew_chk": "Otomatik Eğim Düzelt (Yamuk Fotoğraflar)",
        "btn_files": "Görsel(ler) Seç",
        "btn_folder": "Klasör Seç (Toplu)",
        "btn_clear": "Temizle",
        "btn_about": "Hakkında & Lisanslar",
        "btn_start": "1. OCR Başlat (Önizle)",
        "btn_export": "2. Excel'e Kaydet (.xlsx)",
        "list_title": "Seçili Dosyalar",
        "preview_title": "Canlı Tablo Önizleme (Düzenlemek için hücreye çift tıklayın)",
        "log_title": "İşlem Günlüğü",
        "save_title": "Excel Tablosunu Nereye Kaydedelim?",
        "warn_no_file": "Lütfen önce en az bir görsel seçin.",
        "warn_no_data": "Kaydedilecek veri bulunamadı. Önce OCR işlemini başlatın.",
        "done_title": "Kaydedildi",
        "done_msg": "Excel tablosu kurumsal formatta başarıyla kaydedildi!",
        "no_text_msg": "Hiçbir görselden metin çıkarılamadı.",
        "about_title": "Hakkında ve Açık Kaynak Lisansları",
        "about_desc": (
            "Geschwind OCR v2.0\nBelgeleri, faturaları ve görselleri saniyeler"
            " içinde düzenlenebilir Excel tablolarına (.xlsx) dönüştüren hafif"
            " ve hızlı OCR aracı."
        ),
    },
    "EN": {
        "title": "Geschwind OCR v2.0 - Smart Document & Excel Table Converter",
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
        "deskew_chk": "Auto Deskew (Tilted Photos)",
        "btn_files": "Select Image(s)",
        "btn_folder": "Select Folder (Batch)",
        "btn_clear": "Clear",
        "btn_about": "About & Licenses",
        "btn_start": "1. Run OCR (Preview)",
        "btn_export": "2. Export to Excel (.xlsx)",
        "list_title": "Selected Files",
        "preview_title": "Live Table Preview (Double-click any cell to edit)",
        "log_title": "Process Log",
        "save_title": "Save Excel Table As",
        "warn_no_file": "Please select at least one image first.",
        "warn_no_data": "No data to export. Please run OCR first.",
        "done_title": "Saved",
        "done_msg": "Excel spreadsheet successfully exported!",
        "no_text_msg": "No text could be extracted from the images.",
        "about_title": "About & Open Source Licenses",
        "about_desc": (
            "Geschwind OCR v2.0\nA lightweight and fast OCR tool that converts"
            " documents, receipts, and images into editable Excel spreadsheets"
            " (.xlsx) in seconds."
        ),
    },
    "DE": {
        "title": "Geschwind OCR v2.0 - Dokument- & Excel-Tabellen-Konverter",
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
        "deskew_chk": "Automatische Schräglagenkorrektur",
        "btn_files": "Bild(er) wählen",
        "btn_folder": "Ordner wählen (Stapel)",
        "btn_clear": "Leeren",
        "btn_about": "Über & Lizenzen",
        "btn_start": "1. OCR starten (Vorschau)",
        "btn_export": "2. Nach Excel exportieren",
        "list_title": "Ausgewählte Dateien",
        "preview_title": "Tabellenvorschau (Doppelklick auf Zelle zum Bearbeiten)",
        "log_title": "Protokoll",
        "save_title": "Excel-Tabelle speichern unter",
        "warn_no_file": "Bitte wählen Sie zuerst mindestens ein Bild aus.",
        "warn_no_data": "Keine Daten vorhanden. Bitte starten Sie zuerst OCR.",
        "done_title": "Gespeichert",
        "done_msg": "Excel-Tabelle erfolgreich erstellt!",
        "no_text_msg": "Aus den Bildern konnte kein Text extrahiert werden.",
        "about_title": "Über & Open-Source-Lizenzen",
        "about_desc": (
            "Geschwind OCR v2.0\nEin leichtes und schnelles OCR-Tool, das Dokumente,"
            " Rechnungen und Bilder in Sekundenschnelle in bearbeitbare"
            " Excel-Tabellen (.xlsx) umwandelt."
        ),
    },
    "FR": {
        "title": "Geschwind OCR v2.0 - Convertisseur Intelligent de Documents & Tableaux Excel",
        "loading": "Initialisation du moteur OCR, veuillez patienter...",
        "ready": "Système Prêt (Moteur ONNX Actif)",
        "settings": "Type de Document & Paramètres de Performance",
        "doc_type": "Type de document :",
        "doc_options": [
            "Tableau Excel (Grille Multi-Colonnes)",
            "Document Général / Texte Brut (Liste)",
            "Facture / Reçu (Contraste + Tableau)",
            "Carte d'Identité / Petit Texte",
            "Livre / Article / Capture d'écran",
        ],
        "perf_mode": "Mode de performance :",
        "perf_options": [
            "Haute Vitesse (Faible RAM / Ancien PC)",
            "Équilibré (Recommandé)",
            "Qualité Maximale (Lent)",
        ],
        "deskew_chk": "Redressement Automatique (Photos Inclinées)",
        "btn_files": "Sélectionner Image(s)",
        "btn_folder": "Sélectionner Dossier (Lot)",
        "btn_clear": "Effacer",
        "btn_about": "À Propos & Licences",
        "btn_start": "1. Lancer OCR (Aperçu)",
        "btn_export": "2. Exporter vers Excel (.xlsx)",
        "list_title": "Fichiers Sélectionnés",
        "preview_title": "Aperçu du Tableau (Double-cliquez sur une cellule pour modifier)",
        "log_title": "Journal de Traitement",
        "save_title": "Enregistrer le Tableau Excel Sous",
        "warn_no_file": "Veuillez d'abord sélectionner au moins une image.",
        "warn_no_data": "Aucune donnée à exporter. Lancez d'abord l'OCR.",
        "done_title": "Enregistré",
        "done_msg": "Feuille de calcul Excel exportée avec succès !",
        "no_text_msg": "Aucun texte n'a pu être extrait des images.",
        "about_title": "À Propos et Licences Open Source",
        "about_desc": (
            "Geschwind OCR v2.0\nUn outil OCR léger et rapide qui convertit"
            " documents, reçus et images en feuilles Excel modifiables"
            " (.xlsx) en quelques secondes."
        ),
    },
    "ES": {
        "title": "Geschwind OCR v2.0 - Conversor Inteligente de Documentos y Tablas Excel",
        "loading": "Iniciando motor OCR, por favor espere...",
        "ready": "Sistema Listo (Motor ONNX Activo)",
        "settings": "Tipo de Documento y Configuración de Rendimiento",
        "doc_type": "Tipo de documento:",
        "doc_options": [
            "Tabla Excel (Cuadrícula Multicolumna)",
            "Documento General / Texto Plano (Lista)",
            "Factura / Recibo (Contraste + Tabla)",
            "DNI / Tarjeta / Texto Pequeño",
            "Libro / Artículo / Captura de Pantalla",
        ],
        "perf_mode": "Modo de rendimiento:",
        "perf_options": [
            "Alta Velocidad (Poca RAM / PC Antiguo)",
            "Equilibrado (Recomendado)",
            "Máxima Calidad (Lento)",
        ],
        "deskew_chk": "Enderezado Automático (Fotos Inclinadas)",
        "btn_files": "Seleccionar Imagen(es)",
        "btn_folder": "Seleccionar Carpeta (Lote)",
        "btn_clear": "Limpiar",
        "btn_about": "Acerca de y Licencias",
        "btn_start": "1. Iniciar OCR (Vista Previa)",
        "btn_export": "2. Exportar a Excel (.xlsx)",
        "list_title": "Archivos Seleccionados",
        "preview_title": "Vista Previa de Tabla (Doble clic en celda para editar)",
        "log_title": "Registro de Proceso",
        "save_title": "Guardar Tabla Excel Como",
        "warn_no_file": "Por favor, seleccione primero al menos una imagen.",
        "warn_no_data": "No hay datos para exportar. Ejecute primero el OCR.",
        "done_title": "Guardado",
        "done_msg": "¡Hoja de cálculo Excel exportada con éxito!",
        "no_text_msg": "No se pudo extraer texto de las imágenes.",
        "about_title": "Acerca de y Licencias de Código Abierto",
        "about_desc": (
            "Geschwind OCR v2.0\nUna herramienta OCR ligera y rápida que convierte"
            " documentos, recibos e imágenes en hojas de cálculo Excel editables"
            " (.xlsx) en segundos."
        ),
    },
    "IT": {
        "title": "Geschwind OCR v2.0 - Convertitore Intelligente di Documenti e Tabelle Excel",
        "loading": "Inizializzazione motore OCR, attendere prego...",
        "ready": "Sistema Pronto (Motore ONNX Attivo)",
        "settings": "Tipo di Documento e Impostazioni Prestazioni",
        "doc_type": "Tipo di documento:",
        "doc_options": [
            "Tabella Excel (Griglia Multicolonna)",
            "Documento Generale / Testo Semplice (Elenco)",
            "Fattura / Scontrino (Contrasto + Tabella)",
            "Carta d'Identità / Testo Piccolo",
            "Libro / Articolo / Schermata",
        ],
        "perf_mode": "Modalità prestazioni:",
        "perf_options": [
            "Alta Velocità (Poca RAM / PC Vecchio)",
            "Bilanciato (Consigliato)",
            "Massima Qualità (Lento)",
        ],
        "deskew_chk": "Raddrizzamento Automatico (Foto Inclinate)",
        "btn_files": "Seleziona Immagine/i",
        "btn_folder": "Seleziona Cartella (Batch)",
        "btn_clear": "Pulisci",
        "btn_about": "Informazioni e Licenze",
        "btn_start": "1. Avvia OCR (Anteprima)",
        "btn_export": "2. Esporta in Excel (.xlsx)",
        "list_title": "File Selezionati",
        "preview_title": "Anteprima Tabella (Doppio clic sulla cella per modificare)",
        "log_title": "Registro Operazioni",
        "save_title": "Salva Tabella Excel Come",
        "warn_no_file": "Seleziona prima almeno un'immagine.",
        "warn_no_data": "Nessun dato da esportare. Avvia prima l'OCR.",
        "done_title": "Salvato",
        "done_msg": "Foglio di calcolo Excel esportato con successo!",
        "no_text_msg": "Impossibile estrarre testo dalle immagini.",
        "about_title": "Informazioni e Licenze Open Source",
        "about_desc": (
            "Geschwind OCR v2.0\nUno strumento OCR leggero e veloce che converte"
            " documenti, ricevute e immagini in fogli Excel modificabili"
            " (.xlsx) in pochi secondi."
        ),
    },
    "NL": {
        "title": "Geschwind OCR v2.0 - Slimme Document- & Excel-Tabelconverter",
        "loading": "OCR-engine wordt gestart, even geduld...",
        "ready": "Systeem Gereed (ONNX-engine Actief)",
        "settings": "Documenttype & Prestatie-instellingen",
        "doc_type": "Documenttype:",
        "doc_options": [
            "Excel-tabel (Raster met Meerdere Kolommen)",
            "Algemeen Document / Platte Tekst (Lijst)",
            "Factuur / Bon (Contrast + Tabel)",
            "ID-kaart / Kleine Tekst",
            "Boek / Artikel / Schermafbeelding",
        ],
        "perf_mode": "Prestatiemodus:",
        "perf_options": [
            "Hoge Snelheid (Weinig RAM / Oude PC)",
            "Gebalanceerd (Aanbevolen)",
            "Maximale Kwaliteit (Traag)",
        ],
        "deskew_chk": "Automatisch Rechtzetten (Scheve Foto's)",
        "btn_files": "Afbeelding(en) Selecteren",
        "btn_folder": "Map Selecteren (Batch)",
        "btn_clear": "Wissen",
        "btn_about": "Over & Licenties",
        "btn_start": "1. OCR Starten (Voorbeeld)",
        "btn_export": "2. Exporteren naar Excel (.xlsx)",
        "list_title": "Geselecteerde Bestanden",
        "preview_title": "Tabelvoorbeeld (Dubbelklik op een cel om te bewerken)",
        "log_title": "Proceslogboek",
        "save_title": "Excel-tabel Opslaan Als",
        "warn_no_file": "Selecteer eerst minstens één afbeelding.",
        "warn_no_data": "Geen gegevens om te exporteren. Start eerst OCR.",
        "done_title": "Opgeslagen",
        "done_msg": "Excel-werkblad succesvol geëxporteerd!",
        "no_text_msg": "Er kon geen tekst uit de afbeeldingen worden gehaald.",
        "about_title": "Over & Open Source-licenties",
        "about_desc": (
            "Geschwind OCR v2.0\nEen lichte en snelle OCR-tool die documenten,"
            " bonnen en afbeeldingen binnen enkele seconden omzet in bewerkbare"
            " Excel-spreadsheets (.xlsx)."
        ),
    },
    "PT": {
        "title": "Geschwind OCR v2.0 - Conversor Inteligente de Documentos e Tabelas Excel",
        "loading": "Inicializando motor OCR, aguarde...",
        "ready": "Sistema Pronto (Motor ONNX Ativo)",
        "settings": "Tipo de Documento e Configurações de Desempenho",
        "doc_type": "Tipo de documento:",
        "doc_options": [
            "Tabela Excel (Grade Multicoluna)",
            "Documento Geral / Texto Simples (Lista)",
            "Fatura / Recibo (Contraste + Tabela)",
            "Cartão de Identidade / Texto Pequeno",
            "Livro / Artigo / Captura de Tela",
        ],
        "perf_mode": "Modo de desempenho:",
        "perf_options": [
            "Alta Velocidade (Pouca RAM / PC Antigo)",
            "Equilibrado (Recomendado)",
            "Qualidade Máxima (Lento)",
        ],
        "deskew_chk": "Alinhamento Automático (Fotos Inclinadas)",
        "btn_files": "Selecionar Imagem(ns)",
        "btn_folder": "Selecionar Pasta (Lote)",
        "btn_clear": "Limpar",
        "btn_about": "Sobre e Licenças",
        "btn_start": "1. Iniciar OCR (Pré-visualizar)",
        "btn_export": "2. Exportar para Excel (.xlsx)",
        "list_title": "Arquivos Selecionados",
        "preview_title": "Pré-visualização da Tabela (Clique duas vezes na célula para editar)",
        "log_title": "Registro de Processo",
        "save_title": "Salvar Tabela Excel Como",
        "warn_no_file": "Por favor, selecione pelo menos uma imagem primeiro.",
        "warn_no_data": "Nenhum dado para exportar. Execute o OCR primeiro.",
        "done_title": "Salvo",
        "done_msg": "Planilha Excel exportada com sucesso!",
        "no_text_msg": "Nenhum texto pôde ser extraído das imagens.",
        "about_title": "Sobre e Licenças de Código Aberto",
        "about_desc": (
            "Geschwind OCR v2.0\nUma ferramenta OCR leve e rápida que converte"
            " documentos, recibos e imagens em planilhas Excel editáveis"
            " (.xlsx) em segundos."
        ),
    },
    "PL": {
        "title": "Geschwind OCR v2.0 - Inteligentny Konwerter Dokumentów i Tabel Excel",
        "loading": "Inicjalizacja silnika OCR, proszę czekać...",
        "ready": "System Gotowy (Silnik ONNX Aktywny)",
        "settings": "Typ Dokumentu i Ustawienia Wydajności",
        "doc_type": "Typ dokumentu:",
        "doc_options": [
            "Tabela Excel (Siatka Wielokolumnowa)",
            "Dokument Ogólny / Zwykły Tekst (Lista)",
            "Faktura / Paragon (Kontrast + Tabela)",
            "Dowód / Karta / Mały Tekst",
            "Książka / Artykuł / Zrzut Ekranu",
        ],
        "perf_mode": "Tryb wydajności:",
        "perf_options": [
            "Wysoka Szybkość (Mało RAM / Starszy PC)",
            "Zrównoważony (Zalecany)",
            "Maksymalna Jakość (Wolny)",
        ],
        "deskew_chk": "Automatyczne Prostowanie (Krzywe Zdjęcia)",
        "btn_files": "Wybierz Obrazy",
        "btn_folder": "Wybierz Folder (Wsadowo)",
        "btn_clear": "Wyczyść",
        "btn_about": "O Programie i Licencje",
        "btn_start": "1. Uruchom OCR (Podgląd)",
        "btn_export": "2. Eksportuj do Excela (.xlsx)",
        "list_title": "Wybrane Pliki",
        "preview_title": "Podgląd Tabeli (Kliknij dwukrotnie komórkę, aby edytować)",
        "log_title": "Dziennik Operacji",
        "save_title": "Zapisz Tabelę Excel Jako",
        "warn_no_file": "Najpierw wybierz co najmniej jeden obraz.",
        "warn_no_data": "Brak danych do eksportu. Najpierw uruchom OCR.",
        "done_title": "Zapisano",
        "done_msg": "Arkusz Excel został pomyślnie wyeksportowany!",
        "no_text_msg": "Nie udało się wyodrębnić tekstu z obrazów.",
        "about_title": "O Programie i Licencje Open Source",
        "about_desc": (
            "Geschwind OCR v2.0\nLekkie i szybkie narzędzie OCR, które zamienia"
            " dokumenty, paragony i obrazy w edytowalne arkusze Excel"
            " (.xlsx) w kilka sekund."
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


def egim_duzelt(img):
    """OpenCV ile hafif yamuk çekilmiş belgelerin eğimini otomatik düzeltir."""
    gray = (
        cv2.cvtColor(img, cv2.COLOR_BGR2GRAY) if len(img.shape) == 3 else img
    )
    thresh = cv2.threshold(
        gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )[1]
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (25, 3))
    dilated = cv2.dilate(thresh, kernel, iterations=1)

    coords = np.column_stack(np.where(dilated > 0))
    if len(coords) < 100:
        return img

    angle = cv2.minAreaRect(coords)[-1]
    if angle < -45:
        angle = -(90 + angle)
    else:
        angle = -angle

    if 0.4 < abs(angle) < 15.0:
        h, w = img.shape[:2]
        center = (w // 2, h // 2)
        M = cv2.getRotationMatrix2D(center, angle, 1.0)
        bg_color = (255, 255, 255) if len(img.shape) == 3 else 255
        img = cv2.warpAffine(
            img,
            M,
            (w, h),
            flags=cv2.INTER_CUBIC,
            borderMode=cv2.BORDER_CONSTANT,
            borderValue=bg_color,
        )
    return img


def kutulari_tabloya_donustur(dosya_adi, boxes, txts, scores):
    """2D koordinat analizi ile metinleri gerçek satır ve yan yana sütunlara ayırır."""
    ogeler = []
    for box, text, score in zip(boxes, txts, scores):
        x_min = float(np.min(box[:, 0]))
        x_max = float(np.max(box[:, 0]))
        y_min = float(np.min(box[:, 1]))
        y_max = float(np.max(box[:, 1]))
        y_center = (y_min + y_max) / 2.0
        height = max(10.0, y_max - y_min)
        ogeler.append({
            "x_min": x_min,
            "x_max": x_max,
            "y_center": y_center,
            "height": height,
            "text": text.strip(),
            "score": float(score),
        })

    ogeler.sort(key=lambda item: item["y_center"])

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

    temiz_satirlar = []
    for satir in satirlar:
        satir.sort(key=lambda item: item["x_min"])
        birlesik = []
        for oge in satir:
            if birlesik and (oge["x_min"] - birlesik[-1]["x_max"]) < 12:
                birlesik[-1]["text"] += " " + oge["text"]
                birlesik[-1]["x_max"] = oge["x_max"]
            else:
                birlesik.append(oge)
        temiz_satirlar.append(birlesik)

    tum_x = sorted([oge["x_min"] for satir in temiz_satirlar for oge in satir])
    sutun_merkezleri = []
    for x in tum_x:
        if not sutun_merkezleri or abs(x - sutun_merkezleri[-1]) > 55:
            sutun_merkezleri.append(x)
        else:
            sutun_merkezleri[-1] = (sutun_merkezleri[-1] + x) / 2.0

    tablo_satirlari = []
    for satir in temiz_satirlar:
        satir_sozluk = {"File_Name": dosya_adi}
        for i in range(len(sutun_merkezleri)):
            satir_sozluk[f"Column_{i+1}"] = ""

        for oge in satir:
            en_yakin_idx = int(
                np.argmin([abs(oge["x_min"] - sx) for sx in sutun_merkezleri])
            )
            anahtar = f"Column_{en_yakin_idx+1}"
            if satir_sozluk[anahtar]:
                satir_sozluk[anahtar] += " | " + oge["text"]
            else:
                satir_sozluk[anahtar] = oge["text"]
        tablo_satirlari.append(satir_sozluk)
    return tablo_satirlari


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

    def goruntu_on_isleme(self, dosya_yolu, belge_idx, perf_idx, deskew_aktif):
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

        img = cv2.copyMakeBorder(
            img, 25, 25, 25, 25, cv2.BORDER_CONSTANT, value=(255, 255, 255)
        )

        if deskew_aktif:
            img = egim_duzelt(img)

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
                islenmis_img = self.goruntu_on_isleme(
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
                            x_min = int(np.min(box[:, 0]))
                            y_center = int(np.mean(box[:, 1]))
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
        """Önizleme tablosundaki güncel (düzenlenmiş) verileri kurumsal tasarımla Excel'e yazar."""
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
            df = pd.DataFrame(veriler, columns=sutunlar)
            with pd.ExcelWriter(kayit_yolu, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Geschwind_OCR")
                ws = writer.sheets["Geschwind_OCR"]

                header_fill = PatternFill(
                    start_color="1F4E78", end_color="1F4E78", fill_type="solid"
                )
                header_font = Font(color="FFFFFF", bold=True, size=11)
                zebra_fill = PatternFill(
                    start_color="F4F7FA", end_color="F4F7FA", fill_type="solid"
                )
                ince_kenar = Side(border_style="thin", color="D9D9D9")
                hucre_kenarligi = Border(
                    left=ince_kenar,
                    right=ince_kenar,
                    top=ince_kenar,
                    bottom=ince_kenar,
                )

                ws.freeze_panes = "A2"
                for cell in ws[1]:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    cell.border = hucre_kenarligi
                ws.row_dimensions[1].height = 24

                for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
                    ws.row_dimensions[row_idx].height = 20
                    for cell in row:
                        cell.border = hucre_kenarligi
                        cell.alignment = Alignment(
                            horizontal="left", vertical="center"
                        )
                        if row_idx % 2 == 0:
                            cell.fill = zebra_fill

                for col in ws.columns:
                    max_len = max(len(str(cell.value or "")) for cell in col)
                    col_letter = col[0].column_letter
                    ws.column_dimensions[col_letter].width = min(max_len + 5, 55)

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
