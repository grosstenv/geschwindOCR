# ⚡ Geschwind OCR v1.3

**Geschwind OCR** is a lightweight, fast, and 100% offline desktop OCR application that converts documents, receipts, invoices, and images into clean, editable Excel spreadsheets (`.xlsx`) in seconds.

Powered by **RapidOCR (ONNX Runtime)** and **OpenCV**, it runs entirely on your local machine—no cloud uploads, no API keys, and no internet connection required.

---

## ✨ Key Features

- **100% Offline & Private:** All image processing and optical character recognition run locally on your CPU using ONNX Runtime.
- **Smart 2D Table Extraction:** Automatically clusters detected text boxes by row (`Y-axis`) and aligns them into dynamic columns (`X-axis`) for invoices, receipts, and tabular documents. Clustering thresholds adapt to detected text height, and column headers follow the selected UI language.
- **Document-Specific Image Preprocessing:**
  - **Auto Deskew:** Automatically detects and corrects tilted/skewed document photos (`0.4°`–`15°`).
  - **Invoice / Receipt Mode:** Applies CLAHE adaptive contrast enhancement for faded thermal receipts.
  - **ID Card / Small Text Mode:** Applies image sharpening filters for crisp small-font recognition.
- **Live Editable Table Preview:**
  - **Double-click** any cell to edit recognized text inline before exporting.
  - Select one or multiple rows and press **`Delete`** to remove unwanted lines.
  - **Right-click** any column to remove unnecessary columns from the table.
- **Smart Numeric Excel Export (`.xlsx`):**
  - Automatically detects numbers and currency values (e.g., `1.250,50`, `125.50`, `450`, `₺1.250,50`, `1.250,50 TL`, `$1,234.56`, `(1.250,50)`) and exports them as real Excel `float` numbers so `=SUM()` formulas work out of the box—while preserving dates, times, leading-zero codes, long numeric IDs, and text.
  - Formula-safe export: OCR text that starts with `=` is stored as literal text instead of being executed as an Excel formula.
  - Generates corporate-styled spreadsheets with frozen headers, auto-filters, zebra row striping, borders, and auto-fitted column widths.
- **9 European Languages + Auto Locale Detection:**
  - Automatically detects your operating system language on startup (`TR`, `EN`, `DE`, `FR`, `ES`, `IT`, `NL`, `PL`, `PT`) with instant UI language switching.
- **Resilient Batch Workflow:** Unreadable or corrupt images are skipped with a clear log entry, and the UI safely resets between OCR runs without leaving stale preview data behind.

---

## 📦 Download & Run (Standalone Binaries)

Pre-built standalone releases for **Windows** and **Linux** (requiring zero Python installation) are available on the [Releases](https://github.com/grosstenv/geschwindOCR/releases) page:

### Windows
1. Download `GeschwindOCR-Windows.zip` from the latest release.
2. Extract the archive to a folder.
3. Double-click **`GeschwindOCR-Windows.exe`** to launch.

### Linux
1. Download `GeschwindOCR-Linux.tar.gz` from the latest release.
2. Extract the archive:
   ```bash
   tar -xzvf GeschwindOCR-Linux.tar.gz
   cd GeschwindOCR-Linux
   ./GeschwindOCR-Linux
   ```

---

## 🛠️ Run from Source

### Prerequisites
- Python 3.10+
- Tkinter (`sudo apt install python3-tk` on Debian/Ubuntu if not pre-installed)

### Setup & Launch
```bash
git clone https://github.com/grosstenv/geschwindOCR.git
cd geschwindOCR
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

---

## 🗂️ Project Architecture

```text
geschwindOCR/
├── main.py             # Tkinter GUI, locale detection, live editable table & batch workflow
├── ocr_engine.py       # OpenCV preprocessing, auto-deskew & 2D table coordinate clustering
├── excel_exporter.py   # Numeric type detection & styled OpenPyXL (.xlsx) export
├── translations.py     # Multi-language UI dictionary (TR, EN, DE, FR, ES, IT, NL, PL, PT) & licenses
├── tests/              # Logic tests for preprocessing, table mapping, Excel export, i18n
└── requirements.txt    # Python dependencies
```

---

## 🧪 Running Logic Tests

The test suite validates code syntax and logic without invoking the OCR model:

```bash
python -m unittest discover -s tests -v
```

Covered areas include image preprocessing and deskew, row/column clustering, localized table headers, invoice parsing, numeric/currency conversion, formula-safe styled Excel export, translation completeness, and locale detection.

---

## 📄 License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for details. Third-party open-source attributions are listed in [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md).
