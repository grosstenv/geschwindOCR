# ⚡ Geschwind OCR v1.1

**Geschwind OCR** is a lightweight, fast, and 100% offline desktop OCR application that converts documents, receipts, invoices, and images into clean, editable Excel spreadsheets (`.xlsx`) in seconds.

Powered by **RapidOCR (ONNX Runtime)** and **OpenCV**, it runs entirely on your local machine—no cloud uploads, no API keys, and no internet connection required.

---

## ✨ Key Features

- **100% Offline & Private:** All image processing and optical character recognition run locally on your CPU using ONNX Runtime.
- **Smart 2D Table Extraction:** Automatically clusters detected text boxes by row (`Y-axis`) and aligns them into dynamic columns (`X-axis`) for invoices, receipts, and tabular documents.
- **Document-Specific Image Preprocessing:**
  - **Auto Deskew:** Automatically detects and corrects tilted/skewed document photos (`0.4°`–`15°`).
  - **Invoice / Receipt Mode:** Applies CLAHE adaptive contrast enhancement for faded thermal receipts.
  - **ID Card / Small Text Mode:** Applies image sharpening filters for crisp small-font recognition.
- **Live Editable Table Preview:**
  - **Double-click** any cell to edit recognized text inline before exporting.
  - Select one or multiple rows and press **`Delete`** to remove unwanted lines.
  - **Right-click** any column to remove unnecessary columns from the table.
- **Smart Numeric Excel Export (`.xlsx`):**
  - Automatically detects numbers and currency values (e.g., `1.250,50`, `125.50`, `450`) and exports them as real Excel `float` numbers so `=SUM()` formulas work out of the box—while preserving dates, leading-zero codes, and text.
  - Generates corporate-styled spreadsheets with frozen headers, zebra row striping, borders, and auto-fitted column widths.
- **8 European Languages + Auto Locale Detection:**
  - Automatically detects your operating system language on startup (`TR`, `EN`, `DE`, `FR`, `ES`, `IT`, `NL`, `PL`) with instant UI language switching.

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
git clone https://github.com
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
├── translations.py     # Multi-language UI dictionary (TR, EN, DE, FR, ES, IT, NL, PL) & licenses
└── requirements.txt    # Python dependencies
```

---

## 📄 License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for details. Third-party open-source attributions are listed in [THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md).
