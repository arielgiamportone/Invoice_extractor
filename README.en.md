<img src="assets/banner.webp" width="100%" alt="Invoice extractor banner"/>

<p align="center"><a href="README.md">Español</a> · <b>English</b></p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-60a5fa?style=for-the-badge&labelColor=0b1120" alt="MIT license"/></a>
  <img src="https://img.shields.io/badge/Python-Tkinter-60a5fa?style=for-the-badge&logo=python&logoColor=white&labelColor=0b1120" alt="Python and Tkinter"/>
  <img src="https://img.shields.io/badge/OCR-Tesseract-60a5fa?style=for-the-badge&labelColor=0b1120" alt="Tesseract OCR"/>
  <img src="https://img.shields.io/badge/Windows-.exe-60a5fa?style=for-the-badge&logo=windows&logoColor=white&labelColor=0b1120" alt="Windows executable"/>
</p>

A desktop app that **extracts data and tables from PDF invoices** and takes them to Excel. You mark the areas you need once on a sample invoice (number, date, amount, line-item table), save them as a **template**, and apply that template to one or many PDFs from the same supplier.

## At a glance

| | |
|---|---|
| **Input** | PDF invoices, native or scanned |
| **Reading** | PyMuPDF for the text of native PDFs; Tesseract OCR for scanned ones |
| **Templates** | Field and table areas drawn with the mouse and saved as JSON |
| **Output** | Excel with the fields and tables of each document |
| **Distribution** | Windows executable built with PyInstaller (`dist/app.exe`), no Python needed |

## How to use it

1. **Load PDF:** open a sample invoice.
2. **Define area:** click and drag on the PDF to mark each extraction area.
3. **Add field or table:** name the area and adjust its settings.
4. **Save template:** it is stored as JSON for reuse.
5. **Process documents:** pick the template and one or more PDFs; the data goes to Excel.

## Installation

**With the executable (Windows):** download `dist/app.exe` and double-click it. It needs Tesseract OCR installed (by default at `C:\Program Files\Tesseract-OCR\tesseract.exe`); if it lives elsewhere, the app asks for the executable, or you can set the `TESSERACT_PATH` environment variable.

**From source:**

```bash
python -m venv venv
venv\Scripts\activate            # Linux/macOS: source venv/bin/activate
pip install -r requirements.txt
python app.py
```

For OCR in other languages, download the matching `.traineddata` files (for example `spa.traineddata`) and place them in Tesseract's `tessdata` folder.

## Structure

```
app.py                 entry point (Tkinter)
gui/main_window.py     interface: PDF loading, area selection and templates
processing/            PDF reading, OCR and field and table extraction
templates/manager.py   saving and loading JSON templates
app.spec               PyInstaller configuration
dist/app.exe           Windows executable
```

## Licence

MIT. Built by Ariel Luján Giamportone · [LinkedIn](https://www.linkedin.com/in/agiamportone/) · [portfolio](https://arielgiamportone.github.io/). For questions or bugs, open an issue in this repository.
