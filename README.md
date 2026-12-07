<img src="assets/banner.webp" width="100%" alt="Banner de Invoice extractor"/>

<p align="center"><b>Español</b> · <a href="README.en.md">English</a></p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/Licencia-MIT-60a5fa?style=for-the-badge&labelColor=0b1120" alt="Licencia MIT"/></a>
  <img src="https://img.shields.io/badge/Python-Tkinter-60a5fa?style=for-the-badge&logo=python&logoColor=white&labelColor=0b1120" alt="Python y Tkinter"/>
  <img src="https://img.shields.io/badge/OCR-Tesseract-60a5fa?style=for-the-badge&labelColor=0b1120" alt="Tesseract OCR"/>
  <img src="https://img.shields.io/badge/Windows-.exe-60a5fa?style=for-the-badge&logo=windows&logoColor=white&labelColor=0b1120" alt="Ejecutable para Windows"/>
</p>

Aplicación de escritorio para **extraer datos y tablas de facturas en PDF** y llevarlas a Excel. Se marcan una vez sobre una factura de ejemplo las zonas que interesan (número, fecha, importe, tabla de líneas), se guardan como **plantilla** y esa plantilla se aplica a uno o a muchos PDF del mismo proveedor.

## En síntesis

| | |
|---|---|
| **Entrada** | Facturas en PDF, nativas o escaneadas |
| **Lectura** | PyMuPDF para el texto de los PDF nativos; Tesseract OCR para los escaneados |
| **Plantillas** | Zonas de campos y tablas dibujadas con el ratón y guardadas en JSON |
| **Salida** | Excel con los campos y las tablas de cada documento |
| **Distribución** | Ejecutable de Windows creado con PyInstaller (`dist/app.exe`), sin instalar Python |

## Cómo se usa

1. **Cargar PDF:** abre una factura de ejemplo.
2. **Definir área:** haz clic y arrastra sobre el PDF para marcar cada zona de extracción.
3. **Agregar campo o tabla:** ponle nombre a la zona y ajusta su configuración.
4. **Guardar plantilla:** se guarda en JSON para reutilizarla.
5. **Procesar documentos:** elige la plantilla y uno o varios PDF; los datos salen a Excel.

## Instalación

**Con el ejecutable (Windows):** descarga `dist/app.exe` y ábrelo con doble clic. Necesita Tesseract OCR instalado (por defecto en `C:\Program Files\Tesseract-OCR\tesseract.exe`); si está en otra ruta, la aplicación te pide el ejecutable o puedes indicarlo con la variable de entorno `TESSERACT_PATH`.

**Desde el código:**

```bash
python -m venv venv
venv\Scripts\activate            # Linux/macOS: source venv/bin/activate
pip install -r requirements.txt
python app.py
```

Para el OCR en otros idiomas, descarga los archivos `.traineddata` correspondientes (por ejemplo `spa.traineddata`) y colócalos en la carpeta `tessdata` de Tesseract.

## Estructura

```
app.py                 punto de entrada (Tkinter)
gui/main_window.py     interfaz: carga del PDF, selección de zonas y plantillas
processing/            lectura del PDF, OCR y extracción de campos y tablas
templates/manager.py   guardado y carga de plantillas JSON
app.spec               configuración de PyInstaller
dist/app.exe           ejecutable de Windows
```

## Licencia

MIT. Desarrollado por Ariel Luján Giamportone · [LinkedIn](https://www.linkedin.com/in/agiamportone/) · [portfolio](https://arielgiamportone.github.io/). Para dudas o errores, abre un issue en este repositorio.
