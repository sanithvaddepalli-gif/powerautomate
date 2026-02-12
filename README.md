# Image-to-Excel OCR Extractor

This project provides a practical starting point for your use case:

- Read images from a folder.
- Extract text using OCR.
- Detect key fields like **Manufacturer** and **Serial Number**.
- Populate an Excel file that already contains predefined headers.
- Keep only the relevant images (images where useful fields were detected).

## How it works

1. Put all input images in a folder.
2. Prepare an Excel template with headers in row 1 (for example: `Manufacturer`, `Serial Number`, `Model`, `Image Path`, `Raw OCR Text`).
3. Run the script.
4. The script creates a new output Excel with one row per relevant image.

## Requirements

- Python 3.9+
- Tesseract OCR installed on your machine.
  - Ubuntu/Debian: `sudo apt-get install tesseract-ocr`
  - Windows: install Tesseract and add it to PATH

Install Python dependencies:

```bash
pip install -r requirements.txt
```

## Usage

```bash
python src/extract_to_excel.py \
  --images-dir ./images \
  --excel-template ./template.xlsx \
  --output ./output.xlsx
```

Optional:

```bash
python src/extract_to_excel.py \
  --images-dir ./images \
  --excel-template ./template.xlsx \
  --output ./output.xlsx \
  --relevant-images-dir ./relevant_images
```

## Header mapping behavior

The script reads headers from row 1 in your template and fills columns by matching common names:

- `Manufacturer` (or `Make`, `Brand`)
- `Serial Number` (or `Serial`, `S/N`, `SN`)
- `Model` (or `Model Number`)
- `Image Path`
- `Raw OCR Text`

If your template uses different header names, rename the header cells in row 1 to one of the expected names above.

## Notes

- OCR quality is highly dependent on image clarity and lighting.
- You can improve extraction accuracy by extending the regex rules in `src/extract_to_excel.py`.
