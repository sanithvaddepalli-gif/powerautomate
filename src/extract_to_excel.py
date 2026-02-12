from __future__ import annotations

import argparse
import re
import shutil
from pathlib import Path

import openpyxl
import pytesseract
from PIL import Image

IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}

MANUFACTURER_PATTERNS = [
    re.compile(r"manufacturer\s*[:\-]\s*(.+)", re.IGNORECASE),
    re.compile(r"make\s*[:\-]\s*(.+)", re.IGNORECASE),
    re.compile(r"brand\s*[:\-]\s*(.+)", re.IGNORECASE),
]

SERIAL_PATTERNS = [
    re.compile(r"serial(?:\s*number)?\s*[:#\-]\s*([A-Z0-9\-_/]+)", re.IGNORECASE),
    re.compile(r"\bS/N\b\s*[:#\-]?\s*([A-Z0-9\-_/]+)", re.IGNORECASE),
    re.compile(r"\bSN\b\s*[:#\-]?\s*([A-Z0-9\-_/]+)", re.IGNORECASE),
]

MODEL_PATTERNS = [
    re.compile(r"model(?:\s*number)?\s*[:#\-]\s*([A-Z0-9\-_/]+)", re.IGNORECASE),
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract key fields from images and write them to a predefined Excel file."
    )
    parser.add_argument("--images-dir", required=True, type=Path, help="Folder containing input images")
    parser.add_argument(
        "--excel-template",
        required=True,
        type=Path,
        help="Excel file containing predefined headers in row 1",
    )
    parser.add_argument("--output", required=True, type=Path, help="Path to output Excel file")
    parser.add_argument(
        "--relevant-images-dir",
        type=Path,
        default=None,
        help="Optional folder where relevant images are copied",
    )
    return parser.parse_args()


def first_match(text: str, patterns: list[re.Pattern[str]]) -> str:
    for pattern in patterns:
        matched = pattern.search(text)
        if matched:
            return matched.group(1).strip()
    return ""


def ocr_image(image_path: Path) -> str:
    with Image.open(image_path) as image:
        return pytesseract.image_to_string(image)


def normalize_header(name: str) -> str:
    return re.sub(r"\s+", " ", name.strip().lower())


def header_index_map(sheet: openpyxl.worksheet.worksheet.Worksheet) -> dict[str, int]:
    indices: dict[str, int] = {}
    for col in range(1, sheet.max_column + 1):
        value = sheet.cell(row=1, column=col).value
        if isinstance(value, str) and value.strip():
            indices[normalize_header(value)] = col
    return indices


def resolve_header_column(indices: dict[str, int], aliases: list[str]) -> int | None:
    for alias in aliases:
        key = normalize_header(alias)
        if key in indices:
            return indices[key]
    return None


def append_result(
    sheet: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    col_map: dict[str, int | None],
    manufacturer: str,
    serial_number: str,
    model: str,
    image_path: Path,
    raw_text: str,
) -> None:
    values = {
        "manufacturer": manufacturer,
        "serial_number": serial_number,
        "model": model,
        "image_path": str(image_path),
        "raw_ocr_text": raw_text,
    }

    for field, col in col_map.items():
        if col is not None:
            sheet.cell(row=row, column=col).value = values[field]


def main() -> None:
    args = parse_args()

    workbook = openpyxl.load_workbook(args.excel_template)
    sheet = workbook.active

    headers = header_index_map(sheet)
    col_map = {
        "manufacturer": resolve_header_column(headers, ["Manufacturer", "Make", "Brand"]),
        "serial_number": resolve_header_column(headers, ["Serial Number", "Serial", "S/N", "SN"]),
        "model": resolve_header_column(headers, ["Model", "Model Number"]),
        "image_path": resolve_header_column(headers, ["Image Path"]),
        "raw_ocr_text": resolve_header_column(headers, ["Raw OCR Text", "OCR Text"]),
    }

    if col_map["manufacturer"] is None and col_map["serial_number"] is None and col_map["model"] is None:
        raise ValueError(
            "Could not find expected headers. Add at least one of: Manufacturer, Serial Number, Model"
        )

    if args.relevant_images_dir is not None:
        args.relevant_images_dir.mkdir(parents=True, exist_ok=True)

    next_row = sheet.max_row + 1

    image_paths = sorted(
        path for path in args.images_dir.iterdir() if path.is_file() and path.suffix.lower() in IMAGE_EXTENSIONS
    )

    for image_path in image_paths:
        ocr_text = ocr_image(image_path)

        manufacturer = first_match(ocr_text, MANUFACTURER_PATTERNS)
        serial_number = first_match(ocr_text, SERIAL_PATTERNS)
        model = first_match(ocr_text, MODEL_PATTERNS)

        is_relevant = any([manufacturer, serial_number, model])
        if not is_relevant:
            continue

        append_result(
            sheet=sheet,
            row=next_row,
            col_map=col_map,
            manufacturer=manufacturer,
            serial_number=serial_number,
            model=model,
            image_path=image_path,
            raw_text=ocr_text.strip(),
        )

        if args.relevant_images_dir is not None:
            shutil.copy2(image_path, args.relevant_images_dir / image_path.name)

        next_row += 1

    workbook.save(args.output)


if __name__ == "__main__":
    main()
