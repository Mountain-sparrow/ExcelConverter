from __future__ import annotations

import math
import re
import shutil
from pathlib import Path
from statistics import median
from typing import Any

import cv2
import fitz
import numpy as np
import pandas as pd
import pdfplumber
import pytesseract
from PIL import Image


class ConversionError(RuntimeError):
    """Raised when a file cannot be converted into a structured sheet."""


class DocumentConverter:
    TABULAR_SUFFIXES = {".csv", ".tsv", ".xlsx", ".xls"}
    IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}

    def __init__(self) -> None:
        self.tesseract_path = shutil.which("tesseract")

    @property
    def ocr_available(self) -> bool:
        return bool(self.tesseract_path)

    def convert(self, source_path: Path, original_name: str) -> dict[str, Any]:
        suffix = source_path.suffix.lower()

        if suffix in self.TABULAR_SUFFIXES:
            sheets, notes, mode = self._from_tabular(source_path)
        elif suffix == ".pdf":
            sheets, notes, mode = self._from_pdf(source_path)
        elif suffix in self.IMAGE_SUFFIXES:
            sheets, notes, mode = self._from_image(source_path)
        else:
            raise ConversionError(
                "Unsupported file type. Upload CSV, Excel, PDF, or common image formats."
            )

        if not sheets:
            sheets = [
                self._sheet_from_matrix(
                    "Extracted Data",
                    [["No structured data could be detected."]],
                    source="fallback",
                    confidence=0.0,
                    notes=["The source did not contain a recoverable table."],
                )
            ]

        return {
            "source_name": original_name,
            "source_type": suffix.lstrip("."),
            "ocr_available": self.ocr_available,
            "extraction_mode": mode,
            "notes": notes,
            "sheets": sheets,
        }

    def _from_tabular(self, source_path: Path) -> tuple[list[dict[str, Any]], list[str], str]:
        notes = ["Loaded the file as structured tabular data without OCR."]
        sheets: list[dict[str, Any]] = []

        if source_path.suffix.lower() in {".csv", ".tsv"}:
            separator = "\t" if source_path.suffix.lower() == ".tsv" else ","
            dataframe = pd.read_csv(source_path, sep=separator, dtype=str, keep_default_na=False)
            sheets.append(self._dataframe_to_sheet("Imported Data", dataframe, source="tabular"))
            return sheets, notes, "tabular-direct"

        workbook = pd.read_excel(source_path, sheet_name=None, dtype=str, keep_default_na=False)
        for sheet_name, dataframe in workbook.items():
            sheets.append(self._dataframe_to_sheet(sheet_name, dataframe, source="tabular"))
        notes.append(f"Detected {len(sheets)} worksheet(s) in the uploaded workbook.")
        return sheets, notes, "tabular-direct"

    def _from_pdf(self, source_path: Path) -> tuple[list[dict[str, Any]], list[str], str]:
        notes: list[str] = []
        tables = self._extract_tables_with_pdfplumber(source_path)
        if tables:
            notes.append(f"Recovered {len(tables)} table(s) directly from the PDF layout.")
            return tables, notes, "pdf-table"

        tables = self._extract_tables_with_pymupdf(source_path)
        if tables:
            notes.append(f"Recovered {len(tables)} table(s) with PyMuPDF table detection.")
            return tables, notes, "pdf-table"

        text_sheet = self._extract_text_sheet_from_pdf(source_path)
        if text_sheet:
            notes.append("No formal table grid was found, so the PDF text was split into columns heuristically.")
            return [text_sheet], notes, "pdf-text"

        if not self.ocr_available:
            raise ConversionError(
                "This PDF appears to need OCR, but the tesseract binary is not installed. "
                "Install Tesseract to convert scanned PDFs and screenshots."
            )

        sheets = self._extract_pdf_pages_with_ocr(source_path)
        if sheets:
            notes.append(f"OCR recovered {len(sheets)} page-based sheet(s) from the PDF.")
            return sheets, notes, "pdf-ocr"

        raise ConversionError("The PDF could not be converted into a structured sheet.")

    def _from_image(self, source_path: Path) -> tuple[list[dict[str, Any]], list[str], str]:
        if not self.ocr_available:
            raise ConversionError(
                "Image conversion requires the tesseract OCR binary. Install Tesseract and retry."
            )

        sheet = self._sheet_from_ocr_image(source_path, "Screenshot Import", "image-ocr")
        notes = [
            "Used OCR to infer a grid from the uploaded image.",
            "Review the detected headers and columns before exporting to Excel.",
        ]
        return [sheet], notes, "image-ocr"

    def _extract_tables_with_pdfplumber(self, source_path: Path) -> list[dict[str, Any]]:
        sheets: list[dict[str, Any]] = []
        settings = {
            "vertical_strategy": "lines",
            "horizontal_strategy": "lines",
            "intersection_tolerance": 5,
            "snap_tolerance": 3,
        }

        with pdfplumber.open(source_path) as document:
            for page_index, page in enumerate(document.pages[:15], start=1):
                for table_index, table in enumerate(page.extract_tables(settings), start=1):
                    if self._valid_matrix(table):
                        sheets.append(
                            self._sheet_from_matrix(
                                f"Page {page_index} Table {table_index}",
                                table,
                                source="pdfplumber",
                                confidence=0.92,
                                notes=["Direct PDF table extraction."],
                            )
                        )
        return sheets

    def _extract_tables_with_pymupdf(self, source_path: Path) -> list[dict[str, Any]]:
        sheets: list[dict[str, Any]] = []
        document = fitz.open(source_path)
        try:
            for page_index, page in enumerate(document, start=1):
                if not hasattr(page, "find_tables"):
                    break
                try:
                    found = page.find_tables()
                except Exception:
                    continue
                for table_index, table in enumerate(found.tables, start=1):
                    matrix = table.extract()
                    if self._valid_matrix(matrix):
                        sheets.append(
                            self._sheet_from_matrix(
                                f"Page {page_index} Table {table_index}",
                                matrix,
                                source="pymupdf",
                                confidence=0.88,
                                notes=["PyMuPDF table detection."],
                            )
                        )
        finally:
            document.close()
        return sheets

    def _extract_text_sheet_from_pdf(self, source_path: Path) -> dict[str, Any] | None:
        rows: list[list[str]] = []
        with pdfplumber.open(source_path) as document:
            for page in document.pages[:10]:
                text = page.extract_text() or ""
                for line in text.splitlines():
                    cleaned = line.strip()
                    if not cleaned:
                        continue
                    pieces = self._split_text_line(cleaned)
                    rows.append(pieces)

        if not rows:
            return None

        return self._sheet_from_matrix(
            "PDF Text Extraction",
            rows,
            source="pdf-text",
            confidence=0.6,
            notes=["Heuristic text-to-columns extraction."],
        )

    def _extract_pdf_pages_with_ocr(self, source_path: Path) -> list[dict[str, Any]]:
        sheets: list[dict[str, Any]] = []
        document = fitz.open(source_path)
        try:
            for page_index, page in enumerate(document, start=1):
                pixmap = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                image = Image.frombytes("RGB", [pixmap.width, pixmap.height], pixmap.samples)
                sheet = self._sheet_from_ocr_pil_image(image, f"Page {page_index}", "pdf-ocr")
                sheets.append(sheet)
        finally:
            document.close()
        return sheets

    def _sheet_from_ocr_image(self, source_path: Path, sheet_name: str, source: str) -> dict[str, Any]:
        image = self._load_image(source_path)
        matrix, confidence = self._ocr_matrix(image)
        return self._sheet_from_matrix(
            sheet_name,
            matrix,
            source=source,
            confidence=confidence,
            notes=["OCR-based table inference."],
        )

    def _sheet_from_ocr_pil_image(self, image: Image.Image, sheet_name: str, source: str) -> dict[str, Any]:
        rgb_image = image.convert("RGB")
        matrix, confidence = self._ocr_matrix(cv2.cvtColor(np.array(rgb_image), cv2.COLOR_RGB2BGR))
        return self._sheet_from_matrix(
            sheet_name,
            matrix,
            source=source,
            confidence=confidence,
            notes=["OCR-based table inference."],
        )

    def _ocr_matrix(self, image: np.ndarray) -> tuple[list[list[str]], float]:
        scaled = cv2.resize(image, None, fx=1.5, fy=1.5, interpolation=cv2.INTER_CUBIC)
        gray = cv2.cvtColor(scaled, cv2.COLOR_BGR2GRAY)
        filtered = cv2.GaussianBlur(gray, (3, 3), 0)
        binary = cv2.adaptiveThreshold(
            filtered,
            255,
            cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
            cv2.THRESH_BINARY,
            31,
            11,
        )

        raw = pytesseract.image_to_data(
            binary,
            output_type=pytesseract.Output.DICT,
            config="--oem 3 --psm 6",
        )

        lines: dict[tuple[int, int, int], list[dict[str, Any]]] = {}
        confidences: list[float] = []
        count = len(raw["text"])
        for index in range(count):
            text = self._clean_cell(raw["text"][index])
            if not text:
                continue
            conf = self._to_confidence(raw["conf"][index])
            if conf < 0:
                continue
            key = (raw["block_num"][index], raw["par_num"][index], raw["line_num"][index])
            lines.setdefault(key, []).append(
                {
                    "text": text,
                    "left": int(raw["left"][index]),
                    "top": int(raw["top"][index]),
                    "width": int(raw["width"][index]),
                    "right": int(raw["left"][index]) + int(raw["width"][index]),
                }
            )
            confidences.append(conf)

        if not lines:
            raise ConversionError("OCR could not detect readable text in the uploaded image.")

        ordered_lines = sorted(lines.values(), key=lambda row: min(item["top"] for item in row))
        provisional_rows = [self._merge_words_into_cells(row) for row in ordered_lines]
        columns = self._cluster_columns(provisional_rows)
        matrix: list[list[str]] = []

        for cells in provisional_rows:
            row = [""] * len(columns)
            for cell in cells:
                column_index = min(
                    range(len(columns)),
                    key=lambda idx: abs(cell["left"] - columns[idx]),
                )
                row[column_index] = f"{row[column_index]} {cell['text']}".strip()
            if any(value.strip() for value in row):
                matrix.append(row)

        confidence = sum(confidences) / len(confidences) / 100 if confidences else 0.0
        return matrix, confidence

    def _merge_words_into_cells(self, words: list[dict[str, Any]]) -> list[dict[str, Any]]:
        ordered = sorted(words, key=lambda item: item["left"])
        if not ordered:
            return []

        gaps = [
            current["left"] - previous["right"]
            for previous, current in zip(ordered, ordered[1:])
            if current["left"] - previous["right"] > 0
        ]
        threshold = max(24, int(median(gaps) * 1.6)) if gaps else 28

        cells: list[dict[str, Any]] = []
        current = {
            "left": ordered[0]["left"],
            "right": ordered[0]["right"],
            "text": ordered[0]["text"],
        }

        for word in ordered[1:]:
            gap = word["left"] - current["right"]
            if gap > threshold:
                cells.append(current)
                current = {
                    "left": word["left"],
                    "right": word["right"],
                    "text": word["text"],
                }
            else:
                current["right"] = word["right"]
                current["text"] = f"{current['text']} {word['text']}".strip()

        cells.append(current)
        return cells

    def _cluster_columns(self, rows: list[list[dict[str, Any]]]) -> list[int]:
        left_positions = sorted(cell["left"] for row in rows for cell in row)
        if not left_positions:
            return [0]

        widths = [cell["right"] - cell["left"] for row in rows for cell in row]
        threshold = max(32, int(median(widths) * 0.65)) if widths else 40
        columns: list[int] = [left_positions[0]]

        for position in left_positions[1:]:
            if position - columns[-1] > threshold:
                columns.append(position)
            else:
                columns[-1] = int((columns[-1] + position) / 2)

        return columns

    def _dataframe_to_sheet(self, name: str, dataframe: pd.DataFrame, source: str) -> dict[str, Any]:
        normalized = dataframe.fillna("")
        rows = normalized.astype(str).values.tolist()
        matrix = [list(normalized.columns)] + rows
        return self._sheet_from_matrix(
            name,
            matrix,
            source=source,
            confidence=1.0,
            notes=["Imported from an existing structured file."],
        )

    def _sheet_from_matrix(
        self,
        name: str,
        matrix: list[list[Any]],
        *,
        source: str,
        confidence: float,
        notes: list[str],
    ) -> dict[str, Any]:
        cleaned_rows = [self._normalize_row(row) for row in matrix if row is not None]
        cleaned_rows = [row for row in cleaned_rows if any(cell for cell in row)]
        if not cleaned_rows:
            cleaned_rows = [[""]]

        width = max(len(row) for row in cleaned_rows)
        padded = [row + [""] * (width - len(row)) for row in cleaned_rows]
        keep_indices = [
            index for index in range(width) if any((row[index] or "").strip() for row in padded)
        ]
        if keep_indices:
            padded = [[row[index] for index in keep_indices] for row in padded]

        header_row = padded[0]
        body_rows = padded[1:] if self._looks_like_header(header_row) else padded
        headers = self._dedupe_headers(header_row) if self._looks_like_header(header_row) else [
            f"Column {index + 1}" for index in range(len(padded[0]))
        ]

        return {
            "name": name[:31] or "Sheet",
            "source": source,
            "confidence": round(max(0.0, min(confidence, 1.0)), 2),
            "notes": notes,
            "headers": headers,
            "rows": body_rows,
            "row_count": len(body_rows),
            "column_count": len(headers),
        }

    def _normalize_row(self, row: list[Any]) -> list[str]:
        return [self._clean_cell(value) for value in row]

    def _clean_cell(self, value: Any) -> str:
        if value is None:
            return ""
        if isinstance(value, float) and math.isnan(value):
            return ""
        text = str(value).replace("\n", " ").replace("\r", " ").strip()
        text = re.sub(r"\s+", " ", text)
        return text

    def _split_text_line(self, line: str) -> list[str]:
        parts = [piece.strip() for piece in re.split(r"\s{2,}|\t+|\s+\|\s+", line) if piece.strip()]
        if parts:
            return parts
        return [line.strip()]

    def _looks_like_header(self, row: list[str]) -> bool:
        non_empty = [cell for cell in row if cell.strip()]
        if not non_empty:
            return False
        if len(non_empty) == 1 and len(row) == 1:
            return False
        unique_ratio = len({cell.lower() for cell in non_empty}) / len(non_empty)
        numeric_ratio = sum(self._looks_numeric(cell) for cell in non_empty) / len(non_empty)
        return unique_ratio > 0.8 and numeric_ratio < 0.5

    def _looks_numeric(self, value: str) -> bool:
        normalized = value.replace(",", "").replace("$", "").replace("%", "")
        normalized = normalized.replace("(", "-").replace(")", "")
        return bool(re.fullmatch(r"-?\d+(\.\d+)?", normalized))

    def _dedupe_headers(self, headers: list[str]) -> list[str]:
        seen: dict[str, int] = {}
        output: list[str] = []
        for index, header in enumerate(headers, start=1):
            base = header or f"Column {index}"
            count = seen.get(base.lower(), 0)
            seen[base.lower()] = count + 1
            output.append(base if count == 0 else f"{base} {count + 1}")
        return output

    def _valid_matrix(self, matrix: Any) -> bool:
        if not isinstance(matrix, list) or len(matrix) < 2:
            return False
        widths = [len(row) for row in matrix if isinstance(row, list)]
        if not widths or max(widths) < 2:
            return False
        populated = sum(1 for row in matrix if any(self._clean_cell(cell) for cell in row))
        return populated >= 2

    def _to_confidence(self, raw: Any) -> float:
        try:
            return float(raw)
        except (TypeError, ValueError):
            return -1.0

    def _load_image(self, source_path: Path) -> np.ndarray:
        image = cv2.imread(str(source_path))
        if image is not None:
            return image
        pil_image = Image.open(source_path).convert("RGB")
        return cv2.cvtColor(np.array(pil_image), cv2.COLOR_RGB2BGR)
