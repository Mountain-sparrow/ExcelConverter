from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


class WorkbookExporter:
    def __init__(self, export_dir: Path) -> None:
        self.export_dir = export_dir
        self.export_dir.mkdir(parents=True, exist_ok=True)

    def export(self, session: dict[str, Any]) -> Path:
        workbook = Workbook()
        default_sheet = workbook.active
        workbook.remove(default_sheet)

        used_titles: set[str] = set()
        sheets = session.get("sheets", [])
        for sheet in sheets:
            self._write_sheet(workbook, sheet, used_titles)

        if not sheets:
            sheet = workbook.create_sheet("Extracted")
            sheet["A1"] = "No extracted content available."

        metadata = workbook.create_sheet(self._unique_title("Notes", used_titles))
        self._write_metadata(metadata, session)

        file_stem = self._slugify(Path(session.get("source_name", "converted")).stem) or "converted"
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = self.export_dir / f"{file_stem}_{timestamp}.xlsx"
        workbook.save(output_path)
        return output_path

    def _write_sheet(self, workbook: Workbook, sheet_payload: dict[str, Any], used_titles: set[str]) -> None:
        title = self._unique_title(sheet_payload.get("name", "Sheet"), used_titles)
        sheet = workbook.create_sheet(title)
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = "A2"

        headers = [str(value or "").strip() for value in sheet_payload.get("headers", [])]
        rows = sheet_payload.get("rows", [])

        header_fill = PatternFill("solid", fgColor="183B4E")
        header_font = Font(color="FFFFFF", bold=True)
        row_fill = PatternFill("solid", fgColor="F7F3E9")
        thin_border = Border(bottom=Side(style="thin", color="D4C9B8"))

        for column_index, header in enumerate(headers, start=1):
            cell = sheet.cell(row=1, column=column_index, value=header or f"Column {column_index}")
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        for row_index, row in enumerate(rows, start=2):
            for column_index, value in enumerate(row, start=1):
                cell = sheet.cell(row=row_index, column=column_index, value=self._excel_value(value))
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = thin_border
                if row_index % 2 == 0:
                    cell.fill = row_fill

        if headers:
            sheet.auto_filter.ref = sheet.dimensions

        for index, header in enumerate(headers or ["Column 1"], start=1):
            values = [header]
            values.extend(str(row[index - 1]) for row in rows if index - 1 < len(row))
            width = min(max(len(str(value)) for value in values) + 2, 36)
            sheet.column_dimensions[get_column_letter(index)].width = max(width, 12)

    def _write_metadata(self, sheet: Any, session: dict[str, Any]) -> None:
        rows = [
            ("Source file", session.get("source_name", "")),
            ("Source type", session.get("source_type", "")),
            ("Extraction mode", session.get("extraction_mode", "")),
            ("OCR available", "Yes" if session.get("ocr_available") else "No"),
            ("Generated at", datetime.now().isoformat(timespec="seconds")),
        ]

        notes = session.get("notes", [])
        for row_index, (label, value) in enumerate(rows, start=1):
            sheet.cell(row=row_index, column=1, value=label).font = Font(bold=True)
            sheet.cell(row=row_index, column=2, value=value)

        start_row = len(rows) + 2
        sheet.cell(row=start_row, column=1, value="Conversion notes").font = Font(bold=True)
        for note_index, note in enumerate(notes, start=start_row + 1):
            sheet.cell(row=note_index, column=1, value=note)

        sheet.column_dimensions["A"].width = 20
        sheet.column_dimensions["B"].width = 80

    def _excel_value(self, value: Any) -> Any:
        if value is None:
            return ""

        text = str(value).strip()
        if not text:
            return ""

        negative = text.startswith("(") and text.endswith(")")
        normalized = text.replace("$", "").replace(",", "").replace("(", "").replace(")", "")

        if normalized.endswith("%"):
            numeric = normalized[:-1]
            if self._is_number(numeric):
                result = float(numeric) / 100
                return -result if negative else result

        if self._is_number(normalized):
            result = float(normalized)
            if result.is_integer():
                return int(-result if negative else result)
            return -result if negative else result

        if any(token in text for token in ("/", "-")) and len(text) <= 20:
            parsed = pd.to_datetime(text, errors="coerce")
            if not pd.isna(parsed):
                return parsed.to_pydatetime()

        return text

    def _is_number(self, value: str) -> bool:
        return bool(re.fullmatch(r"-?\d+(\.\d+)?", value))

    def _slugify(self, value: str) -> str:
        return re.sub(r"[^a-z0-9]+", "-", value.lower()).strip("-")

    def _unique_title(self, raw_title: str, used_titles: set[str]) -> str:
        base = (raw_title or "Sheet").strip()[:31] or "Sheet"
        candidate = base
        counter = 1
        while candidate in used_titles:
            suffix = f" {counter}"
            candidate = f"{base[: 31 - len(suffix)]}{suffix}"
            counter += 1
        used_titles.add(candidate)
        return candidate
