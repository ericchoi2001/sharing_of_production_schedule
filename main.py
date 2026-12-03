from __future__ import annotations

import os
import re
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

from config import BASE_DIR, INPUT_DIR, OUTPUT_DIR, PLANT_SHEETS, TARGET_WEEKS

HEADER_ALIASES = {
    "line": {"line", "라인"},
    "code": {"newcode", "new code", "code", "자재코드"},
    "cf": {"cf"},
    "sku": {"sku", "품목", "품목명"},
    "total": {"total", "합계"},
}
LINE_CATEGORIES = ("BTL", "CAN", "PET", "KEG")

@dataclass(frozen=True)
class WeekBlock:
    name: str
    header_row: int
    week_row: int
    start_col: int
    end_col: int
    first_date: date | None

def normalize(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip()).casefold()

def matches_alias(value: object, key: str) -> bool:
    text = normalize(value)
    compact = text.replace(" ", "")
    return any(text == alias or compact == alias.replace(" ", "") for alias in HEADER_ALIASES[key])

def find_week_blocks(ws) -> dict[str, WeekBlock]:
    found: dict[str, WeekBlock] = {}
    for row in ws.iter_rows():
        line_columns = [cell.column for cell in row if matches_alias(cell.value, "line")]
        for start_col in line_columns:
            header_row = row[0].row
            nearby = {
                key: next((col for col in range(start_col, min(ws.max_column, start_col + 14) + 1)
                           if matches_alias(ws.cell(header_row, col).value, key)), None)
                for key in ("code", "cf", "sku", "total")
            }
            if any(value is None for value in nearby.values()):
                continue
            total_col = nearby["total"]
            if total_col is None or total_col <= start_col:
                continue
            week_name = None
            week_row = None
            for candidate_row in range(max(1, header_row - 4), header_row + 1):
                values = [normalize(ws.cell(candidate_row, col).value).upper()
                          for col in range(start_col, total_col + 1)]
                hit = next((week for week in TARGET_WEEKS if week.upper() in values), None)
                if hit:
                    week_name, week_row = hit, candidate_row
                    break
            if not week_name or week_row is None:
                continue
            first_date = None
            for col in range(start_col, total_col + 1):
                value = ws.cell(header_row, col).value
                if isinstance(value, datetime):
                    first_date = value.date()
                    break
                if isinstance(value, date):
                    first_date = value
                    break
            found[week_name] = WeekBlock(week_name, header_row, week_row, start_col, total_col, first_date)
    missing = [week for week in TARGET_WEEKS if week not in found]
    if missing:
        raise ValueError(f"주차 블록을 찾을 수 없습니다: {', '.join(missing)}")
    return found

def category_rows(ws, line_col: int, header_row: int) -> dict[str, list[int]]:
    result = {category: [] for category in LINE_CATEGORIES}
    current: str | None = None

    for row in range(header_row + 1, ws.max_row + 1):
        line_value = normalize(ws.cell(row, line_col).value).upper()

        # 반자동, 수출 및 Grand Total 행은 결과에서 제외합니다.
        # 이미 수집한 이전 카테고리 행에는 영향을 주지 않습니다.
        if line_value.startswith("반자동"):
            current = None
            continue
        if line_value.startswith("수출"):
            current = None
            continue
        if line_value.startswith("GRAND"):
            current = None
            continue

        # KEG.1처럼 카테고리 다음에 점이 오는 라인도 인식합니다.
        detected = next(
            (
                category
                for category in LINE_CATEGORIES
                if re.match(
                    rf"^{category}(?:[\s\d.]|$)",
                    line_value,
                    flags=re.IGNORECASE,
                )
            ),
            None,
        )

        if detected:
            current = detected

        if current is None:
            continue

        row_has_content = any(
            ws.cell(row, col).value is not None
            for col in range(
                line_col,
                min(ws.max_column, line_col + 11) + 1,
            )
        )
        if row_has_content:
            result[current].append(row)

    return {category: rows for category, rows in result.items() if rows}

def copy_cell(source_cell, target_cell, value_cell=None) -> None:
    if isinstance(source_cell, MergedCell):
        return
    target_cell.value = value_cell.value if value_cell is not None else source_cell.value
    if source_cell.has_style:
        target_cell._style = copy(source_cell._style)
    target_cell.number_format = source_cell.number_format
    target_cell.font = copy(source_cell.font)
    target_cell.fill = copy(source_cell.fill)
    target_cell.border = copy(source_cell.border)
    target_cell.alignment = copy(source_cell.alignment)
    target_cell.protection = copy(source_cell.protection)

def copy_block(source_ws, value_ws, target_ws, block: WeekBlock,
               selected_rows: list[int], target_start_row: int) -> int:
    source_rows = list(range(block.week_row, block.header_row + 1)) + selected_rows
    width = block.end_col - block.start_col + 1
    for target_offset, source_row in enumerate(source_rows):
        target_row = target_start_row + target_offset
        target_ws.row_dimensions[target_row].height = source_ws.row_dimensions[source_row].height
        for column_offset in range(width):
            source_col = block.start_col + column_offset
            copy_cell(source_ws.cell(source_row, source_col),
                      target_ws.cell(target_row, 1 + column_offset),
                      value_ws.cell(source_row, source_col))
    for column_offset in range(width):
        source_col = block.start_col + column_offset
        target_col = 1 + column_offset
        source_dimension = source_ws.column_dimensions[get_column_letter(source_col)]
        target_dimension = target_ws.column_dimensions[get_column_letter(target_col)]
        target_dimension.width = source_dimension.width
        target_dimension.hidden = source_dimension.hidden
    return target_start_row + len(source_rows)

def safe_filename(text: str) -> str:
    return re.sub(r'[<>:"/\\|?*]+', "_", text).strip(" .")

def extract_plan_name(source_path: Path) -> str:
    matches = re.findall(r"(?<!\d)(\d{4})(?!\d)", source_path.stem)
    if not matches:
        raise ValueError("원본 파일명에서 4자리 계획명을 찾을 수 없습니다. 예: DOI of Main SKU_1104_FCST.xlsx")
    return matches[-1]

def create_output_workbook(source_ws, value_ws, weeks, category: str, rows: list[int]):
    workbook = Workbook()
    target_ws = workbook.active
    target_ws.title = category
    target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
    next_row = 1
    for week_name in TARGET_WEEKS:
        next_row = copy_block(source_ws, value_ws, target_ws, weeks[week_name], rows, next_row)
        next_row += 2
    target_ws.freeze_panes = "A3"
    target_ws.page_setup.orientation = source_ws.page_setup.orientation
    target_ws.page_setup.paperSize = source_ws.page_setup.paperSize
    target_ws.sheet_properties.pageSetUpPr.fitToPage = True
    target_ws.page_setup.fitToWidth = 1
    target_ws.page_setup.fitToHeight = 0
    return workbook

def find_source_file(input_dir: Path) -> Path:
    input_dir.mkdir(parents=True, exist_ok=True)
    candidates = [path for path in input_dir.glob("*.xlsx") if not path.name.startswith("~$")]
    if not candidates:
        raise FileNotFoundError(f"원본 엑셀 파일이 없습니다: {input_dir}")
    if len(candidates) > 1:
        raise RuntimeError("input 폴더에는 원본 xlsx 파일을 하나만 두어야 합니다.\n" +
                           "\n".join(f"- {path.name}" for path in candidates))
    return candidates[0]

def main() -> None:
    base_dir = Path(BASE_DIR).expanduser().resolve()
    input_dir = Path(INPUT_DIR).expanduser().resolve()
    output_root = Path(OUTPUT_DIR).expanduser().resolve()
    base_dir.mkdir(parents=True, exist_ok=True)
    output_root.mkdir(parents=True, exist_ok=True)
    source_path = find_source_file(input_dir)
    source_book = load_workbook(source_path, data_only=False)
    value_book = load_workbook(source_path, data_only=True)
    run_name = extract_plan_name(source_path)
    run_dir = output_root / run_name
    run_dir.mkdir(parents=True, exist_ok=True)
    for plant_name, sheet_name in PLANT_SHEETS.items():
        if sheet_name not in source_book.sheetnames:
            raise KeyError(f"공장 시트가 없습니다: {sheet_name}")
        source_ws = source_book[sheet_name]
        value_ws = value_book[sheet_name]
        weeks = find_week_blocks(source_ws)
        rows_by_category = category_rows(source_ws, weeks[TARGET_WEEKS[0]].start_col,
                                         weeks[TARGET_WEEKS[0]].header_row)
        for category, rows in rows_by_category.items():
            category_dir = run_dir / safe_filename(plant_name) / category
            category_dir.mkdir(parents=True, exist_ok=True)
            output_file = category_dir / f"{safe_filename(plant_name)}_{category}_{run_name}.xlsx"
            workbook = create_output_workbook(source_ws, value_ws, weeks, category, rows)
            temp_file = output_file.with_suffix(".tmp.xlsx")
            workbook.save(temp_file)
            workbook.close()
            os.replace(temp_file, output_file)
            print(f"저장: {output_file}")
    source_book.close()
    value_book.close()
    print(f"원본: {source_path}")
    print(f"완료: {run_dir}")

if __name__ == "__main__":
    main()
