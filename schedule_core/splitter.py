# -*- coding: utf-8 -*-
"""생산계획 원본 엑셀을 공장·라인 카테고리별 파일로 분리하는 모듈."""

from __future__ import annotations

import os
import re
from contextlib import contextmanager
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Iterator

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

from .config import (
    LINE_CATEGORIES,
    AppConfig,
    extract_plan_code,
    list_input_excel_files,
    logger,
)

HEADER_ALIASES: dict[str, set[str]] = {
    "line": {"line", "라인"},
    "code": {"newcode", "new code", "code", "자재코드"},
    "cf": {"cf"},
    "sku": {"sku", "품목", "품목명"},
    "total": {"total", "합계"},
}

EXCLUDED_LINE_PREFIXES: tuple[str, ...] = ("반자동", "수출", "GRAND")


@dataclass(frozen=True)
class WeekBlock:
    """원본 시트 내 주차(W+0~W+3) 블록 좌표 정보."""

    name: str
    header_row: int
    week_row: int
    start_col: int
    end_col: int
    first_date: date | None


@dataclass(frozen=True)
class SplitFileResult:
    """분리 저장된 개별 엑셀 파일 정보."""

    plant_folder: str
    sheet_name: str
    category: str
    file_path: Path
    row_count: int


@dataclass(frozen=True)
class SplitReport:
    """엑셀 분리 작업 전체 결과 요약."""

    source_file: Path
    plan_code: str
    output_dir: Path
    files: tuple[SplitFileResult, ...]


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip()).casefold()


def matches_header_alias(value: object, key: str) -> bool:
    text = normalize_text(value)
    compact = text.replace(" ", "")
    return any(
        text == alias or compact == alias.replace(" ", "")
        for alias in HEADER_ALIASES[key]
    )


def safe_filename(text: str) -> str:
    return re.sub(r'[<>:"/\\|?*]+', "_", text).strip(" .")


def find_source_file(input_dir: Path) -> Path:
    """input 폴더에서 유일한 원본 xlsx 파일을 찾는다."""
    input_dir.mkdir(parents=True, exist_ok=True)
    candidates = list_input_excel_files(input_dir)
    if not candidates:
        raise FileNotFoundError(f"원본 엑셀 파일이 없습니다: {input_dir}")
    if len(candidates) > 1:
        names = "\n".join(f"- {path.name}" for path in candidates)
        raise RuntimeError(
            f"input 폴더에 원본 xlsx 파일이 여러 개 있습니다. "
            f"GUI에서 파일을 직접 선택하거나 1개만 남겨 주세요:\n{names}"
        )
    return candidates[0]


def find_week_blocks(ws, target_weeks: tuple[str, ...]) -> dict[str, WeekBlock]:
    """시트에서 대상 주차(W+0~W+3) 블록의 행/열 범위를 탐색한다."""
    found: dict[str, WeekBlock] = {}
    for row in ws.iter_rows():
        line_columns = [
            cell.column for cell in row if matches_header_alias(cell.value, "line")
        ]
        if not line_columns:
            continue

        header_row = row[0].row
        for start_col in line_columns:
            search_end = min(ws.max_column, start_col + 14)
            nearby = {
                key: next(
                    (
                        col
                        for col in range(start_col, search_end + 1)
                        if matches_header_alias(ws.cell(header_row, col).value, key)
                    ),
                    None,
                )
                for key in ("code", "cf", "sku", "total")
            }
            if any(col is None for col in nearby.values()):
                continue

            total_col = nearby["total"]
            if total_col is None or total_col <= start_col:
                continue

            week_name: str | None = None
            week_row: int | None = None
            for candidate_row in range(max(1, header_row - 4), header_row + 1):
                values = [
                    normalize_text(ws.cell(candidate_row, col).value).upper()
                    for col in range(start_col, total_col + 1)
                ]
                hit = next(
                    (week for week in target_weeks if week.upper() in values), None
                )
                if hit:
                    week_name, week_row = hit, candidate_row
                    break

            if not week_name or week_row is None:
                continue

            first_date: date | None = None
            for col in range(start_col, total_col + 1):
                val = ws.cell(header_row, col).value
                if isinstance(val, datetime):
                    first_date = val.date()
                    break
                if isinstance(val, date):
                    first_date = val
                    break

            found[week_name] = WeekBlock(
                name=week_name,
                header_row=header_row,
                week_row=week_row,
                start_col=start_col,
                end_col=total_col,
                first_date=first_date,
            )

    missing = [week for week in target_weeks if week not in found]
    if missing:
        raise ValueError(f"주차 블록을 찾을 수 없습니다: {', '.join(missing)}")
    return found


def collect_category_rows(
    ws,
    block: WeekBlock,
    categories: tuple[str, ...] = LINE_CATEGORIES,
) -> dict[str, list[int]]:
    """시트 본문에서 라인 카테고리(BTL/CAN/PET/KEG)별 유효 행 번호를 수집한다."""
    result: dict[str, list[int]] = {category: [] for category in categories}
    current: str | None = None
    scan_end_col = min(ws.max_column, block.end_col)

    for row in range(block.header_row + 1, ws.max_row + 1):
        line_value = normalize_text(ws.cell(row, block.start_col).value).upper()

        # 반자동, 수출 및 Grand Total 행은 결과에서 제외
        if any(line_value.startswith(prefix) for prefix in EXCLUDED_LINE_PREFIXES):
            current = None
            continue

        # KEG.1처럼 카테고리 뒤에 구분자/숫자/점이 오는 라인도 인식
        detected = next(
            (
                category
                for category in categories
                if re.match(
                    rf"^{re.escape(category)}(?:[\s\d.]|$)",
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
            for col in range(block.start_col, scan_end_col + 1)
        )
        if row_has_content:
            result[current].append(row)

    return {category: rows for category, rows in result.items() if rows}


def _copy_cell(source_cell, target_cell, value_cell=None) -> None:
    if isinstance(source_cell, MergedCell):
        return
    target_cell.value = (
        value_cell.value if value_cell is not None else source_cell.value
    )
    if source_cell.has_style:
        target_cell._style = copy(source_cell._style)
    target_cell.number_format = source_cell.number_format
    target_cell.font = copy(source_cell.font)
    target_cell.fill = copy(source_cell.fill)
    target_cell.border = copy(source_cell.border)
    target_cell.alignment = copy(source_cell.alignment)
    target_cell.protection = copy(source_cell.protection)


def _copy_week_block(
    source_ws,
    value_ws,
    target_ws,
    block: WeekBlock,
    selected_rows: list[int],
    target_start_row: int,
) -> int:
    source_rows = list(range(block.week_row, block.header_row + 1)) + selected_rows
    width = block.end_col - block.start_col + 1

    for target_offset, source_row in enumerate(source_rows):
        target_row = target_start_row + target_offset
        target_ws.row_dimensions[target_row].height = source_ws.row_dimensions[
            source_row
        ].height
        for col_offset in range(width):
            source_col = block.start_col + col_offset
            _copy_cell(
                source_ws.cell(source_row, source_col),
                target_ws.cell(target_row, 1 + col_offset),
                value_ws.cell(source_row, source_col),
            )

    for col_offset in range(width):
        source_col = block.start_col + col_offset
        target_col = 1 + col_offset
        src_dim = source_ws.column_dimensions[get_column_letter(source_col)]
        dst_dim = target_ws.column_dimensions[get_column_letter(target_col)]
        dst_dim.width = src_dim.width
        dst_dim.hidden = src_dim.hidden

    return target_start_row + len(source_rows)


def build_category_workbook(
    source_ws,
    value_ws,
    weeks: dict[str, WeekBlock],
    target_weeks: tuple[str, ...],
    category: str,
    rows: list[int],
) -> Workbook:
    """특정 공장·카테고리의 4주치 블록을 새 워크북에 구성한다."""
    workbook = Workbook()
    target_ws = workbook.active
    target_ws.title = category
    target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines

    next_row = 1
    for week_name in target_weeks:
        next_row = _copy_week_block(
            source_ws, value_ws, target_ws, weeks[week_name], rows, next_row
        )
        next_row += 2

    target_ws.freeze_panes = "A3"
    target_ws.page_setup.orientation = source_ws.page_setup.orientation
    target_ws.page_setup.paperSize = source_ws.page_setup.paperSize
    target_ws.sheet_properties.pageSetUpPr.fitToPage = True
    target_ws.page_setup.fitToWidth = 1
    target_ws.page_setup.fitToHeight = 0
    return workbook


def _save_workbook_atomically(workbook: Workbook, output_file: Path) -> None:
    temp_file = output_file.with_suffix(".tmp.xlsx")
    try:
        workbook.save(temp_file)
        workbook.close()
        os.replace(temp_file, output_file)
    except Exception:
        workbook.close()
        if temp_file.exists():
            try:
                temp_file.unlink()
            except OSError:
                pass
        raise


@contextmanager
def _open_dual_workbooks(source_path: Path) -> Iterator[tuple[Workbook, Workbook]]:
    """서식용(data_only=False)과 계산값용(data_only=True) 워크북을 안전하게 열고 닫는다."""
    source_book = load_workbook(source_path, data_only=False)
    value_book = None
    try:
        value_book = load_workbook(source_path, data_only=True)
        yield source_book, value_book
    finally:
        source_book.close()
        if value_book is not None:
            value_book.close()


def split_production_schedule(
    config: AppConfig,
    source_file: Path | None = None,
    plan_code: str | None = None,
) -> SplitReport:
    """원본 생산계획 엑셀을 공장/카테고리별 엑셀 파일로 분리 저장한다."""
    base_dir = config.base_dir.expanduser().resolve()
    output_root = (base_dir / "output").resolve()
    base_dir.mkdir(parents=True, exist_ok=True)
    output_root.mkdir(parents=True, exist_ok=True)

    resolved_source = (
        source_file.expanduser().resolve()
        if source_file is not None
        else find_source_file((base_dir / "input").resolve())
    )
    resolved_plan_code = (
        plan_code.strip() if plan_code and plan_code.strip() else extract_plan_code(resolved_source)
    )
    run_dir = output_root / resolved_plan_code
    run_dir.mkdir(parents=True, exist_ok=True)

    logger.info("엑셀 분리 시작: %s (계획명: %s)", resolved_source.name, resolved_plan_code)

    saved_files: list[SplitFileResult] = []
    with _open_dual_workbooks(resolved_source) as (source_book, value_book):
        for plant in config.plants:
            if plant.sheet_name not in source_book.sheetnames:
                raise KeyError(f"공장 시트가 없습니다: {plant.sheet_name}")

            source_ws = source_book[plant.sheet_name]
            value_ws = value_book[plant.sheet_name]
            weeks = find_week_blocks(source_ws, config.target_weeks)
            first_block = weeks[config.target_weeks[0]]
            rows_by_category = collect_category_rows(source_ws, first_block)

            logger.info(
                "[%s] 시트 '%s' 분석 완료 -> 카테고리 %d개 (%s)",
                plant.folder_name,
                plant.sheet_name,
                len(rows_by_category),
                ", ".join(rows_by_category.keys()) or "없음",
            )

            safe_plant = safe_filename(plant.folder_name)
            for category, rows in rows_by_category.items():
                category_dir = run_dir / safe_plant / category
                category_dir.mkdir(parents=True, exist_ok=True)
                output_file = (
                    category_dir / f"{safe_plant}_{category}_{resolved_plan_code}.xlsx"
                )
                wb = build_category_workbook(
                    source_ws, value_ws, weeks, config.target_weeks, category, rows
                )
                _save_workbook_atomically(wb, output_file)
                saved_files.append(
                    SplitFileResult(
                        plant_folder=plant.folder_name,
                        sheet_name=plant.sheet_name,
                        category=category,
                        file_path=output_file,
                        row_count=len(rows),
                    )
                )
                logger.info("  저장: %s (%d행)", output_file.name, len(rows))

    logger.info("엑셀 분리 완료: 총 %d개 파일 -> %s", len(saved_files), run_dir)
    return SplitReport(
        source_file=resolved_source,
        plan_code=resolved_plan_code,
        output_dir=run_dir,
        files=tuple(saved_files),
    )
