# -*- coding: utf-8 -*-
"""생산계획 2차 업체 공유 자동화 설정 및 PC 환경 자동 탐색 모듈."""

from __future__ import annotations

import json
import logging
import os
import re
from dataclasses import dataclass, field
from pathlib import Path

logger = logging.getLogger("production_schedule")
if not logger.handlers:
    _stream_handler = logging.StreamHandler()
    _stream_handler.setFormatter(
        logging.Formatter("[%(asctime)s] %(levelname)s - %(message)s", "%H:%M:%S")
    )
    logger.addHandler(_stream_handler)
    logger.setLevel(logging.INFO)

SCRIPT_DIR = Path(__file__).resolve().parent.parent
CONFIG_FILE_PATH = SCRIPT_DIR / "schedule_config.json"
RECIPIENTS_FILE_PATH = SCRIPT_DIR / "recipients.json"

RELATIVE_ONEDRIVE_SUBPATH = Path(
    r"APAC EA Proc. & Sust_ - General"
    r"\DIRECT\12 - Operation\PKG"
    r"\생산계획 2차 업체 전달 (py)"
)

TARGET_WEEKS: tuple[str, ...] = ("W+0", "W+1", "W+2", "W+3")
LINE_CATEGORIES: tuple[str, ...] = ("BTL", "CAN", "PET", "KEG")

PLAN_CODE_PATTERN = re.compile(r"(?<!\d)(\d{4})(?!\d)")
EXACT_PLAN_CODE_PATTERN = re.compile(r"^\d{4}$")

DEFAULT_CC = "jessi.jiang@ob.co.kr; hannah.kim@ob.co.kr"
DEFAULT_SUBJECT_TEMPLATE = "[오비맥주] {week} 생산계획 공유 ({plant}_{category})"
DEFAULT_BODY = (
    "안녕하세요, 오비맥주 구매팀 최문혁입니다.\n\n"
    "생산계획 전달드립니다.\n\n"
    "감사합니다.\n"
    "최문혁 드림"
)


@dataclass(frozen=True)
class PlantSpec:
    """공장 폴더명과 엑셀 시트명의 단일 매핑 정의."""

    folder_name: str
    sheet_name: str


DEFAULT_PLANTS: tuple[PlantSpec, ...] = (
    PlantSpec("ICH_이천", "prod_ICH"),
    PlantSpec("GWJ_광주", "prod_GWJ"),
    PlantSpec("CHJ_청주", "prod_CHJ"),
    PlantSpec("JEJU_제주", "prod_JEJU"),
)


def detect_default_base_dir() -> Path:
    """현재 PC의 OneDrive 경로를 자동 탐색하고, 없으면 문서 폴더를 반환한다."""
    onedrive_roots: list[Path] = []
    for env_key in ("OneDriveCommercial", "OneDrive"):
        raw = os.environ.get(env_key, "").strip()
        if raw:
            onedrive_roots.append(Path(raw))

    home = Path.home()
    onedrive_roots.append(home / "OneDrive - Anheuser-Busch InBev")

    for root in onedrive_roots:
        candidate = root / RELATIVE_ONEDRIVE_SUBPATH
        if candidate.exists():
            return candidate

    for root in onedrive_roots:
        if root.exists():
            return root / RELATIVE_ONEDRIVE_SUBPATH

    return home / "Documents" / "생산계획_2차_업체_전달"


def extract_plan_code(source_path: Path) -> str:
    """원본 엑셀 파일명에서 4자리 계획명(예: 1104)을 추출한다."""
    matches = PLAN_CODE_PATTERN.findall(source_path.stem)
    if not matches:
        raise ValueError(
            "원본 파일명에서 4자리 계획명을 찾을 수 없습니다. "
            "예: DOI of Main SKU_1104_FCST.xlsx"
        )
    return matches[-1]


def list_input_excel_files(input_dir: Path) -> list[Path]:
    """input 폴더 내 임시파일(~$)을 제외한 xlsx 파일 목록을 최신순으로 반환한다."""
    if not input_dir.is_dir():
        return []
    candidates = [
        path
        for path in input_dir.glob("*.xlsx")
        if path.is_file() and not path.name.startswith("~$")
    ]
    return sorted(candidates, key=lambda p: p.stat().st_mtime, reverse=True)


def list_plan_folders(output_dir: Path) -> list[Path]:
    """output 폴더 내 4자리 계획명 결과 폴더를 최신순으로 반환한다."""
    if not output_dir.is_dir():
        return []
    folders = [
        path
        for path in output_dir.iterdir()
        if path.is_dir() and EXACT_PLAN_CODE_PATTERN.fullmatch(path.name)
    ]
    return sorted(folders, key=lambda p: p.stat().st_mtime, reverse=True)


@dataclass(frozen=True)
class AppConfig:
    """생산계획 분리 및 Outlook 메일 생성 설정."""

    base_dir: Path = field(default_factory=detect_default_base_dir)
    cc: str = DEFAULT_CC
    subject_template: str = DEFAULT_SUBJECT_TEMPLATE
    body: str = DEFAULT_BODY
    auto_send: bool = False
    target_weeks: tuple[str, ...] = TARGET_WEEKS
    plants: tuple[PlantSpec, ...] = DEFAULT_PLANTS

    @property
    def input_dir(self) -> Path:
        return self.base_dir / "input"

    @property
    def output_dir(self) -> Path:
        return self.base_dir / "output"

    @property
    def sheet_to_folder(self) -> dict[str, str]:
        return {plant.sheet_name: plant.folder_name for plant in self.plants}

    @property
    def folder_to_sheet(self) -> dict[str, str]:
        return {plant.folder_name: plant.sheet_name for plant in self.plants}

    def to_dict(self) -> dict:
        return {
            "base_dir": str(self.base_dir),
            "cc": self.cc,
            "subject_template": self.subject_template,
            "body": self.body,
            "auto_send": self.auto_send,
        }

    @classmethod
    def from_dict(cls, data: dict) -> AppConfig:
        defaults = cls()
        raw_base = str(data.get("base_dir") or "").strip()
        base_dir = Path(raw_base) if raw_base else defaults.base_dir

        return cls(
            base_dir=base_dir,
            cc=str(data.get("cc", defaults.cc)).strip(),
            subject_template=str(
                data.get("subject_template") or defaults.subject_template
            ).strip(),
            body=str(data.get("body") if data.get("body") is not None else defaults.body),
            auto_send=bool(data.get("auto_send", False)),
        )


def load_config(config_path: Path = CONFIG_FILE_PATH) -> AppConfig:
    """저장된 JSON 설정을 불러오며, 없으면 현재 PC 환경 기준 기본값을 반환한다."""
    if config_path.is_file():
        try:
            data = json.loads(config_path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return AppConfig.from_dict(data)
        except Exception as err:
            logger.warning("설정 파일 읽기 실패(기본값 사용): %s", err)
    return AppConfig()


def save_config(config: AppConfig, config_path: Path = CONFIG_FILE_PATH) -> None:
    """현재 설정을 JSON 파일로 저장한다."""
    config_path.parent.mkdir(parents=True, exist_ok=True)
    config_path.write_text(
        json.dumps(config.to_dict(), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def validate_config(
    config: AppConfig,
    *,
    run_split: bool,
    run_mail: bool,
    source_file: Path | None = None,
    plan_code: str = "",
) -> list[str]:
    """실행 전 설정 및 입력값 유효성을 점검한다."""
    errors: list[str] = []

    if not str(config.base_dir).strip():
        errors.append("기준 폴더 경로를 지정해 주세요.")

    if run_split:
        if source_file is None:
            errors.append("원본 엑셀 파일(.xlsx)을 선택해 주세요.")
        elif not source_file.is_file():
            errors.append(f"원본 엑셀 파일을 찾을 수 없습니다: {source_file}")
        elif source_file.suffix.lower() != ".xlsx":
            errors.append("원본 파일은 .xlsx 형식이어야 합니다.")

    cleaned_code = plan_code.strip()
    if cleaned_code and not EXACT_PLAN_CODE_PATTERN.fullmatch(cleaned_code):
        errors.append("계획명은 4자리 숫자여야 합니다. (예: 1104)")

    if run_mail:
        if not config.subject_template.strip():
            errors.append("메일 제목 템플릿이 비어 있습니다.")
        try:
            config.subject_template.format(week="0000", plant="ICH_이천", category="BTL")
        except (KeyError, ValueError) as err:
            errors.append(
                f"메일 제목 템플릿 형식이 올바르지 않습니다 ({err}). "
                "사용 가능 변수: {week}, {plant}, {category}"
            )
        if not run_split:
            if not cleaned_code:
                if not list_plan_folders(config.output_dir):
                    errors.append(
                        f"output 폴더에 4자리 계획명 폴더가 없습니다: {config.output_dir}"
                    )
            elif not (config.output_dir / cleaned_code).is_dir():
                errors.append(
                    f"선택한 계획명 결과 폴더가 존재하지 않습니다: "
                    f"{config.output_dir / cleaned_code}"
                )

    return errors
