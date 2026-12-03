# -*- coding: utf-8 -*-
"""생산계획 분리 및 Outlook 메일 생성 파이프라인 오케스트레이션 모듈."""

from __future__ import annotations

from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Callable

from .config import RECIPIENTS_FILE_PATH, AppConfig, logger
from .mailer import MailReport, create_outlook_mails
from .recipients import load_recipients
from .splitter import SplitReport, split_production_schedule


class RunMode(str, Enum):
    """파이프라인 실행 모드."""

    ALL = "all"
    SPLIT_ONLY = "split"
    MAIL_ONLY = "mail"


@dataclass(frozen=True)
class PipelineResult:
    """파이프라인 실행 결과 통합 모델."""

    mode: RunMode
    plan_code: str
    output_dir: Path
    split_report: SplitReport | None = None
    mail_report: MailReport | None = None

    @property
    def has_mail_errors(self) -> bool:
        return self.mail_report is not None and bool(self.mail_report.failed)


def run_pipeline(
    config: AppConfig,
    *,
    mode: RunMode = RunMode.ALL,
    source_file: Path | None = None,
    plan_code: str | None = None,
    recipients_path: Path = RECIPIENTS_FILE_PATH,
    outlook_factory: Callable[[], object] | None = None,
) -> PipelineResult:
    """선택한 모드(전체 / 엑셀 분리만 / 메일 생성만)에 따라 파이프라인을 실행한다."""
    split_report: SplitReport | None = None
    mail_report: MailReport | None = None
    resolved_plan_code = (plan_code or "").strip()
    output_dir = config.output_dir

    if mode in (RunMode.ALL, RunMode.SPLIT_ONLY):
        split_report = split_production_schedule(
            config,
            source_file=source_file,
            plan_code=resolved_plan_code or None,
        )
        resolved_plan_code = split_report.plan_code
        output_dir = split_report.output_dir

    if mode in (RunMode.ALL, RunMode.MAIL_ONLY):
        recipients = load_recipients(recipients_path)
        mail_report = create_outlook_mails(
            config,
            recipients,
            plan_code=resolved_plan_code or None,
            outlook_factory=outlook_factory,
        )
        resolved_plan_code = mail_report.plan_dir.name
        output_dir = mail_report.plan_dir

    logger.info("전체 작업 종료 (계획명: %s, 폴더: %s)", resolved_plan_code, output_dir)
    return PipelineResult(
        mode=mode,
        plan_code=resolved_plan_code,
        output_dir=output_dir,
        split_report=split_report,
        mail_report=mail_report,
    )
