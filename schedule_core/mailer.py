# -*- coding: utf-8 -*-
"""Windows 클래식 Outlook COM 자동화로 업체별 메일 초안 생성/발송을 수행하는 모듈."""

from __future__ import annotations

from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterator

from .config import AppConfig, list_plan_folders, logger
from .recipients import (
    RecipientKey,
    VendorRecipient,
    normalize_addresses,
    normalize_cc,
)

try:
    import pythoncom
    import win32com.client

    HAS_PYWIN32 = True
except ImportError:
    pythoncom = None
    win32com = None
    HAS_PYWIN32 = False


@dataclass(frozen=True)
class MailItemResult:
    """개별 공장·카테고리 메일 처리 결과."""

    sheet_name: str
    plant_folder: str
    category: str
    subject: str
    attachment: Path | None
    recipient_count: int
    sent: bool
    error: str | None = None

    @property
    def ok(self) -> bool:
        return self.error is None


@dataclass(frozen=True)
class MailReport:
    """Outlook 메일 생성/발송 전체 결과 요약."""

    plan_dir: Path
    auto_send: bool
    items: tuple[MailItemResult, ...]

    @property
    def succeeded(self) -> list[MailItemResult]:
        return [item for item in self.items if item.ok]

    @property
    def failed(self) -> list[MailItemResult]:
        return [item for item in self.items if not item.ok]


@contextmanager
def _com_context() -> Iterator[None]:
    """GUI 백그라운드 스레드에서도 안전하게 COM 객체를 사용할 수 있도록 초기화한다."""
    if not HAS_PYWIN32 or pythoncom is None:
        yield
        return

    pythoncom.CoInitialize()
    try:
        yield
    finally:
        pythoncom.CoUninitialize()


def _default_outlook_factory():
    if not HAS_PYWIN32 or win32com is None:
        raise RuntimeError(
            "Outlook 연동에는 pywin32가 필요합니다. (pip install pywin32)"
        )
    return win32com.client.Dispatch("Outlook.Application")


def resolve_plan_dir(output_dir: Path, plan_code: str | None = None) -> Path:
    """대상 4자리 계획명 폴더를 찾는다. plan_code 미지정 시 가장 최근 폴더를 선택한다."""
    resolved_root = output_dir.expanduser().resolve()
    if plan_code and plan_code.strip():
        target = resolved_root / plan_code.strip()
        if not target.is_dir():
            raise FileNotFoundError(f"지정한 계획명 폴더를 찾을 수 없습니다: {target}")
        return target

    folders = list_plan_folders(resolved_root)
    if not folders:
        raise FileNotFoundError(
            f"4자리 계획명 결과 폴더를 찾을 수 없습니다: {resolved_root}"
        )
    return folders[0]


def find_attachment(plan_dir: Path, plant_folder: str, category: str) -> Path:
    """공장/카테고리 폴더에서 정확히 1개의 첨부 xlsx 파일을 찾는다."""
    category_dir = plan_dir / plant_folder / category
    if not category_dir.is_dir():
        raise FileNotFoundError(f"카테고리 결과 폴더가 없습니다: {category_dir}")

    files = [
        path
        for path in category_dir.glob("*.xlsx")
        if path.is_file() and not path.name.startswith("~$")
    ]
    if len(files) != 1:
        raise RuntimeError(
            f"첨부파일은 정확히 1개여야 합니다: {category_dir} (현재 {len(files)}개)"
        )
    return files[0]


def create_outlook_mails(
    config: AppConfig,
    recipients: dict[RecipientKey, list[VendorRecipient]],
    *,
    plan_code: str | None = None,
    outlook_factory: Callable[[], object] | None = None,
) -> MailReport:
    """공장·카테고리별로 Outlook 메일 초안을 생성하거나 즉시 발송한다."""
    plan_dir = resolve_plan_dir(config.output_dir, plan_code)
    plant_map = config.sheet_to_folder
    cc_text = normalize_cc(config.cc)
    action_label = "즉시 발송" if config.auto_send else "초안 저장"

    logger.info(
        "Outlook 메일 %s 시작 (계획 폴더: %s, 대상 그룹: %d건)",
        action_label,
        plan_dir.name,
        len(recipients),
    )

    results: list[MailItemResult] = []
    factory = outlook_factory or _default_outlook_factory

    with _com_context():
        outlook = factory()
        for (sheet_name, category), vendors in recipients.items():
            plant_folder = plant_map.get(sheet_name, "")
            subject = ""
            attachment: Path | None = None
            try:
                if not plant_folder:
                    raise KeyError(f"알 수 없는 공장 시트명입니다: {sheet_name}")

                attachment = find_attachment(plan_dir, plant_folder, category)
                bcc = normalize_addresses(vendors)
                if not bcc:
                    raise ValueError("숨은 참조(BCC) 수신자가 없습니다.")

                recipient_count = len([addr for addr in bcc.split(";") if addr.strip()])
                subject = config.subject_template.format(
                    week=plan_dir.name,
                    plant=plant_folder,
                    category=category,
                )

                mail = outlook.CreateItem(0)
                mail.To = ""
                mail.CC = cc_text
                mail.BCC = bcc
                mail.Subject = subject
                mail.Body = config.body
                mail.Attachments.Add(str(attachment.resolve()))

                if config.auto_send:
                    mail.Send()
                else:
                    mail.Save()

                results.append(
                    MailItemResult(
                        sheet_name=sheet_name,
                        plant_folder=plant_folder,
                        category=category,
                        subject=subject,
                        attachment=attachment,
                        recipient_count=recipient_count,
                        sent=config.auto_send,
                    )
                )
                logger.info(
                    "  [%s] %s (BCC %d명, 첨부: %s)",
                    action_label,
                    subject,
                    recipient_count,
                    attachment.name,
                )
            except Exception as err:
                logger.error("  [실패] %s/%s: %s", sheet_name, category, err)
                results.append(
                    MailItemResult(
                        sheet_name=sheet_name,
                        plant_folder=plant_folder or sheet_name,
                        category=category,
                        subject=subject,
                        attachment=attachment,
                        recipient_count=0,
                        sent=False,
                        error=str(err),
                    )
                )

    report = MailReport(
        plan_dir=plan_dir,
        auto_send=config.auto_send,
        items=tuple(results),
    )
    logger.info(
        "Outlook 메일 작업 완료: 성공 %d건 / 실패 %d건 (%s)",
        len(report.succeeded),
        len(report.failed),
        action_label,
    )
    return report
