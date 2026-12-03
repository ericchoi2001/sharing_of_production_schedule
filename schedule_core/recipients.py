# -*- coding: utf-8 -*-
"""2차 업체 수신자 목록 관리 및 이메일 주소 정규화 모듈."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from .config import RECIPIENTS_FILE_PATH, logger

RecipientKey = tuple[str, str]  # (sheet_name, category)


@dataclass(frozen=True)
class VendorRecipient:
    """개별 업체명과 수신 이메일 목록."""

    company: str
    emails: tuple[str, ...]

    @property
    def email_text(self) -> str:
        return "; ".join(self.emails)


def split_email_string(raw: str) -> tuple[str, ...]:
    """세미콜론/쉼표/줄바꿈으로 구분된 이메일 문자열을 정리해 튜플로 반환한다."""
    tokens = re.split(r"[;,\n]+", raw or "")
    cleaned: list[str] = []
    seen: set[str] = set()
    for token in tokens:
        addr = token.strip()
        key = addr.casefold()
        if addr and key not in seen:
            seen.add(key)
            cleaned.append(addr)
    return tuple(cleaned)


def normalize_addresses(vendors: Iterable[VendorRecipient]) -> str:
    """업체 목록의 이메일을 중복 제거(대소문자 무시)하여 세미콜론 문자열로 합친다."""
    addresses: list[str] = []
    seen: set[str] = set()
    for vendor in vendors:
        for addr in vendor.emails:
            cleaned = addr.strip()
            key = cleaned.casefold()
            if cleaned and key not in seen:
                seen.add(key)
                addresses.append(cleaned)
    return "; ".join(addresses)


def normalize_cc(raw_cc: str) -> str:
    """CC 문자열의 공백과 중복 주소를 정리한다."""
    return "; ".join(split_email_string(raw_cc))


def load_recipients(
    recipients_path: Path = RECIPIENTS_FILE_PATH,
) -> dict[RecipientKey, list[VendorRecipient]]:
    """recipients.json에서 (시트명, 카테고리) -> 업체 목록 매핑을 불러온다."""
    if not recipients_path.is_file():
        raise FileNotFoundError(
            f"수신자 설정 파일을 찾을 수 없습니다: {recipients_path}"
        )

    raw_data = json.loads(recipients_path.read_text(encoding="utf-8"))
    if not isinstance(raw_data, dict):
        raise ValueError("recipients.json 최상위 구조는 JSON 객체여야 합니다.")

    result: dict[RecipientKey, list[VendorRecipient]] = {}
    for sheet_name, categories in raw_data.items():
        if not isinstance(categories, dict):
            continue
        for category, items in categories.items():
            if not isinstance(items, list):
                continue
            vendors: list[VendorRecipient] = []
            for item in items:
                if not isinstance(item, dict):
                    continue
                company = str(item.get("company") or "").strip()
                raw_emails = item.get("emails", [])
                if isinstance(raw_emails, str):
                    emails = split_email_string(raw_emails)
                elif isinstance(raw_emails, list):
                    emails = split_email_string(";".join(str(x) for x in raw_emails))
                else:
                    emails = ()
                if company and emails:
                    vendors.append(VendorRecipient(company=company, emails=emails))
            if vendors:
                result[(str(sheet_name).strip(), str(category).strip().upper())] = vendors

    logger.debug("수신자 그룹 %d건 로드 완료 (%s)", len(result), recipients_path.name)
    return result


def save_recipients(
    recipients: dict[RecipientKey, list[VendorRecipient]],
    recipients_path: Path = RECIPIENTS_FILE_PATH,
) -> None:
    """수신자 매핑을 보기 좋게 정렬된 JSON 파일로 저장한다."""
    nested: dict[str, dict[str, list[dict[str, object]]]] = {}
    for (sheet_name, category) in sorted(recipients.keys()):
        vendors = recipients[(sheet_name, category)]
        if not vendors:
            continue
        nested.setdefault(sheet_name, {})[category] = [
            {"company": vendor.company, "emails": list(vendor.emails)}
            for vendor in vendors
        ]

    recipients_path.parent.mkdir(parents=True, exist_ok=True)
    recipients_path.write_text(
        json.dumps(nested, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
