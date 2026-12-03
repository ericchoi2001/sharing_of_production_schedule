from __future__ import annotations

import re
from pathlib import Path

import win32com.client

from mail_config import AUTO_SEND, BODY, OUTPUT_DIR, PLANT_MAP, SUBJECT_TEMPLATE
from recipients import RECIPIENTS

def latest_week_folder(output_dir: Path) -> Path:
    folders = [path for path in output_dir.iterdir()
               if path.is_dir() and re.fullmatch(r"\d{4}", path.name)]
    if not folders:
        raise FileNotFoundError(f"4자리 계획명 결과 폴더를 찾을 수 없습니다: {output_dir}")
    return max(folders, key=lambda path: path.stat().st_mtime)

def normalize_addresses(rows: list[tuple[str, str]]) -> str:
    addresses, seen = [], set()
    for _, raw in rows:
        for address in raw.split(";"):
            cleaned = address.strip()
            key = cleaned.casefold()
            if cleaned and key not in seen:
                seen.add(key)
                addresses.append(cleaned)
    return "; ".join(addresses)

def find_attachment(week_dir: Path, plant_folder: str, category: str) -> Path:
    category_dir = week_dir / plant_folder / category
    files = [path for path in category_dir.glob("*.xlsx") if not path.name.startswith("~$")]
    if len(files) != 1:
        raise RuntimeError(f"첨부파일은 정확히 1개여야 합니다: {category_dir} (현재 {len(files)}개)")
    return files[0]

def main() -> None:
    output_dir = Path(OUTPUT_DIR)
    week_dir = latest_week_folder(output_dir)
    outlook = win32com.client.Dispatch("Outlook.Application")
    created = 0
    errors: list[str] = []
    for (sheet_name, category), companies in RECIPIENTS.items():
        try:
            plant_folder = PLANT_MAP[sheet_name]
            attachment = find_attachment(week_dir, plant_folder, category)
            bcc = normalize_addresses(companies)
            if not bcc:
                raise ValueError("숨은 참조 수신자가 없습니다.")
            mail = outlook.CreateItem(0)
            mail.To = ""
            mail.CC = "jessi.jiang@ob.co.kr; hannah.kim@ob.co.kr"
            mail.BCC = bcc
            mail.Subject = SUBJECT_TEMPLATE.format(week=week_dir.name, plant=plant_folder, category=category)
            mail.Body = BODY
            mail.Attachments.Add(str(attachment.resolve()))
            mail.Send() if AUTO_SEND else mail.Save()
            created += 1
            print(f"{'발송' if AUTO_SEND else '초안 저장'}: {mail.Subject}")
        except Exception as exc:
            errors.append(f"{sheet_name}/{category}: {exc}")
    print(f"\n완료: {created}건 {'발송' if AUTO_SEND else '초안 생성'}")
    if errors:
        print("\n처리하지 못한 항목:")
        for error in errors:
            print(f"- {error}")
        raise SystemExit(1)

if __name__ == "__main__":
    main()
