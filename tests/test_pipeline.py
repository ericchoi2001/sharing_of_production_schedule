# -*- coding: utf-8 -*-
"""설정, 수신자, 엑셀 분리, Outlook 메일 파이프라인 통합 테스트."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from schedule_core import (
    DEFAULT_PLANTS,
    TARGET_WEEKS,
    AppConfig,
    RunMode,
    VendorRecipient,
    extract_plan_code,
    load_config,
    load_recipients,
    normalize_addresses,
    normalize_cc,
    run_pipeline,
    save_config,
    save_recipients,
    split_production_schedule,
    validate_config,
)


def _build_sample_schedule_xlsx(path: Path) -> Path:
    """실제 생산계획 엑셀 구조(4공장 x 4주 x 카테고리 + 제외행)를 모사한 테스트 워크북 생성."""
    wb = Workbook()
    wb.remove(wb.active)

    plant_rows = {
        "prod_ICH": [
            ("BTL 1", "M001", 10, "Cass 500ml", 100, 200),
            ("", "M002", 10, "Cass 330ml", 50, 80),
            ("CAN 1", "M003", 12, "Cass Can", 300, 400),
            ("PET 1", "M004", 6, "Cass PET", 70, 90),
            ("KEG.1", "M005", 1, "Cass Keg", 20, 30),
            ("반자동", "X001", 1, "Excluded Semi", 999, 999),
            ("수출", "X002", 1, "Excluded Export", 888, 888),
            ("Grand Total", "", "", "", 540, 800),
        ],
        "prod_GWJ": [
            ("BTL", "G001", 10, "GWJ BTL", 11, 22),
            ("CAN", "G002", 12, "GWJ CAN", 33, 44),
            ("PET", "G003", 6, "GWJ PET", 55, 66),
            ("KEG", "G004", 1, "GWJ KEG", 77, 88),
        ],
        "prod_CHJ": [
            ("BTL 2", "C001", 10, "CHJ BTL", 10, 20),
            ("CAN 2", "C002", 12, "CHJ CAN", 30, 40),
            ("KEG.2", "C003", 1, "CHJ KEG", 50, 60),
        ],
        "prod_JEJU": [
            ("BTL 1", "J001", 10, "JEJU BTL", 15, 25),
        ],
    }

    for plant in DEFAULT_PLANTS:
        ws = wb.create_sheet(title=plant.sheet_name)
        ws.views.sheetView[0].showGridLines = True
        rows = plant_rows[plant.sheet_name]

        for week_idx, week_name in enumerate(TARGET_WEEKS):
            start_col = 1 + week_idx * 7
            ws.cell(1, start_col, week_name).font = Font(bold=True)
            headers = [
                "Line",
                "New Code",
                "CF",
                "SKU",
                date(2026, 11, 4 + week_idx * 7),
                "Total",
            ]
            for offset, header in enumerate(headers):
                cell = ws.cell(2, start_col + offset, header)
                cell.fill = PatternFill("solid", fgColor="D9E1F2")

            for row_idx, (line, code, cf, sku, qty, total) in enumerate(rows, start=3):
                ws.cell(row_idx, start_col, line)
                ws.cell(row_idx, start_col + 1, code)
                ws.cell(row_idx, start_col + 2, cf)
                ws.cell(row_idx, start_col + 3, sku)
                ws.cell(row_idx, start_col + 4, qty + week_idx)
                ws.cell(row_idx, start_col + 5, total + week_idx)

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


class FakeAttachmentCollection:
    def __init__(self) -> None:
        self.paths: list[str] = []

    def Add(self, path: str) -> None:
        self.paths.append(path)


class FakeMailItem:
    def __init__(self) -> None:
        self.To = ""
        self.CC = ""
        self.BCC = ""
        self.Subject = ""
        self.Body = ""
        self.Attachments = FakeAttachmentCollection()
        self.saved = False
        self.sent = False

    def Save(self) -> None:
        self.saved = True

    def Send(self) -> None:
        self.sent = True


class FakeOutlookApp:
    def __init__(self) -> None:
        self.created_items: list[FakeMailItem] = []

    def CreateItem(self, item_type: int) -> FakeMailItem:
        assert item_type == 0
        item = FakeMailItem()
        self.created_items.append(item)
        return item


def test_config_roundtrip_and_validation(tmp_path: Path) -> None:
    cfg_path = tmp_path / "schedule_config.json"
    original = AppConfig(
        base_dir=tmp_path / "work",
        cc="a@ob.co.kr; b@ob.co.kr",
        subject_template="[OB] {week} {plant}_{category}",
        body="테스트 본문",
        auto_send=True,
    )
    save_config(original, cfg_path)
    loaded = load_config(cfg_path)

    assert loaded.base_dir == original.base_dir
    assert loaded.cc == original.cc
    assert loaded.subject_template == original.subject_template
    assert loaded.body == original.body
    assert loaded.auto_send is True
    assert loaded.sheet_to_folder["prod_ICH"] == "ICH_이천"
    assert loaded.folder_to_sheet["ICH_이천"] == "prod_ICH"

    bad_cfg = AppConfig(base_dir=tmp_path, subject_template="{unknown_key}")
    errs = validate_config(bad_cfg, run_split=False, run_mail=True, plan_code="1104")
    assert any("제목 템플릿" in e for e in errs)
    assert any("존재하지 않습니다" in e for e in errs)


def test_extract_plan_code() -> None:
    assert extract_plan_code(Path("DOI of Main SKU_1104_FCST.xlsx")) == "1104"
    assert extract_plan_code(Path("2026_schedule_1203.xlsx")) == "1203"
    with pytest.raises(ValueError):
        extract_plan_code(Path("schedule_without_code.xlsx"))


def test_recipients_roundtrip_and_normalization(tmp_path: Path) -> None:
    rec_path = tmp_path / "recipients.json"
    data = {
        ("prod_ICH", "BTL"): [
            VendorRecipient("업체A", ("a@test.com", "B@test.com")),
            VendorRecipient("업체B", ("b@test.com", "c@test.com")),
        ]
    }
    save_recipients(data, rec_path)
    loaded = load_recipients(rec_path)

    assert list(loaded.keys()) == [("prod_ICH", "BTL")]
    assert normalize_addresses(loaded[("prod_ICH", "BTL")]) == "a@test.com; B@test.com; c@test.com"
    assert normalize_cc("one@ob.co.kr; ONE@ob.co.kr, two@ob.co.kr") == "one@ob.co.kr; two@ob.co.kr"


def test_split_excludes_semi_export_grand_and_preserves_keg_dot(tmp_path: Path) -> None:
    base_dir = tmp_path / "base"
    source = _build_sample_schedule_xlsx(base_dir / "input" / "DOI of Main SKU_1104_FCST.xlsx")
    cfg = AppConfig(base_dir=base_dir)

    report = split_production_schedule(cfg, source_file=source)
    assert report.plan_code == "1104"
    assert len(report.files) == 12  # ICH(4) + GWJ(4) + CHJ(3) + JEJU(1)

    ich_btl = base_dir / "output" / "1104" / "ICH_이천" / "BTL" / "ICH_이천_BTL_1104.xlsx"
    ich_keg = base_dir / "output" / "1104" / "ICH_이천" / "KEG" / "ICH_이천_KEG_1104.xlsx"
    assert ich_btl.is_file()
    assert ich_keg.is_file()

    wb = load_workbook(ich_btl)
    ws = wb.active
    assert ws.title == "BTL"
    assert ws.freeze_panes == "A3"
    all_values = [cell.value for row in ws.iter_rows() for cell in row if cell.value is not None]
    assert "Cass 500ml" in all_values
    assert "Cass 330ml" in all_values
    assert "Excluded Semi" not in all_values
    assert "Excluded Export" not in all_values
    assert "Grand Total" not in all_values
    for week in TARGET_WEEKS:
        assert week in all_values
    wb.close()


def test_full_pipeline_draft_and_send(tmp_path: Path) -> None:
    base_dir = tmp_path / "base"
    source = _build_sample_schedule_xlsx(base_dir / "input" / "Plan_1203.xlsx")
    real_recipients = Path(__file__).resolve().parent.parent / "recipients.json"

    fake_outlook_draft = FakeOutlookApp()
    cfg_draft = AppConfig(base_dir=base_dir, auto_send=False)
    res_draft = run_pipeline(
        cfg_draft,
        mode=RunMode.ALL,
        source_file=source,
        recipients_path=real_recipients,
        outlook_factory=lambda: fake_outlook_draft,
    )

    assert res_draft.plan_code == "1203"
    assert not res_draft.has_mail_errors
    assert res_draft.mail_report is not None
    assert len(res_draft.mail_report.succeeded) == 12
    assert len(fake_outlook_draft.created_items) == 12
    assert all(m.saved and not m.sent for m in fake_outlook_draft.created_items)
    assert all(m.To == "" for m in fake_outlook_draft.created_items)
    assert all("jessi.jiang@ob.co.kr" in m.CC for m in fake_outlook_draft.created_items)
    assert all(len(m.Attachments.paths) == 1 for m in fake_outlook_draft.created_items)

    # MAIL_ONLY + auto_send=True 검증
    fake_outlook_send = FakeOutlookApp()
    cfg_send = AppConfig(base_dir=base_dir, auto_send=True)
    res_send = run_pipeline(
        cfg_send,
        mode=RunMode.MAIL_ONLY,
        plan_code="1203",
        recipients_path=real_recipients,
        outlook_factory=lambda: fake_outlook_send,
    )
    assert not res_send.has_mail_errors
    assert len(fake_outlook_send.created_items) == 12
    assert all(m.sent and not m.saved for m in fake_outlook_send.created_items)
