# -*- coding: utf-8 -*-
"""생산계획 2차 업체 공유 자동화 CLI 진입점."""

from __future__ import annotations

import argparse
from dataclasses import replace
from pathlib import Path

from schedule_core import (
    CONFIG_FILE_PATH,
    RECIPIENTS_FILE_PATH,
    RunMode,
    load_config,
    run_pipeline,
)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="생산계획 엑셀 분리 및 Outlook 업체 메일 자동 생성 도구"
    )
    parser.add_argument(
        "mode",
        nargs="?",
        choices=[m.value for m in RunMode],
        default=RunMode.ALL.value,
        help="실행 모드: all(전체, 기본값) / split(엑셀 분리만) / mail(메일 생성만)",
    )
    parser.add_argument(
        "--base-dir",
        type=Path,
        default=None,
        help="기준 폴더 경로 (미지정 시 저장 설정 또는 OneDrive 자동 탐색)",
    )
    parser.add_argument(
        "--source",
        type=Path,
        default=None,
        help="원본 엑셀 파일 경로 (미지정 시 base_dir/input/*.xlsx 자동 선택)",
    )
    parser.add_argument(
        "--plan-code",
        default=None,
        help="4자리 계획명 직접 지정 (예: 1104)",
    )
    parser.add_argument(
        "--cc",
        default=None,
        help="참조(CC) 이메일 주소 (세미콜론 구분)",
    )
    parser.add_argument(
        "--send",
        action="store_true",
        help="초안 저장 대신 Outlook으로 즉시 발송",
    )
    parser.add_argument(
        "--recipients",
        type=Path,
        default=RECIPIENTS_FILE_PATH,
        help="수신자 JSON 파일 경로 (기본: recipients.json)",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    config = load_config(CONFIG_FILE_PATH)

    if args.base_dir is not None:
        config = replace(config, base_dir=args.base_dir)
    if args.cc is not None:
        config = replace(config, cc=args.cc)
    if args.send:
        config = replace(config, auto_send=True)

    result = run_pipeline(
        config,
        mode=RunMode(args.mode),
        source_file=args.source,
        plan_code=args.plan_code,
        recipients_path=args.recipients,
    )
    return 1 if result.has_mail_errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
