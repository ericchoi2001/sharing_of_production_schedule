# -*- coding: utf-8 -*-
"""생산계획 2차 업체 공유 자동화 GUI 런처 (.pyw 더블클릭 / 바탕화면 바로가기 실행용)."""

from __future__ import annotations

import logging
import os
import queue
import sys
import threading
import tkinter as tk
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

# .pyw 더블클릭 실행 시 작업 디렉터리와 무관하게 같은 폴더의 패키지를 찾도록 보장
SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from schedule_core import (  # noqa: E402
    CONFIG_FILE_PATH,
    DEFAULT_BODY,
    DEFAULT_PLANTS,
    DEFAULT_SUBJECT_TEMPLATE,
    HAS_PYWIN32,
    LINE_CATEGORIES,
    RECIPIENTS_FILE_PATH,
    AppConfig,
    PipelineResult,
    RecipientKey,
    RunMode,
    VendorRecipient,
    extract_plan_code,
    list_input_excel_files,
    list_plan_folders,
    load_config,
    load_recipients,
    logger,
    run_pipeline,
    save_config,
    save_recipients,
    split_email_string,
    validate_config,
)


class QueueLogHandler(logging.Handler):
    """백그라운드 스레드의 로그를 UI 스레드 큐로 안전하게 전달한다."""

    def __init__(self, log_queue: queue.Queue[str]) -> None:
        super().__init__()
        self._queue = log_queue
        self.setFormatter(
            logging.Formatter("[%(asctime)s] %(levelname)s - %(message)s", "%H:%M:%S")
        )

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._queue.put_nowait(self.format(record))
        except Exception:
            pass


def _find_pythonw_executable() -> Path:
    exe = Path(sys.executable)
    if exe.name.lower() == "python.exe":
        candidate = exe.with_name("pythonw.exe")
        if candidate.is_file():
            return candidate
    return exe


def create_desktop_shortcut() -> Path:
    """cmd/배치파일을 거치지 않고 pythonw.exe로 바로 실행되는 바탕화면 바로가기(.lnk)를 생성한다."""
    if not HAS_PYWIN32:
        raise RuntimeError("바로가기 생성에는 pywin32가 필요합니다. (pip install pywin32)")

    import win32com.client

    shell = win32com.client.Dispatch("WScript.Shell")
    desktop = Path(shell.SpecialFolders("Desktop"))
    shortcut_path = desktop / "생산계획 2차 업체 공유 자동화.lnk"

    target_script = SCRIPT_DIR / "schedule_gui.pyw"
    pythonw = _find_pythonw_executable()

    shortcut = shell.CreateShortCut(str(shortcut_path))
    shortcut.Targetpath = str(pythonw)
    shortcut.Arguments = f'"{target_script}"'
    shortcut.WorkingDirectory = str(SCRIPT_DIR)
    shortcut.Description = "생산계획 엑셀 분리 및 Outlook 메일 자동 생성"
    shortcut.save()
    return shortcut_path


class MailTemplateDialog(tk.Toplevel):
    """메일 제목 템플릿 및 본문을 간편하게 편집하는 모달 창."""

    def __init__(
        self,
        parent: tk.Tk,
        subject_template: str,
        body: str,
        on_apply,
    ) -> None:
        super().__init__(parent)
        self.title("메일 문구 설정")
        self.geometry("560x420")
        self.minsize(480, 360)
        self.transient(parent)
        self.grab_set()

        self._on_apply = on_apply
        self.var_subject = tk.StringVar(value=subject_template)

        outer = ttk.Frame(self, padding=12)
        outer.pack(fill=tk.BOTH, expand=True)

        ttk.Label(outer, text="메일 제목 템플릿").pack(anchor=tk.W)
        ttk.Entry(outer, textvariable=self.var_subject).pack(
            fill=tk.X, pady=(4, 2)
        )
        ttk.Label(
            outer,
            text="사용 가능 변수: {week} (계획명), {plant} (공장명), {category} (라인 카테고리)",
            foreground="#555555",
        ).pack(anchor=tk.W, pady=(0, 10))

        ttk.Label(outer, text="메일 본문").pack(anchor=tk.W)
        self.txt_body = scrolledtext.ScrolledText(
            outer, wrap=tk.WORD, font=("Malgun Gothic", 10), height=11
        )
        self.txt_body.pack(fill=tk.BOTH, expand=True, pady=(4, 10))
        self.txt_body.insert("1.0", body)

        btns = ttk.Frame(outer)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="기본값 복원", command=self._reset_default).pack(
            side=tk.LEFT
        )
        ttk.Button(btns, text="취소", width=10, command=self.destroy).pack(
            side=tk.RIGHT
        )
        ttk.Button(btns, text="적용", width=10, command=self._apply).pack(
            side=tk.RIGHT, padx=(0, 6)
        )

    def _reset_default(self) -> None:
        self.var_subject.set(DEFAULT_SUBJECT_TEMPLATE)
        self.txt_body.delete("1.0", tk.END)
        self.txt_body.insert("1.0", DEFAULT_BODY)

    def _apply(self) -> None:
        subject = self.var_subject.get().strip()
        body = self.txt_body.get("1.0", "end-1c")
        try:
            subject.format(week="0000", plant="ICH_이천", category="BTL")
        except (KeyError, ValueError) as err:
            messagebox.showerror(
                "제목 형식 오류",
                f"제목 템플릿이 올바르지 않습니다 ({err}).\n"
                "사용 가능 변수: {week}, {plant}, {category}",
                parent=self,
            )
            return
        if not subject:
            messagebox.showerror("입력 확인", "메일 제목 템플릿을 입력해 주세요.", parent=self)
            return
        self._on_apply(subject, body)
        self.destroy()


class RecipientsDialog(tk.Toplevel):
    """recipients.json을 코드 수정 없이 테이블로 조회·추가·수정·삭제하는 모달 창."""

    def __init__(
        self,
        parent: tk.Tk,
        recipients_path: Path,
        on_saved,
    ) -> None:
        super().__init__(parent)
        self.title("수신자 관리 (recipients.json)")
        self.geometry("760x500")
        self.minsize(660, 420)
        self.transient(parent)
        self.grab_set()

        self._recipients_path = recipients_path
        self._on_saved = on_saved
        self._sheet_names = [plant.sheet_name for plant in DEFAULT_PLANTS]
        self._plant_labels = {
            plant.sheet_name: f"{plant.folder_name} ({plant.sheet_name})"
            for plant in DEFAULT_PLANTS
        }
        self._rows: list[tuple[str, str, str, str]] = []  # (sheet, category, company, emails)
        self._load_rows()

        self._build_ui()
        self._refresh_tree()

    def _load_rows(self) -> None:
        self._rows.clear()
        if not self._recipients_path.is_file():
            return
        data = load_recipients(self._recipients_path)
        for (sheet_name, category) in sorted(data.keys()):
            for vendor in data[(sheet_name, category)]:
                self._rows.append((sheet_name, category, vendor.company, vendor.email_text))

    def _build_ui(self) -> None:
        outer = ttk.Frame(self, padding=12)
        outer.pack(fill=tk.BOTH, expand=True)

        # 상단 필터
        top = ttk.Frame(outer)
        top.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(top, text="공장 필터:").pack(side=tk.LEFT)
        self.var_filter = tk.StringVar(value="전체")
        filter_values = ["전체"] + self._sheet_names
        cb_filter = ttk.Combobox(
            top,
            textvariable=self.var_filter,
            values=filter_values,
            state="readonly",
            width=14,
        )
        cb_filter.pack(side=tk.LEFT, padx=(6, 12))
        cb_filter.bind("<<ComboboxSelected>>", lambda *_: self._refresh_tree())

        self.var_count = tk.StringVar(value="")
        ttk.Label(top, textvariable=self.var_count, foreground="#1f4e79").pack(
            side=tk.LEFT
        )

        # 테이블
        table_frame = ttk.Frame(outer)
        table_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        columns = ("sheet", "category", "company", "emails")
        self.tree = ttk.Treeview(
            table_frame, columns=columns, show="headings", selectmode="browse"
        )
        self.tree.heading("sheet", text="공장 시트")
        self.tree.heading("category", text="카테고리")
        self.tree.heading("company", text="업체명")
        self.tree.heading("emails", text="수신 이메일 (BCC, 세미콜론 구분)")
        self.tree.column("sheet", width=105, anchor=tk.CENTER)
        self.tree.column("category", width=75, anchor=tk.CENTER)
        self.tree.column("company", width=120, anchor=tk.W)
        self.tree.column("emails", width=400, anchor=tk.W)

        yscroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=yscroll.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        yscroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        # 입력/편집 영역
        edit_frame = ttk.LabelFrame(outer, text="항목 추가 / 수정", padding=8)
        edit_frame.pack(fill=tk.X, pady=(0, 10))
        edit_frame.columnconfigure(3, weight=1)

        self.var_sheet = tk.StringVar(value=self._sheet_names[0])
        self.var_category = tk.StringVar(value=LINE_CATEGORIES[0])
        self.var_company = tk.StringVar(value="")
        self.var_emails = tk.StringVar(value="")

        ttk.Label(edit_frame, text="공장").grid(row=0, column=0, sticky=tk.W, padx=(0, 6))
        ttk.Combobox(
            edit_frame,
            textvariable=self.var_sheet,
            values=self._sheet_names,
            state="readonly",
            width=12,
        ).grid(row=0, column=1, sticky=tk.W, padx=(0, 12))

        ttk.Label(edit_frame, text="카테고리").grid(row=0, column=2, sticky=tk.W, padx=(0, 6))
        ttk.Combobox(
            edit_frame,
            textvariable=self.var_category,
            values=list(LINE_CATEGORIES),
            state="readonly",
            width=8,
        ).grid(row=0, column=3, sticky=tk.W)

        ttk.Label(edit_frame, text="업체명").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 6), pady=(6, 0)
        )
        ttk.Entry(edit_frame, textvariable=self.var_company, width=16).grid(
            row=1, column=1, sticky=tk.EW, padx=(0, 12), pady=(6, 0)
        )

        ttk.Label(edit_frame, text="이메일").grid(
            row=1, column=2, sticky=tk.W, padx=(0, 6), pady=(6, 0)
        )
        ttk.Entry(edit_frame, textvariable=self.var_emails).grid(
            row=1, column=3, sticky=tk.EW, pady=(6, 0)
        )

        edit_btns = ttk.Frame(edit_frame)
        edit_btns.grid(row=2, column=0, columnspan=4, sticky=tk.EW, pady=(8, 0))
        ttk.Button(edit_btns, text="추가", width=9, command=self._add_row).pack(side=tk.LEFT)
        ttk.Button(edit_btns, text="선택 수정", width=10, command=self._update_row).pack(
            side=tk.LEFT, padx=(6, 0)
        )
        ttk.Button(edit_btns, text="선택 삭제", width=10, command=self._delete_row).pack(
            side=tk.LEFT, padx=(6, 0)
        )

        # 하단 저장/닫기
        bottom = ttk.Frame(outer)
        bottom.pack(fill=tk.X)
        ttk.Button(bottom, text="닫기", width=10, command=self.destroy).pack(side=tk.RIGHT)
        ttk.Button(bottom, text="저장", width=12, command=self._save).pack(
            side=tk.RIGHT, padx=(0, 6)
        )

    def _refresh_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        flt = self.var_filter.get()
        shown = 0
        for idx, (sheet, cat, company, emails) in enumerate(self._rows):
            if flt != "전체" and sheet != flt:
                continue
            self.tree.insert("", tk.END, iid=str(idx), values=(sheet, cat, company, emails))
            shown += 1
        groups = {(sheet, cat) for sheet, cat, _, _ in self._rows}
        self.var_count.set(f"표시 {shown}건 / 전체 {len(self._rows)}개 업체 ({len(groups)}개 메일 그룹)")

    def _on_select(self, _event=None) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        sheet, cat, company, emails = self._rows[idx]
        self.var_sheet.set(sheet)
        self.var_category.set(cat)
        self.var_company.set(company)
        self.var_emails.set(emails)

    def _read_form(self) -> tuple[str, str, str, str] | None:
        sheet = self.var_sheet.get().strip()
        cat = self.var_category.get().strip().upper()
        company = self.var_company.get().strip()
        emails = split_email_string(self.var_emails.get())
        if not company:
            messagebox.showwarning("입력 확인", "업체명을 입력해 주세요.", parent=self)
            return None
        if not emails:
            messagebox.showwarning("입력 확인", "이메일 주소를 1개 이상 입력해 주세요.", parent=self)
            return None
        return sheet, cat, company, "; ".join(emails)

    def _add_row(self) -> None:
        item = self._read_form()
        if item is None:
            return
        self._rows.append(item)
        self._rows.sort(key=lambda r: (r[0], r[1], r[2]))
        self._refresh_tree()

    def _update_row(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("선택 필요", "수정할 행을 먼저 선택해 주세요.", parent=self)
            return
        item = self._read_form()
        if item is None:
            return
        self._rows[int(sel[0])] = item
        self._rows.sort(key=lambda r: (r[0], r[1], r[2]))
        self._refresh_tree()

    def _delete_row(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("선택 필요", "삭제할 행을 먼저 선택해 주세요.", parent=self)
            return
        del self._rows[int(sel[0])]
        self._refresh_tree()

    def _save(self) -> None:
        grouped: dict[RecipientKey, list[VendorRecipient]] = {}
        for sheet, cat, company, emails in self._rows:
            grouped.setdefault((sheet, cat), []).append(
                VendorRecipient(company=company, emails=split_email_string(emails))
            )
        save_recipients(grouped, self._recipients_path)
        self._on_saved(len(grouped))
        messagebox.showinfo(
            "저장 완료",
            f"수신자 목록이 저장되었습니다. ({len(grouped)}개 그룹 / {len(self._rows)}개 업체)",
            parent=self,
        )
        self.destroy()


class ProductionScheduleApp:
    """생산계획 분리 및 Outlook 메일 생성 메인 GUI."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("생산계획 2차 업체 공유 자동화")
        self.root.geometry("780x690")
        self.root.minsize(700, 610)

        self._running = False
        self._last_output_dir: Path | None = None
        self._log_queue: queue.Queue[str] = queue.Queue()
        self._queue_handler = QueueLogHandler(self._log_queue)
        logger.addHandler(self._queue_handler)

        cfg = load_config(CONFIG_FILE_PATH)
        self._subject_template = cfg.subject_template
        self._body = cfg.body
        self._recipient_group_count = self._count_recipient_groups()

        self.var_mode = tk.StringVar(value=RunMode.ALL.value)
        self.var_base_dir = tk.StringVar(value=str(cfg.base_dir))
        self.var_source_file = tk.StringVar(value="")
        self.var_plan_code = tk.StringVar(value="")
        self.var_cc = tk.StringVar(value=cfg.cc)
        self.var_auto_send = tk.BooleanVar(value=cfg.auto_send)
        self.var_preview = tk.StringVar(value="")

        self._build_ui()
        self._auto_detect_source(silent=True)
        self._refresh_plan_choices()
        self._bind_updates()
        self._sync_mode_widgets()
        self._update_preview()
        self._poll_log_queue()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        if not HAS_PYWIN32:
            self._append_log(
                "[주의] pywin32 패키지가 설치되어 있지 않습니다. "
                "Outlook 메일 생성 및 바로가기 생성을 위해 'pip install pywin32'를 실행하세요."
            )

    def _count_recipient_groups(self) -> int:
        try:
            return len(load_recipients(RECIPIENTS_FILE_PATH))
        except Exception:
            return 0

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill=tk.BOTH, expand=True)

        # 1) 작업 설정
        job_frame = ttk.LabelFrame(outer, text="작업 설정", padding=10)
        job_frame.pack(fill=tk.X, pady=(0, 10))
        job_frame.columnconfigure(1, weight=1)

        ttk.Label(job_frame, text="실행 모드").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        mode_box = ttk.Frame(job_frame)
        mode_box.grid(row=0, column=1, columnspan=2, sticky=tk.W, pady=4)
        ttk.Radiobutton(
            mode_box,
            text="전체 실행 (엑셀 분리 + 메일 생성)",
            variable=self.var_mode,
            value=RunMode.ALL.value,
            command=self._sync_mode_widgets,
        ).pack(side=tk.LEFT)
        ttk.Radiobutton(
            mode_box,
            text="엑셀 분리만",
            variable=self.var_mode,
            value=RunMode.SPLIT_ONLY.value,
            command=self._sync_mode_widgets,
        ).pack(side=tk.LEFT, padx=(14, 0))
        ttk.Radiobutton(
            mode_box,
            text="메일 생성만",
            variable=self.var_mode,
            value=RunMode.MAIL_ONLY.value,
            command=self._sync_mode_widgets,
        ).pack(side=tk.LEFT, padx=(14, 0))

        ttk.Label(job_frame, text="원본 엑셀").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        self.ent_source = ttk.Entry(job_frame, textvariable=self.var_source_file)
        self.ent_source.grid(row=1, column=1, sticky=tk.EW, pady=4)

        src_btns = ttk.Frame(job_frame)
        src_btns.grid(row=1, column=2, sticky=tk.E, padx=(6, 0), pady=4)
        self.btn_detect = ttk.Button(
            src_btns, text="자동 감지", width=9, command=self._auto_detect_source
        )
        self.btn_detect.pack(side=tk.LEFT)
        self.btn_browse_src = ttk.Button(
            src_btns, text="찾아보기", width=9, command=self._browse_source_file
        )
        self.btn_browse_src.pack(side=tk.LEFT, padx=(4, 0))

        ttk.Label(job_frame, text="계획명 (4자리)").grid(
            row=2, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        plan_box = ttk.Frame(job_frame)
        plan_box.grid(row=2, column=1, columnspan=2, sticky=tk.W, pady=4)
        self.cmb_plan = ttk.Combobox(
            plan_box, textvariable=self.var_plan_code, width=12
        )
        self.cmb_plan.pack(side=tk.LEFT)
        ttk.Label(
            plan_box,
            text="  (비워 두면 파일명/최신 폴더에서 자동 인식)",
            foreground="#555555",
        ).pack(side=tk.LEFT)

        # 2) 폴더 및 메일 설정
        env_frame = ttk.LabelFrame(outer, text="저장 폴더 및 Outlook 메일 설정", padding=10)
        env_frame.pack(fill=tk.X, pady=(0, 10))
        env_frame.columnconfigure(1, weight=1)

        ttk.Label(env_frame, text="기준 폴더").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        ttk.Entry(env_frame, textvariable=self.var_base_dir).grid(
            row=0, column=1, sticky=tk.EW, pady=4
        )
        dir_btns = ttk.Frame(env_frame)
        dir_btns.grid(row=0, column=2, sticky=tk.E, padx=(6, 0), pady=4)
        ttk.Button(
            dir_btns, text="찾아보기", width=9, command=self._browse_base_dir
        ).pack(side=tk.LEFT)
        ttk.Button(
            dir_btns, text="폴더 열기", width=9, command=self._open_base_dir
        ).pack(side=tk.LEFT, padx=(4, 0))

        ttk.Label(env_frame, text="참조 (CC)").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        ttk.Entry(env_frame, textvariable=self.var_cc).grid(
            row=1, column=1, columnspan=2, sticky=tk.EW, pady=4
        )

        ttk.Label(env_frame, text="발송 방식").grid(
            row=2, column=0, sticky=tk.W, padx=(0, 8), pady=4
        )
        mail_row = ttk.Frame(env_frame)
        mail_row.grid(row=2, column=1, columnspan=2, sticky=tk.EW, pady=4)

        ttk.Radiobutton(
            mail_row,
            text="임시보관함 초안 저장 (권장)",
            variable=self.var_auto_send,
            value=False,
        ).pack(side=tk.LEFT)
        ttk.Radiobutton(
            mail_row,
            text="즉시 발송",
            variable=self.var_auto_send,
            value=True,
        ).pack(side=tk.LEFT, padx=(12, 0))

        self.btn_recipients = ttk.Button(
            mail_row,
            text=self._recipients_button_label(),
            command=self._open_recipients_dialog,
        )
        self.btn_recipients.pack(side=tk.RIGHT)
        self.btn_template = ttk.Button(
            mail_row, text="메일 문구 편집", command=self._open_template_dialog
        )
        self.btn_template.pack(side=tk.RIGHT, padx=(0, 6))

        # 3) 실행 상태 미리보기
        preview_frame = ttk.Frame(outer)
        preview_frame.pack(fill=tk.X, pady=(0, 10))
        self.lbl_preview = ttk.Label(
            preview_frame, textvariable=self.var_preview, foreground="#1f4e79"
        )
        self.lbl_preview.pack(anchor=tk.W)

        # 4) 실행 버튼 영역
        action_frame = ttk.Frame(outer)
        action_frame.pack(fill=tk.X, pady=(0, 10))

        self.btn_run = ttk.Button(
            action_frame, text="실행 시작", width=14, command=self._on_run
        )
        self.btn_run.pack(side=tk.LEFT)

        self.btn_save = ttk.Button(
            action_frame, text="설정 저장", width=11, command=self._on_save_config
        )
        self.btn_save.pack(side=tk.LEFT, padx=(6, 0))

        self.btn_open_result = ttk.Button(
            action_frame,
            text="결과 폴더 열기",
            width=13,
            command=self._open_result_dir,
            state=tk.DISABLED,
        )
        self.btn_open_result.pack(side=tk.LEFT, padx=(6, 0))

        self.btn_shortcut = ttk.Button(
            action_frame,
            text="바탕화면 바로가기 생성",
            command=self._on_create_shortcut,
        )
        self.btn_shortcut.pack(side=tk.RIGHT)

        self.progress = ttk.Progressbar(outer, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(0, 10))

        # 5) 실시간 로그 창
        log_frame = ttk.LabelFrame(outer, text="진행 로그", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.txt_log = scrolledtext.ScrolledText(
            log_frame,
            state=tk.DISABLED,
            wrap=tk.WORD,
            font=("Consolas", 9),
            height=13,
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True)

    def _recipients_button_label(self) -> str:
        return f"수신자 관리 ({self._recipient_group_count}그룹)"

    def _bind_updates(self) -> None:
        for var in (
            self.var_mode,
            self.var_base_dir,
            self.var_source_file,
            self.var_plan_code,
            self.var_auto_send,
        ):
            var.trace_add("write", lambda *_: self._update_preview())

    def _build_config_from_ui(self) -> AppConfig:
        return AppConfig(
            base_dir=Path(self.var_base_dir.get().strip()),
            cc=self.var_cc.get().strip(),
            subject_template=self._subject_template,
            body=self._body,
            auto_send=bool(self.var_auto_send.get()),
        )

    def _current_mode(self) -> RunMode:
        return RunMode(self.var_mode.get())

    def _sync_mode_widgets(self) -> None:
        mode = self._current_mode()
        needs_source = mode in (RunMode.ALL, RunMode.SPLIT_ONLY)
        src_state = tk.NORMAL if (needs_source and not self._running) else tk.DISABLED
        self.ent_source.config(state=src_state)
        self.btn_detect.config(state=src_state)
        self.btn_browse_src.config(state=src_state)
        self._refresh_plan_choices()
        self._update_preview()

    def _refresh_plan_choices(self) -> None:
        cfg = self._build_config_from_ui()
        folders = list_plan_folders(cfg.output_dir)
        codes = [f.name for f in folders]
        self.cmb_plan["values"] = codes
        if self._current_mode() == RunMode.MAIL_ONLY and not self.var_plan_code.get().strip() and codes:
            self.var_plan_code.set(codes[0])

    def _auto_detect_source(self, silent: bool = False) -> None:
        cfg = self._build_config_from_ui()
        files = list_input_excel_files(cfg.input_dir)
        if not files:
            if not silent:
                messagebox.showinfo(
                    "자동 감지",
                    f"input 폴더에 원본 엑셀 파일(.xlsx)이 없습니다:\n{cfg.input_dir}",
                )
            return

        selected = files[0]
        self.var_source_file.set(str(selected))
        try:
            self.var_plan_code.set(extract_plan_code(selected))
        except ValueError:
            pass

        if not silent:
            if len(files) > 1:
                self._append_log(
                    f"[안내] input 폴더에 xlsx 파일이 {len(files)}개 있어 가장 최근 파일을 선택했습니다: {selected.name}"
                )
            else:
                self._append_log(f"원본 엑셀 자동 감지: {selected.name}")

    def _update_preview(self) -> None:
        cfg = self._build_config_from_ui()
        mode = self._current_mode()
        plan_code = self.var_plan_code.get().strip()
        src_text = self.var_source_file.get().strip()
        src_path = Path(src_text) if src_text else None

        if mode in (RunMode.ALL, RunMode.SPLIT_ONLY) and src_path and not plan_code:
            try:
                plan_code = extract_plan_code(src_path)
            except ValueError:
                plan_code = "미인식"

        if mode == RunMode.MAIL_ONLY and not plan_code:
            folders = list_plan_folders(cfg.output_dir)
            plan_code = folders[0].name if folders else "없음"

        parts: list[str] = [f"계획명: {plan_code or '자동'}"]
        if mode in (RunMode.ALL, RunMode.SPLIT_ONLY):
            if src_path and src_path.is_file():
                parts.append(f"원본: {src_path.name}")
            else:
                parts.append("원본: 선택 필요")
        if mode in (RunMode.ALL, RunMode.MAIL_ONLY):
            send_label = "즉시 발송" if cfg.auto_send else "임시보관함 초안"
            parts.append(f"메일: {self._recipient_group_count}그룹 ({send_label})")

        self.var_preview.set("  |  ".join(parts))

        target_dir = (
            cfg.output_dir / plan_code
            if plan_code and plan_code.isdigit() and len(plan_code) == 4
            else self._last_output_dir
        )
        if target_dir and target_dir.is_dir():
            self._last_output_dir = target_dir
            if not self._running:
                self.btn_open_result.config(state=tk.NORMAL)
        elif not self._running:
            self.btn_open_result.config(state=tk.DISABLED)

    def _browse_source_file(self) -> None:
        cfg = self._build_config_from_ui()
        initial = cfg.input_dir if cfg.input_dir.is_dir() else cfg.base_dir
        selected = filedialog.askopenfilename(
            title="원본 생산계획 엑셀 파일 선택",
            initialdir=str(initial) if initial.exists() else str(Path.home()),
            filetypes=[("Excel 파일", "*.xlsx")],
        )
        if selected:
            path = Path(selected)
            self.var_source_file.set(str(path))
            try:
                self.var_plan_code.set(extract_plan_code(path))
            except ValueError:
                self.var_plan_code.set("")

    def _browse_base_dir(self) -> None:
        initial = self.var_base_dir.get().strip()
        selected = filedialog.askdirectory(
            title="기준 폴더 선택 (하위에 input / output 생성)",
            initialdir=initial if Path(initial).exists() else str(Path.home()),
        )
        if selected:
            self.var_base_dir.set(selected)
            self._auto_detect_source(silent=True)
            self._refresh_plan_choices()

    def _open_base_dir(self) -> None:
        folder = Path(self.var_base_dir.get().strip())
        if not folder.exists():
            messagebox.showwarning("폴더 없음", f"폴더가 아직 존재하지 않습니다:\n{folder}")
            return
        os.startfile(str(folder))

    def _open_result_dir(self) -> None:
        target = self._last_output_dir
        if not target or not target.is_dir():
            messagebox.showwarning("폴더 없음", "열 수 있는 결과 폴더가 아직 없습니다.")
            return
        os.startfile(str(target))

    def _open_template_dialog(self) -> None:
        MailTemplateDialog(
            self.root,
            self._subject_template,
            self._body,
            on_apply=self._on_template_applied,
        )

    def _on_template_applied(self, subject: str, body: str) -> None:
        self._subject_template = subject
        self._body = body
        save_config(self._build_config_from_ui(), CONFIG_FILE_PATH)
        self._append_log("메일 제목/본문 템플릿이 적용 및 저장되었습니다.")

    def _open_recipients_dialog(self) -> None:
        RecipientsDialog(
            self.root,
            RECIPIENTS_FILE_PATH,
            on_saved=self._on_recipients_saved,
        )

    def _on_recipients_saved(self, group_count: int) -> None:
        self._recipient_group_count = group_count
        self.btn_recipients.config(text=self._recipients_button_label())
        self._update_preview()
        self._append_log(f"수신자 목록 저장 완료: 총 {group_count}개 메일 그룹")

    def _on_save_config(self) -> None:
        cfg = self._build_config_from_ui()
        save_config(cfg, CONFIG_FILE_PATH)
        self._append_log(f"설정 저장 완료: {CONFIG_FILE_PATH}")
        messagebox.showinfo("저장 완료", "현재 설정이 저장되었습니다.")

    def _on_create_shortcut(self) -> None:
        try:
            shortcut_path = create_desktop_shortcut()
            self._append_log(f"바탕화면 바로가기 생성 완료: {shortcut_path}")
            messagebox.showinfo(
                "바로가기 생성 완료",
                "바탕화면에 바로가기를 생성했습니다.\n"
                "배치파일(.bat) 없이 아이콘 더블클릭으로 실행할 수 있습니다.\n\n"
                f"{shortcut_path}",
            )
        except Exception as err:
            messagebox.showerror("바로가기 생성 실패", str(err))

    def _on_run(self) -> None:
        if self._running:
            return

        cfg = self._build_config_from_ui()
        mode = self._current_mode()
        run_split = mode in (RunMode.ALL, RunMode.SPLIT_ONLY)
        run_mail = mode in (RunMode.ALL, RunMode.MAIL_ONLY)
        src_text = self.var_source_file.get().strip()
        source_file = Path(src_text) if src_text else None
        plan_code = self.var_plan_code.get().strip()

        errors = validate_config(
            cfg,
            run_split=run_split,
            run_mail=run_mail,
            source_file=source_file,
            plan_code=plan_code,
        )
        if run_mail and not HAS_PYWIN32:
            errors.append("Outlook 연동을 위해 pywin32 설치가 필요합니다. (pip install pywin32)")
        if errors:
            messagebox.showerror("입력/환경 확인 필요", "\n".join(errors))
            return

        if run_mail and cfg.auto_send:
            confirm = messagebox.askyesno(
                "즉시 발송 확인",
                f"총 {self._recipient_group_count}개 업체 그룹으로 메일이 즉시 발송됩니다.\n"
                "임시보관함 검토 없이 바로 발송하시겠습니까?",
                icon=messagebox.WARNING,
            )
            if not confirm:
                return

        save_config(cfg, CONFIG_FILE_PATH)
        self._set_running(True)
        self._append_log("-" * 58)

        worker = threading.Thread(
            target=self._run_worker,
            args=(cfg, mode, source_file, plan_code),
            daemon=True,
        )
        worker.start()

    def _run_worker(
        self,
        cfg: AppConfig,
        mode: RunMode,
        source_file: Path | None,
        plan_code: str,
    ) -> None:
        try:
            result = run_pipeline(
                cfg,
                mode=mode,
                source_file=source_file,
                plan_code=plan_code or None,
                recipients_path=RECIPIENTS_FILE_PATH,
            )
            self.root.after(0, lambda: self._on_run_success(result))
        except Exception as err:
            logger.error("작업 실패: %s\n%s", err, traceback.format_exc())
            err_msg = str(err)
            self.root.after(0, lambda: self._on_run_error(err_msg))

    def _on_run_success(self, result: PipelineResult) -> None:
        self._last_output_dir = result.output_dir
        self._set_running(False)
        self._refresh_plan_choices()
        self._update_preview()

        lines: list[str] = [f"계획명: {result.plan_code}", f"결과 폴더: {result.output_dir}"]
        if result.split_report is not None:
            lines.append(f"엑셀 분리: {len(result.split_report.files)}개 파일 저장")
        if result.mail_report is not None:
            action = "발송" if result.mail_report.auto_send else "초안 생성"
            lines.append(
                f"Outlook 메일: 성공 {len(result.mail_report.succeeded)}건 / "
                f"실패 {len(result.mail_report.failed)}건 ({action})"
            )

        summary = "\n".join(lines)
        if result.has_mail_errors:
            messagebox.showwarning(
                "부분 완료 (일부 메일 실패)",
                summary + "\n\n실패 상세 내역은 하단 진행 로그를 확인해 주세요.",
            )
        else:
            messagebox.showinfo("작업 완료", summary)

    def _on_run_error(self, error_message: str) -> None:
        self._set_running(False)
        self._update_preview()
        messagebox.showerror("작업 실패", error_message)

    def _set_running(self, running: bool) -> None:
        self._running = running
        state = tk.DISABLED if running else tk.NORMAL
        self.btn_run.config(state=state)
        self.btn_save.config(state=state)
        self.btn_shortcut.config(state=state)
        self.btn_template.config(state=state)
        self.btn_recipients.config(state=state)
        if running:
            self.btn_open_result.config(state=tk.DISABLED)
            self.ent_source.config(state=tk.DISABLED)
            self.btn_detect.config(state=tk.DISABLED)
            self.btn_browse_src.config(state=tk.DISABLED)
            self.progress.start(12)
        else:
            self.progress.stop()
            self._sync_mode_widgets()

    def _append_log(self, text: str) -> None:
        self.txt_log.config(state=tk.NORMAL)
        self.txt_log.insert(tk.END, text + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state=tk.DISABLED)

    def _poll_log_queue(self) -> None:
        while True:
            try:
                msg = self._log_queue.get_nowait()
            except queue.Empty:
                break
            self._append_log(msg)
        self.root.after(100, self._poll_log_queue)

    def _on_close(self) -> None:
        if self._running:
            if not messagebox.askyesno(
                "종료 확인", "현재 작업이 진행 중입니다. 창을 닫으시겠습니까?"
            ):
                return
        logger.removeHandler(self._queue_handler)
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    try:
        style = ttk.Style(root)
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    ProductionScheduleApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
