# 생산계획 2차 업체 공유 자동화 (`sharing_of_production_schedule`)

원본 생산계획 엑셀(`W+0 ~ W+3`)을 공장·라인 카테고리(`BTL / CAN / PET / KEG`)별 파일로 자동 분리하고, Windows 클래식 Outlook에서 2차 업체별 숨은 참조(BCC) 메일 초안을 한 번에 생성하는 도구입니다.

## 주요 기능

- **원클릭 통합 실행**: `전체 실행(엑셀 분리 + 메일 생성)`, `엑셀 분리만`, `메일 생성만` 3가지 모드를 GUI에서 바로 선택할 수 있습니다.
- **배치파일(`.bat`) 없이 GUI 실행**: Python 내장 `tkinter` 기반 `schedule_gui.pyw` 더블클릭 또는 바탕화면 바로가기(`.lnk`)로 바로 실행합니다.
- **PC 환경 자동 탐색**: 현재 계정의 OneDrive 경로를 자동 탐색해 하드코딩 없이 어떤 PC에서도 동작하며, 마지막 설정은 `schedule_config.json`에 저장됩니다.
- **안전한 기본 메일 초안 모드**: 기본값은 **임시보관함 초안 저장**이며, `즉시 발송` 선택 시 실행 전 재확인 팝업을 띄웁니다.
- **코드 수정 없는 설정 관리**: GUI의 `메일 문구 편집`과 `수신자 관리` 창에서 제목·본문·업체 이메일(`recipients.json`)을 바로 수정할 수 있습니다.

## 구성 파일

| 파일 / 폴더 | 설명 |
|---|---|
| `schedule_gui.pyw` | 더블클릭으로 실행하는 GUI 런처 (추천) |
| `schedule_cli.py` | 터미널에서 실행하는 CLI 진입점 (`all` / `split` / `mail`) |
| `schedule_core/` | 설정·수신자·엑셀 분리·Outlook 메일·파이프라인 핵심 패키지 |
| `recipients.json` | 공장·카테고리별 2차 업체 수신자 목록 (GUI 또는 편집기로 수정 가능) |
| `requirements.txt` | 필수 패키지 목록 (`openpyxl`, `pywin32`) |

## 다른 PC에서 처음 사용할 때

1. **Python 3.10+** 설치 후 필수 패키지 설치:
   ```bash
   pip install -r requirements.txt
   ```
2. **Outlook 확인**:
   - Windows **클래식 Outlook** 데스크톱 앱을 실행하고 회사 계정 로그인 상태를 확인합니다.
3. **실행 (`.bat` 불필요)**:
   - `schedule_gui.pyw` 파일을 더블클릭해 실행합니다.
   - GUI 우측의 **`바탕화면 바로가기 생성`** 버튼을 누르면 `cmd`/`.bat` 없이 `pythonw.exe`로 바로 실행되는 바탕화면 아이콘(`.lnk`)이 생성됩니다.
   - 터미널(CLI)로도 실행할 수 있습니다:
     ```bash
     python schedule_cli.py all      # 엑셀 분리 + 메일 초안 생성
     python schedule_cli.py split    # 엑셀 분리만
     python schedule_cli.py mail     # 메일 초안 생성만
     ```

## 테스트 실행

```bash
pytest
```
