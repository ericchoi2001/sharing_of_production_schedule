from pathlib import Path

# 모든 입력, 실행, 출력 작업의 기준 폴더
BASE_DIR = Path(r"C:\Users\7370\OneDrive - Anheuser-Busch InBev\APAC EA Proc. & Sust_ - General\DIRECT\12 - Operation\PKG\생산계획 2차 업체 전달 (py)")

# 원본 엑셀 파일은 BASE_DIR 아래 input 폴더에 넣습니다.
# 원본 파일명이 바뀌어도 input 폴더 안의 xlsx 파일 1개를 자동으로 선택합니다.
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"

TARGET_WEEKS = ("W+0", "W+1", "W+2", "W+3")

PLANT_SHEETS = {
    "ICH_이천": "prod_ICH",
    "GWJ_광주": "prod_GWJ",
    "CHJ_청주": "prod_CHJ",
    "JEJU_제주": "prod_JEJU",
}
