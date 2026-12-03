from pathlib import Path

BASE_DIR = Path(r"C:\Users\7370\OneDrive - Anheuser-Busch InBev\APAC EA Proc. & Sust_ - General\DIRECT\12 - Operation\PKG\생산계획 2차 업체 전달 (py)")
OUTPUT_DIR = BASE_DIR / "output"

# False: Outlook 임시보관함에 초안만 생성, True: 즉시 발송
AUTO_SEND = False

SUBJECT_TEMPLATE = "[오비맥주] {week} 생산계획 공유 ({plant}_{category})"

BODY = """안녕하세요, 오비맥주 구매팀 최문혁입니다.

생산계획 전달드립니다.

감사합니다.
최문혁 드림"""

PLANT_MAP = {
    "prod_ICH": "ICH_이천",
    "prod_GWJ": "GWJ_광주",
    "prod_CHJ": "CHJ_청주",
    "prod_JEJU": "JEJU_제주",
}
