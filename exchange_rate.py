"""
환율 자동입력 스크립트
- 한국은행 공식 API로 USD/CNY 매매기준율 가져와 엑셀에 자동 입력
- 매일 오전 11시 이후 실행 권장
"""

import requests
import openpyxl
import re
from datetime import datetime, date
import os

# =============================================
# ⚙️  설정 (여기만 수정하세요)
# =============================================
EXCEL_FILE = r"C:\Users\Samsung\Desktop\0업무\0 C3 2EH NB Price\0 내수가격 동향_주요품목_JP-1.xlsx"
EXCHANGE_RATE_COL = 24      # X열 = 환율RMB/USD
DATE_COL = 1                # A열 = 날짜
BOK_API_KEY = "REK77QOYIAFGL87H1GLY"  # 한국은행 API 키
# =============================================


def get_usd_cny_rate():
    """
    한국은행 공식 API로 USD/CNY 매매기준율 가져오기
    - 매일 오전 11시 고시
    - 하루 1회 고정값 → 언제 실행해도 동일한 값
    """
    today = date.today().strftime("%Y%m%d")

    # 1순위: 한국은행 공식 API
    try:
        url = "https://ecos.bok.or.kr/api/StatisticSearch"
        params = {
            "auth": BOK_API_KEY,
            "lang": "kr",
            "startDate": today,
            "endDate": today,
            "statCode": "036Y001",   # 환율 통계 코드
            "cycle": "D",            # 일별
            "itemCode1": "0000002",  # USD/CNY
            "dataType": "json"
        }
        resp = requests.get(url, params=params, timeout=10)
        data = resp.json()
        rows = data["StatisticSearch"]["row"]
        if rows:
            rate = float(rows[0]["DATA_VALUE"])
            if 5 < rate < 10:
                print(f"   (출처: 한국은행 공식 API)")
                return round(rate, 2)
    except Exception:
        pass

    # 2순위: 네이버 검색 (백업)
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            "Accept-Language": "ko-KR,ko;q=0.9"
        }
        url = "https://search.naver.com/search.naver"
        params = {"query": "달러 위안 환율"}
        resp = requests.get(url, params=params, headers=headers, timeout=10)
        text = resp.content.decode('utf-8', errors='ignore')
        matches = re.findall(r'\b([67]\.\d{2})\b', text)
        if matches:
            rate = float(matches[0])
            if 5 < rate < 10:
                print(f"   (출처: 네이버 검색 백업)")
                return round(rate, 2)
    except Exception as e:
        raise Exception(f"환율 조회 실패: {e}")


def find_today_row(ws, today: date):
    """오늘 날짜에 해당하는 엑셀 행 번호 반환 (월/일만 비교)"""
    for row in ws.iter_rows(min_row=2, max_col=DATE_COL, values_only=False):
        cell = row[DATE_COL - 1]
        if cell.value is None:
            continue
        cell_date = cell.value
        if isinstance(cell_date, datetime):
            cell_date = cell_date.date()
        elif isinstance(cell_date, str):
            try:
                cell_date = datetime.strptime(cell_date, "%Y-%m-%d").date()
            except:
                continue
        if cell_date.month == today.month and cell_date.day == today.day:
            return cell.row
    return None


def update_excel(rate: float):
    """엑셀 파일에 환율 입력"""
    today = date.today()
    year_sheet = str(today.year)

    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"파일을 찾을 수 없습니다: {EXCEL_FILE}")

    wb = openpyxl.load_workbook(EXCEL_FILE)

    if year_sheet not in wb.sheetnames:
        raise ValueError(f"시트 '{year_sheet}'가 없습니다.")

    ws = wb[year_sheet]
    row_num = find_today_row(ws, today)

    if row_num is None:
        raise ValueError(f"{today} 날짜 행을 찾을 수 없습니다.")

    current_val = ws.cell(row=row_num, column=EXCHANGE_RATE_COL).value
    if current_val is not None:
        print(f"⚠️  [{today}] 이미 입력된 값: {current_val}")
        confirm = input("덮어쓰시겠습니까? (y/n): ").strip().lower()
        if confirm != 'y':
            print("취소되었습니다.")
            return

    ws.cell(row=row_num, column=EXCHANGE_RATE_COL).value = rate
    wb.save(EXCEL_FILE)
    print(f"✅  [{today}] 환율 입력 완료: {rate} (행 {row_num})")


def main():
    print("=" * 45)
    print("  USD/CNY 한국은행 매매기준율 자동입력")
    print(f"  실행 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 45)

    # 11시 이전 경고
    if datetime.now().hour < 11:
        print("\n⚠️  오전 11시 이전입니다. 한국은행 환율이 아직 미공시 상태일 수 있습니다.")
        confirm = input("   계속 진행하시겠습니까? (y/n): ").strip().lower()
        if confirm != 'y':
            print("취소되었습니다. 오전 11시 이후 다시 실행해주세요.")
            input("\n종료하려면 Enter를 누르세요.")
            return

    print("\n📡 한국은행 USD/CNY 매매기준율 조회 중...")
    try:
        rate = get_usd_cny_rate()
        print(f"✅  USD/CNY 매매기준율: {rate}")
    except Exception as e:
        print(f"❌  {e}")
        input("\n종료하려면 Enter를 누르세요.")
        return

    print(f"\n📝 엑셀 파일 업데이트 중...")
    try:
        update_excel(rate)
    except Exception as e:
        print(f"❌  {e}")

    input("\n종료하려면 Enter를 누르세요.")


if __name__ == "__main__":
    main()
