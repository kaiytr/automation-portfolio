"""포트폴리오 시연용 가상 매출 파일을 만듭니다.

실제 현장 파일처럼 지점마다 열 이름이 조금씩 다르고,
빈 행과 중복 행, 문자로 된 금액이 섞여 있습니다.
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(42)

INPUT_DIR = Path(__file__).parent / "input"

PRODUCTS = {
    "아메리카노": ("커피", 4500),
    "카페라떼": ("커피", 5000),
    "바닐라라떼": ("커피", 5500),
    "콜드브루": ("커피", 5000),
    "녹차라떼": ("음료", 5500),
    "레몬에이드": ("음료", 6000),
    "치즈케이크": ("디저트", 6500),
    "크로와상": ("디저트", 4000),
    "마카롱": ("디저트", 3000),
    "샌드위치": ("푸드", 7500),
}

# 지점마다 엑셀 양식이 다른 상황을 재현합니다.
BRANCHES = {
    "강남점": {"주문번호": "주문번호", "날짜": "날짜", "상품": "상품명", "수량": "수량", "단가": "단가"},
    "홍대점": {"주문번호": "주문No", "날짜": "판매일", "상품": "메뉴", "수량": "판매수량", "단가": "가격"},
    "부산점": {"주문번호": "거래번호", "날짜": "일자", "상품": "품목", "수량": "개수", "단가": "판매가"},
}


def make_rows(code: str, start: date, days: int, weight: float) -> list[dict]:
    rows = []
    for d in range(days):
        day = start + timedelta(days=d)
        for n in range(random.randint(int(8 * weight), int(15 * weight))):
            name = random.choice(list(PRODUCTS))
            rows.append({
                "주문번호": f"{code}-{day:%Y%m%d}-{n + 1:03d}",
                "날짜": day, "상품": name, "수량": random.randint(1, 6), "단가": PRODUCTS[name][1],
            })
    return rows


def main() -> None:
    INPUT_DIR.mkdir(exist_ok=True)
    weights = {"강남점": 1.4, "홍대점": 1.1, "부산점": 0.8}

    codes = {"강남점": "GN", "홍대점": "HD", "부산점": "BS"}

    for branch, cols in BRANCHES.items():
        for month in (10, 11):
            start = date(2026, month, 1)
            days = 31 if month == 10 else 30
            df = pd.DataFrame(make_rows(codes[branch], start, days, weights[branch]))

            # 현실적인 오류: 두 번 입력된 주문, 중간 빈 행, 잘못된 수량, "4,500원" 같은 문자 금액
            df = pd.concat([df, df.sample(3, random_state=month)], ignore_index=True)
            df["단가"] = df["단가"].astype(object).map(
                lambda v: f"{int(v):,}원" if random.random() < 0.2 else v
            )
            df["수량"] = df["수량"].astype(object)
            df.loc[random.randrange(len(df)), "수량"] = "확인필요"
            blank = random.randrange(1, len(df))
            df = pd.concat([df.iloc[:blank], pd.DataFrame([[None] * 5], columns=df.columns), df.iloc[blank:]])

            df = df.rename(columns=cols)
            path = INPUT_DIR / f"{branch}_2026-{month:02d}_매출.xlsx"
            df.to_excel(path, index=False)
            print(f"생성: {path.name} ({len(df)}행)")


if __name__ == "__main__":
    main()
