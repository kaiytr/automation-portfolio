"""가격 변동 기능을 시연하기 위한 가상의 '어제 수집 기록'을 만듭니다.

연습용 사이트는 가격이 바뀌지 않으므로, 가장 최근 수집 기록을 복사해
일부 가격을 바꾸고 상품 몇 개를 넣고 빼서 하루 전 기록처럼 저장합니다.
이후 scraper.py를 다시 실행하면 '가격 변동' 시트에 결과가 나타납니다.
"""
import random
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

HISTORY_DIR = Path(__file__).parent / "history"


def main() -> None:
    files = sorted(HISTORY_DIR.glob("snapshot_*.csv"))
    if not files:
        raise SystemExit("먼저 python scraper.py로 한 번 수집해 주세요.")

    latest = files[-1]
    df = pd.read_csv(latest, encoding="utf-8-sig")
    rng = random.Random(7)

    changed = rng.sample(range(len(df)), 12)
    for i in changed:
        factor = rng.choice([0.85, 0.9, 1.1, 1.2])
        df.loc[i, "가격(£)"] = round(df.loc[i, "가격(£)"] / factor, 2)

    # 이번에 새로 들어온 것처럼 보이도록 이전 기록에서 3개를 뺍니다.
    df = df.drop(index=rng.sample([i for i in range(len(df)) if i not in changed], 3))

    # 이번에는 사라진 것처럼 보이도록 가상의 상품 2개를 넣습니다.
    discontinued = pd.DataFrame([
        {"카테고리": "Travel", "상품명": "(시연용) Discontinued Travel Guide", "가격(£)": 24.99, "평점": 4,
         "재고": "In stock", "상품 주소": "https://books.toscrape.com/catalogue/demo-discontinued-1/index.html"},
        {"카테고리": "Mystery", "상품명": "(시연용) Out of Print Mystery", "가격(£)": 31.5, "평점": 3,
         "재고": "In stock", "상품 주소": "https://books.toscrape.com/catalogue/demo-discontinued-2/index.html"},
    ])
    df = pd.concat([df, discontinued], ignore_index=True)

    stamp = datetime.strptime(latest.stem.removeprefix("snapshot_"), "%Y%m%d_%H%M") - timedelta(days=1)
    df["수집 시각"] = f"{stamp:%Y-%m-%d %H:%M}"
    for f in files:
        f.unlink()
    out = HISTORY_DIR / f"snapshot_{stamp:%Y%m%d_%H%M}.csv"
    df.to_csv(out, index=False, encoding="utf-8-sig")
    print(f"시연용 이전 기록 생성: {out.name} (가격 변경 12개, 신규 3개, 판매 종료 2개)")


if __name__ == "__main__":
    main()
