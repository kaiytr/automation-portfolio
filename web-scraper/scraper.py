"""공개 쇼핑몰의 상품 정보를 모아 엑셀로 저장하고, 지난 수집과 비교해 가격 변동을 표시합니다.

대상 사이트 books.toscrape.com은 크롤링 연습용으로 공개된 가상 서점입니다.

사용법:
    python scraper.py                      전체 카테고리 수집
    python scraper.py --category Travel    특정 카테고리만 수집
    python scraper.py --delay 1.0          요청 간격(초) 변경
"""
import argparse
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin
from urllib.robotparser import RobotFileParser

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_URL = "https://books.toscrape.com/"
USER_AGENT = "Mozilla/5.0 (compatible; portfolio-scraper/1.0)"

BASE_DIR = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / "output"
HISTORY_DIR = BASE_DIR / "history"

RATINGS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
UP_FILL = PatternFill("solid", fgColor="F8CBAD")
DOWN_FILL = PatternFill("solid", fgColor="C6EFCE")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


class Fetcher:
    """요청 간격, 재시도, robots.txt를 지키는 요청 도구."""

    def __init__(self, delay: float, retries: int = 3):
        self.delay = delay
        self.retries = retries
        self.session = requests.Session()
        self.session.headers["User-Agent"] = USER_AGENT
        self.robots = RobotFileParser(urljoin(BASE_URL, "robots.txt"))
        try:
            self.robots.read()
        except OSError:
            self.robots.allow_all = True
        self.request_count = 0
        self._last = 0.0

    def get(self, url: str) -> BeautifulSoup:
        if not self.robots.can_fetch(USER_AGENT, url):
            raise PermissionError(f"robots.txt에서 수집을 허용하지 않는 주소입니다: {url}")

        for attempt in range(1, self.retries + 1):
            wait = self.delay - (time.monotonic() - self._last)
            if wait > 0:
                time.sleep(wait)
            self._last = time.monotonic()
            try:
                response = self.session.get(url, timeout=15)
                self.request_count += 1
                response.raise_for_status()
                return BeautifulSoup(response.content, "html.parser")
            except requests.RequestException as error:
                if attempt == self.retries:
                    raise
                print(f"  재시도 {attempt}/{self.retries - 1}: {error}")
                time.sleep(2 * attempt)
        raise RuntimeError("unreachable")


def list_categories(fetcher: Fetcher) -> dict[str, str]:
    soup = fetcher.get(BASE_URL)
    links = soup.select("div.side_categories ul li ul li a")
    return {a.get_text(strip=True): urljoin(BASE_URL, a["href"]) for a in links}


def parse_price(text: str) -> float:
    return float(re.sub(r"[^\d.]", "", text))


def scrape_category(fetcher: Fetcher, name: str, url: str, collected_at: str) -> list[dict]:
    rows = []
    page_url = url
    while page_url:
        soup = fetcher.get(page_url)
        for card in soup.select("article.product_pod"):
            link = card.select_one("h3 a")
            rating_class = next(c for c in card.select_one("p.star-rating")["class"] if c != "star-rating")
            rows.append({
                "카테고리": name,
                "상품명": link["title"],
                "가격(£)": parse_price(card.select_one("p.price_color").get_text()),
                "평점": RATINGS.get(rating_class, 0),
                "재고": card.select_one("p.availability").get_text(strip=True),
                "상품 주소": urljoin(page_url, link["href"]),
                "수집 시각": collected_at,
            })
        next_link = soup.select_one("li.next a")
        page_url = urljoin(page_url, next_link["href"]) if next_link else None
    return rows


def load_previous() -> tuple[pd.DataFrame | None, str | None]:
    files = sorted(HISTORY_DIR.glob("snapshot_*.csv"))
    if not files:
        return None, None
    stamp = datetime.strptime(files[-1].stem.removeprefix("snapshot_"), "%Y%m%d_%H%M")
    return pd.read_csv(files[-1], encoding="utf-8-sig"), f"{stamp:%Y-%m-%d %H:%M} 수집분"


def compare(current: pd.DataFrame, previous: pd.DataFrame | None) -> pd.DataFrame:
    columns = ["카테고리", "상품명", "이전 가격(£)", "현재 가격(£)", "변동(£)", "변동률(%)", "상태", "상품 주소"]
    if previous is None:
        return pd.DataFrame(columns=columns)

    merged = current.merge(
        previous[["상품 주소", "가격(£)"]].rename(columns={"가격(£)": "이전 가격(£)"}),
        on="상품 주소", how="outer", indicator=True,
    )
    merged = merged.rename(columns={"가격(£)": "현재 가격(£)"})
    merged["변동(£)"] = (merged["현재 가격(£)"] - merged["이전 가격(£)"]).round(2)
    merged["변동률(%)"] = (merged["변동(£)"] / merged["이전 가격(£)"] * 100).round(1)
    merged["상태"] = merged["_merge"].astype(str).map({"left_only": "신규 상품", "right_only": "판매 종료", "both": ""})
    merged.loc[(merged["_merge"] == "both") & (merged["변동(£)"] > 0), "상태"] = "가격 인상"
    merged.loc[(merged["_merge"] == "both") & (merged["변동(£)"] < 0), "상태"] = "가격 인하"

    changed = merged[merged["상태"] != ""].copy()
    if not changed.empty:
        # 판매 종료 상품은 이번 수집 결과에 없으니 이전 기록에서 이름을 채웁니다.
        lookup = previous.set_index("상품 주소")
        missing = changed["상품명"].isna()
        changed.loc[missing, "상품명"] = changed.loc[missing, "상품 주소"].map(lookup["상품명"])
        changed.loc[missing, "카테고리"] = changed.loc[missing, "상품 주소"].map(lookup["카테고리"])
    return changed[columns].sort_values(["상태", "카테고리", "상품명"]).reset_index(drop=True)


def build_category_stats(df: pd.DataFrame) -> pd.DataFrame:
    stats = df.groupby("카테고리").agg(
        상품수=("상품명", "size"),
        평균가격=("가격(£)", "mean"),
        최저가격=("가격(£)", "min"),
        최고가격=("가격(£)", "max"),
        평균평점=("평점", "mean"),
    )
    stats[["평균가격", "평균평점"]] = stats[["평균가격", "평균평점"]].round(2)
    return stats.sort_values("상품수", ascending=False).reset_index()


def style_sheet(ws, link_col: str | None = None) -> None:
    headers = [c.value for c in ws[1]]
    for cell in ws[1]:
        cell.fill, cell.font, cell.border = HEADER_FILL, HEADER_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = BORDER
            header = headers[cell.column - 1]
            if isinstance(cell.value, float) and "£" in str(header):
                cell.number_format = "£#,##0.00"
            if header == link_col and cell.value:
                cell.hyperlink = cell.value
                cell.style = "Hyperlink"
                cell.border = BORDER
    for i, header in enumerate(headers, 1):
        sample = [len(str(c.value or "")) for c in ws[get_column_letter(i)][1:60]]
        width = max([len(str(header)) * 2, *sample])
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 60)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_summary(ws, df: pd.DataFrame, changes: pd.DataFrame, previous_label: str | None, requests_made: int) -> None:
    ws["A1"] = "상품 수집 보고서"
    ws["A1"].font = Font(bold=True, size=16, color="1F4E78")
    ws["A2"] = f"수집 대상: {BASE_URL}"
    ws["A3"] = f"수집 시각: {df['수집 시각'].iloc[0]}"

    items = [
        ("수집한 상품 수", f"{len(df):,}개"),
        ("카테고리 수", f"{df['카테고리'].nunique()}개"),
        ("평균 가격", f"£{df['가격(£)'].mean():.2f}"),
        ("요청 횟수", f"{requests_made}회"),
    ]
    if previous_label:
        counts = changes["상태"].value_counts()
        items += [
            ("비교 기준", previous_label),
            ("가격 인상", f"{counts.get('가격 인상', 0)}개"),
            ("가격 인하", f"{counts.get('가격 인하', 0)}개"),
            ("신규 상품", f"{counts.get('신규 상품', 0)}개"),
            ("판매 종료", f"{counts.get('판매 종료', 0)}개"),
        ]
    else:
        items.append(("가격 변동", "첫 수집이라 비교할 기록이 없습니다"))

    for i, (label, value) in enumerate(items, start=5):
        ws.cell(i, 1, label).font = Font(bold=True)
        ws.cell(i, 2, value)
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 50


def save_report(df: pd.DataFrame, changes: pd.DataFrame, previous_label: str | None, requests_made: int, stamp: str) -> Path:
    OUTPUT_DIR.mkdir(exist_ok=True)
    out = OUTPUT_DIR / f"상품수집_{stamp}.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        pd.DataFrame().to_excel(writer, sheet_name="요약")
        changes.to_excel(writer, sheet_name="가격 변동", index=False)
        df.to_excel(writer, sheet_name="전체 상품", index=False)
        build_category_stats(df).to_excel(writer, sheet_name="카테고리별 통계", index=False)

        wb = writer.book
        write_summary(wb["요약"], df, changes, previous_label, requests_made)
        style_sheet(wb["가격 변동"], link_col="상품 주소")
        style_sheet(wb["전체 상품"], link_col="상품 주소")
        style_sheet(wb["카테고리별 통계"])

        ws = wb["가격 변동"]
        status_col = [c.value for c in ws[1]].index("상태") + 1
        for row in ws.iter_rows(min_row=2):
            status = row[status_col - 1].value
            fill = UP_FILL if status == "가격 인상" else DOWN_FILL if status == "가격 인하" else None
            if fill:
                for cell in row:
                    cell.fill = fill
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="공개 쇼핑몰 상품 수집기")
    parser.add_argument("--category", action="append", help="수집할 카테고리 이름 (여러 번 지정 가능)")
    parser.add_argument("--delay", type=float, default=0.5, help="요청 사이 대기 시간(초), 기본 0.5")
    args = parser.parse_args()

    fetcher = Fetcher(delay=args.delay)
    now = datetime.now()
    collected_at = f"{now:%Y-%m-%d %H:%M}"
    stamp = f"{now:%Y%m%d_%H%M}"

    print("카테고리 목록 확인 중...")
    categories = list_categories(fetcher)
    if args.category:
        unknown = [c for c in args.category if c not in categories]
        if unknown:
            sys.exit(f"없는 카테고리입니다: {unknown}\n가능한 카테고리: {', '.join(categories)}")
        categories = {c: categories[c] for c in args.category}

    rows = []
    for i, (name, url) in enumerate(categories.items(), 1):
        items = scrape_category(fetcher, name, url, collected_at)
        rows.extend(items)
        print(f"[{i}/{len(categories)}] {name}: {len(items)}개")

    df = pd.DataFrame(rows)
    previous, previous_label = load_previous()
    if previous is not None and args.category:
        previous = previous[previous["카테고리"].isin(args.category)]
    changes = compare(df, previous)

    out = save_report(df, changes, previous_label, fetcher.request_count, stamp)
    HISTORY_DIR.mkdir(exist_ok=True)
    df.to_csv(HISTORY_DIR / f"snapshot_{stamp}.csv", index=False, encoding="utf-8-sig")

    print(f"\n완료! {out}")
    print(f"상품 {len(df):,}개 / 요청 {fetcher.request_count}회")
    if previous_label:
        print(f"{previous_label}과 비교해 변동 {len(changes)}건")


if __name__ == "__main__":
    main()
