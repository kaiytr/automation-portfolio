"""input 폴더의 매출 엑셀 파일을 모두 합쳐 월별 보고서를 만듭니다.

사용법: python merge_report.py
결과: output/매출보고서_YYYYMMDD.xlsx
"""
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"

# 지점마다 다른 열 이름을 표준 이름으로 맞춥니다. 새 양식이 생기면 여기에 추가하세요.
COLUMN_ALIASES = {
    "날짜": ["날짜", "판매일", "일자", "date"],
    "상품": ["상품", "상품명", "메뉴", "품목", "product"],
    "수량": ["수량", "판매수량", "개수", "qty"],
    "단가": ["단가", "가격", "판매가", "price"],
}
# 있으면 중복 판단에 쓰는 열. 없으면 중복 제거를 하지 않습니다(같은 메뉴를 같은 수량으로 판 정상 거래 보호).
ORDER_ID_ALIASES = ["주문번호", "주문no", "거래번호", "order id", "order_id"]

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def normalize_columns(df: pd.DataFrame, filename: str) -> pd.DataFrame:
    mapping = {}
    lowered = {str(c).strip().lower(): c for c in df.columns}
    for std, aliases in COLUMN_ALIASES.items():
        found = next((lowered[a.lower()] for a in aliases if a.lower() in lowered), None)
        if found is None:
            raise ValueError(f"'{filename}'에서 '{std}' 열을 찾을 수 없습니다. (현재 열: {list(df.columns)})")
        mapping[found] = std
    order_col = next((lowered[a] for a in ORDER_ID_ALIASES if a in lowered), None)
    if order_col is not None:
        mapping[order_col] = "주문번호"
    df = df.rename(columns=mapping)
    if "주문번호" not in df.columns:
        df["주문번호"] = None
    return df[["주문번호", *COLUMN_ALIASES]]


def to_number(value) -> float:
    if pd.isna(value):
        return float("nan")
    return float(re.sub(r"[^\d.\-]", "", str(value)) or "nan")


def load_all() -> tuple[pd.DataFrame, list[str]]:
    files = sorted(p for p in INPUT_DIR.glob("*.xls*") if not p.name.startswith("~$"))
    if not files:
        sys.exit(f"'{INPUT_DIR}' 폴더에 엑셀 파일이 없습니다.")

    frames, logs = [], []
    for path in files:
        raw = pd.read_excel(path)
        df = normalize_columns(raw, path.name)
        df["지점"] = path.stem.split("_")[0]
        frames.append(df)
        logs.append(f"{path.name}: {len(raw)}행")
    return pd.concat(frames, ignore_index=True), logs


def clean(df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    before = len(df)
    df = df.dropna(how="all", subset=list(COLUMN_ALIASES))
    empty = before - len(df)

    df["날짜"] = pd.to_datetime(df["날짜"], errors="coerce")
    df["수량"] = df["수량"].map(to_number)
    df["단가"] = df["단가"].map(to_number)
    invalid_mask = df[["날짜", "수량", "단가"]].isna().any(axis=1)
    invalid = int(invalid_mask.sum())
    df = df[~invalid_mask]

    has_id = df["주문번호"].notna()
    dup_mask = has_id & df.duplicated(subset=["지점", "주문번호"])
    duplicates = int(dup_mask.sum())
    df = df[~dup_mask]

    df["수량"] = df["수량"].astype(int)
    df["단가"] = df["단가"].astype(int)
    df["매출"] = df["수량"] * df["단가"]
    df["월"] = df["날짜"].dt.strftime("%Y-%m")
    df = df.sort_values(["날짜", "지점"]).reset_index(drop=True)
    return df, {"빈 행 제거": empty, "오류 행 제거(날짜·수량·단가 확인 불가)": invalid, "중복 주문 제거": duplicates}


def build_tables(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    monthly = df.pivot_table(index="월", columns="지점", values="매출", aggfunc="sum", fill_value=0)
    monthly["합계"] = monthly.sum(axis=1)
    monthly = monthly.reset_index()

    branch = df.groupby("지점").agg(매출=("매출", "sum"), 판매수량=("수량", "sum"), 거래건수=("매출", "size"))
    branch["객단가"] = (branch["매출"] / branch["거래건수"]).round().astype(int)
    branch["비중(%)"] = (branch["매출"] / branch["매출"].sum() * 100).round(1)
    branch = branch.sort_values("매출", ascending=False).reset_index()

    top = (
        df.groupby("상품").agg(매출=("매출", "sum"), 판매수량=("수량", "sum"))
        .sort_values("매출", ascending=False).head(10).reset_index()
    )
    top.insert(0, "순위", range(1, len(top) + 1))

    daily = df.groupby(df["날짜"].dt.date)["매출"].sum().reset_index()
    daily.columns = ["날짜", "매출"]

    return {"월별 매출": monthly, "지점별 매출": branch, "상품 TOP10": top, "일별 매출": daily}


def style_sheet(ws, money_cols: set[str]) -> None:
    headers = [c.value for c in ws[1]]
    for cell in ws[1]:
        cell.fill, cell.font, cell.border = HEADER_FILL, HEADER_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = BORDER
            if headers[cell.column - 1] in money_cols:
                cell.number_format = "#,##0"
            elif hasattr(cell.value, "year"):
                cell.number_format = "yyyy-mm-dd"
    for i, header in enumerate(headers, 1):
        width = max(len(str(header)) * 2, *(len(str(c.value or "")) for c in ws[get_column_letter(i)][1:50]))
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 4, 10), 40)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_summary(ws, df: pd.DataFrame, stats: dict, logs: list[str]) -> None:
    ws["A1"] = "매출 통합 보고서"
    ws["A1"].font = Font(bold=True, size=16, color="1F4E78")
    ws["A2"] = f"생성일시: {datetime.now():%Y-%m-%d %H:%M}"

    kpis = [
        ("총 매출", int(df["매출"].sum()), "#,##0\"원\""),
        ("총 판매수량", int(df["수량"].sum()), "#,##0\"개\""),
        ("거래 건수", len(df), "#,##0\"건\""),
        ("기간", f"{df['날짜'].min():%Y-%m-%d} ~ {df['날짜'].max():%Y-%m-%d}", None),
        ("지점 수", df["지점"].nunique(), "0\"개\""),
    ]
    for i, (label, value, fmt) in enumerate(kpis, start=4):
        ws.cell(i, 1, label).font = Font(bold=True)
        c = ws.cell(i, 2, value)
        if fmt:
            c.number_format = fmt

    ws["A11"] = "데이터 정리 결과"
    ws["A11"].font = Font(bold=True, size=12)
    for i, (label, n) in enumerate(stats.items(), start=12):
        ws.cell(i, 1, label)
        ws.cell(i, 2, f"{n}행")

    ws["A17"] = "읽은 파일"
    ws["A17"].font = Font(bold=True, size=12)
    for i, line in enumerate(logs, start=18):
        ws.cell(i, 1, line)

    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 28


def add_charts(wb) -> None:
    ws = wb["월별 매출"]
    chart = BarChart()
    chart.title, chart.y_axis.title = "월별 지점 매출", "매출(원)"
    data = Reference(ws, min_col=2, max_col=ws.max_column - 1, min_row=1, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
    chart.width, chart.height = 18, 9
    ws.add_chart(chart, "H2")

    ws = wb["상품 TOP10"]
    chart = BarChart()
    chart.type, chart.title = "bar", "상품별 매출 TOP10"
    chart.add_data(Reference(ws, min_col=3, min_row=1, max_row=ws.max_row), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=2, min_row=2, max_row=ws.max_row))
    chart.y_axis.scaling.orientation = "minMax"
    chart.x_axis.scaling.orientation = "maxMin"
    chart.width, chart.height = 18, 10
    ws.add_chart(chart, "F2")

    ws = wb["일별 매출"]
    chart = LineChart()
    chart.title, chart.legend = "일별 매출 추이", None
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=ws.max_row), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=ws.max_row))
    chart.x_axis.number_format = "mm-dd"
    chart.width, chart.height = 24, 10
    ws.add_chart(chart, "D2")


def main() -> None:
    print("1/4 파일 읽는 중...")
    df, logs = load_all()
    print("2/4 데이터 정리 중...")
    df, stats = clean(df)
    print("3/4 집계 중...")
    tables = build_tables(df)

    print("4/4 보고서 저장 중...")
    OUTPUT_DIR.mkdir(exist_ok=True)
    out = OUTPUT_DIR / f"매출보고서_{datetime.now():%Y%m%d}.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        pd.DataFrame().to_excel(writer, sheet_name="요약")
        for name, table in tables.items():
            table.to_excel(writer, sheet_name=name, index=False)
        df[["날짜", "월", "지점", "주문번호", "상품", "수량", "단가", "매출"]].to_excel(writer, sheet_name="전체 데이터", index=False)

        wb = writer.book
        write_summary(wb["요약"], df, stats, logs)
        money = {"매출", "단가", "객단가", "합계", "판매수량", "거래건수", *df["지점"].unique()}
        for name in [*tables, "전체 데이터"]:
            style_sheet(wb[name], money)
        add_charts(wb)

    print(f"\n완료! {out}")
    print(f"총 매출 {int(df['매출'].sum()):,}원 / 거래 {len(df):,}건")
    for label, n in stats.items():
        print(f"  - {label}: {n}행")


if __name__ == "__main__":
    main()
