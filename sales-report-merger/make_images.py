"""README에 넣을 작업 전·후 이미지를 만듭니다.

먼저 make_sample_data.py와 merge_report.py를 실행한 뒤 사용하세요.
"""
from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd
from matplotlib import font_manager

BASE_DIR = Path(__file__).parent
IMAGE_DIR = BASE_DIR / "images"
REPORT = BASE_DIR / "examples" / "매출보고서_예시.xlsx"

for name in ("Malgun Gothic", "AppleGothic", "NanumGothic"):
    if any(f.name == name for f in font_manager.fontManager.ttflist):
        plt.rcParams["font.family"] = name
        break
plt.rcParams["axes.unicode_minus"] = False

NAVY, RED = "#1F4E78", "#C00000"


def draw_table(ax, df: pd.DataFrame, title: str, highlight: dict[tuple[int, int], str]) -> None:
    ax.axis("off")
    ax.set_title(title, fontsize=13, fontweight="bold", loc="left", color=NAVY)
    cells = df.astype(object).where(df.notna(), "").astype(str).values
    table = ax.table(cellText=cells, colLabels=list(df.columns), loc="upper center", cellLoc="center")
    table.auto_set_font_size(False)
    table.set_fontsize(10)
    table.scale(1, 1.5)
    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor("#BFBFBF")
        if r == 0:
            cell.set_facecolor(RED)
            cell.set_text_props(color="white", fontweight="bold")
        elif (r - 1, c) in highlight:
            cell.set_facecolor(highlight[(r - 1, c)])


def make_before() -> None:
    files = sorted((BASE_DIR / "input").glob("*_2026-11_*.xlsx"))
    fig, axes = plt.subplots(1, len(files), figsize=(6 * len(files), 3.4))
    fig.suptitle("작업 전: 지점마다 양식이 다르고 오류가 섞인 엑셀 파일", fontsize=16, fontweight="bold", y=0.99)

    for ax, path in zip(axes, files):
        raw = pd.read_excel(path)
        if "날짜" in raw.columns or "판매일" in raw.columns or "일자" in raw.columns:
            date_col = raw.columns[1]
            raw[date_col] = pd.to_datetime(raw[date_col], errors="coerce").dt.strftime("%m-%d")

        # 문제 행이 보이도록 빈 행·문자 금액·잘못된 수량 주변을 골라 보여줍니다.
        problem = raw.index[
            raw.isna().all(axis=1)
            | raw.iloc[:, 4].astype(str).str.contains("원")
            | ~raw.iloc[:, 3].astype(str).str.fullmatch(r"\d+(\.0)?")
        ]
        start = max(int(problem[0]) - 2, 0) if len(problem) else 0
        view = raw.iloc[start:start + 7].reset_index(drop=True)

        highlight = {}
        for i, row in view.iterrows():
            if row.isna().all():
                for c in range(len(view.columns)):
                    highlight[(i, c)] = "#FFE699"
            if "원" in str(row.iloc[4]):
                highlight[(i, 4)] = "#F8CBAD"
            if pd.notna(row.iloc[3]) and not str(row.iloc[3]).replace(".0", "").isdigit():
                highlight[(i, 3)] = "#F8CBAD"
        draw_table(ax, view, path.stem, highlight)

    fig.text(0.5, 0.03, "빨간 머리글: 지점마다 다른 열 이름   |   노란 행: 빈 행   |   주황 칸: 문자 금액·잘못된 수량",
             ha="center", fontsize=11, color="#595959")
    fig.tight_layout(rect=(0, 0.06, 1, 0.94))
    fig.savefig(IMAGE_DIR / "before.png", dpi=130)
    plt.close(fig)


def make_after() -> None:
    sheets = pd.read_excel(REPORT, sheet_name=None)
    monthly, branch, top, daily = (sheets[n] for n in ("월별 매출", "지점별 매출", "상품 TOP10", "일별 매출"))
    data = sheets["전체 데이터"]

    fig = plt.figure(figsize=(16, 9))
    fig.suptitle("작업 후: 클릭 한 번으로 만들어진 통합 보고서", fontsize=18, fontweight="bold", color=NAVY)
    grid = fig.add_gridspec(3, 3, height_ratios=[0.55, 1.6, 1.6], hspace=0.55, wspace=0.3)

    kpis = [
        ("총 매출", f"{int(data['매출'].sum()):,}원"),
        ("거래 건수", f"{len(data):,}건"),
        ("지점 수", f"{data['지점'].nunique()}개"),
    ]
    for i, (label, value) in enumerate(kpis):
        ax = fig.add_subplot(grid[0, i])
        ax.axis("off")
        ax.add_patch(plt.Rectangle((0, 0), 1, 1, transform=ax.transAxes, color="#DDEBF7"))
        ax.text(0.5, 0.68, label, ha="center", va="center", fontsize=12, color="#595959")
        ax.text(0.5, 0.28, value, ha="center", va="center", fontsize=20, fontweight="bold", color=NAVY)

    ax = fig.add_subplot(grid[1, :2])
    branches = [c for c in monthly.columns if c not in ("월", "합계")]
    width = 0.8 / len(branches)
    colors = [NAVY, "#5B9BD5", "#A5A5A5"]
    for i, b in enumerate(branches):
        xs = [x + i * width for x in range(len(monthly))]
        ax.bar(xs, monthly[b] / 10_000, width, label=b, color=colors[i % len(colors)])
    ax.set_xticks([x + width * (len(branches) - 1) / 2 for x in range(len(monthly))], monthly["월"])
    ax.set_title("월별 지점 매출 (만 원)", fontweight="bold", loc="left")
    ax.legend(frameon=False, ncol=len(branches), loc="lower right", bbox_to_anchor=(1, 1))
    ax.spines[["top", "right"]].set_visible(False)

    ax = fig.add_subplot(grid[1, 2])
    ax.pie(branch["매출"], labels=branch["지점"], autopct="%1.0f%%", pctdistance=0.78, colors=colors, startangle=90,
           wedgeprops={"width": 0.45}, textprops={"fontsize": 11})
    ax.set_title("지점별 매출 비중", fontweight="bold")

    ax = fig.add_subplot(grid[2, :2])
    ax.plot(pd.to_datetime(daily["날짜"]), daily["매출"] / 10_000, color=NAVY, linewidth=2)
    ax.set_title("일별 매출 추이 (만 원)", fontweight="bold", loc="left")
    ax.spines[["top", "right"]].set_visible(False)
    ax.xaxis.set_major_formatter(plt.matplotlib.dates.DateFormatter("%m-%d"))

    ax = fig.add_subplot(grid[2, 2])
    top5 = top.head(5).iloc[::-1]
    ax.barh(top5["상품"], top5["매출"] / 10_000, color="#5B9BD5")
    ax.set_title("상품 매출 TOP5 (만 원)", fontweight="bold", loc="left")
    ax.spines[["top", "right"]].set_visible(False)

    fig.savefig(IMAGE_DIR / "after.png", dpi=130, bbox_inches="tight")
    plt.close(fig)


def main() -> None:
    IMAGE_DIR.mkdir(exist_ok=True)
    make_before()
    make_after()
    print(f"이미지 저장: {IMAGE_DIR}")


if __name__ == "__main__":
    main()
