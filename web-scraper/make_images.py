"""README에 넣을 결과 이미지를 만듭니다. examples 폴더의 보고서를 사용합니다."""
from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd
from matplotlib import font_manager

BASE_DIR = Path(__file__).parent
IMAGE_DIR = BASE_DIR / "images"
REPORT = BASE_DIR / "examples" / "상품수집_예시.xlsx"

for name in ("Malgun Gothic", "AppleGothic", "NanumGothic"):
    if any(f.name == name for f in font_manager.fontManager.ttflist):
        plt.rcParams["font.family"] = name
        break
plt.rcParams["axes.unicode_minus"] = False

NAVY, BLUE = "#1F4E78", "#5B9BD5"
STATUS_COLORS = {"가격 인상": "#F8CBAD", "가격 인하": "#C6EFCE", "신규 상품": "#DDEBF7", "판매 종료": "#E7E6E6"}


def shorten(text: str, n: int = 38) -> str:
    return text if len(text) <= n else text[: n - 1] + "…"


def main() -> None:
    IMAGE_DIR.mkdir(exist_ok=True)
    sheets = pd.read_excel(REPORT, sheet_name=None)
    products, changes, stats = sheets["전체 상품"], sheets["가격 변동"], sheets["카테고리별 통계"]

    fig = plt.figure(figsize=(16, 10))
    fig.suptitle("웹 크롤링 결과: 상품 1,000개 수집 + 가격 변동 자동 감지", fontsize=18, fontweight="bold", color=NAVY)
    grid = fig.add_gridspec(3, 3, height_ratios=[0.5, 1.7, 1.9], hspace=0.5, wspace=0.35)

    counts = changes["상태"].value_counts()
    kpis = [
        ("수집한 상품", f"{len(products):,}개"),
        ("카테고리", f"{products['카테고리'].nunique()}개"),
        ("가격 변동 감지", f"{counts.get('가격 인상', 0) + counts.get('가격 인하', 0)}개"),
    ]
    for i, (label, value) in enumerate(kpis):
        ax = fig.add_subplot(grid[0, i])
        ax.axis("off")
        ax.add_patch(plt.Rectangle((0, 0), 1, 1, transform=ax.transAxes, color="#DDEBF7"))
        ax.text(0.5, 0.7, label, ha="center", va="center", fontsize=12, color="#595959")
        ax.text(0.5, 0.28, value, ha="center", va="center", fontsize=20, fontweight="bold", color=NAVY)

    ax = fig.add_subplot(grid[1, :2])
    top = stats.head(10).iloc[::-1]
    ax.barh(top["카테고리"], top["상품수"], color=BLUE)
    ax.set_title("카테고리별 상품 수 TOP10", fontweight="bold", loc="left")
    ax.spines[["top", "right"]].set_visible(False)

    ax = fig.add_subplot(grid[1, 2])
    rating = products["평점"].value_counts().sort_index()
    ax.bar([f"{r}점" for r in rating.index], rating.values, color=NAVY)
    ax.set_title("평점 분포", fontweight="bold", loc="left")
    ax.spines[["top", "right"]].set_visible(False)

    ax = fig.add_subplot(grid[2, :])
    ax.axis("off")
    ax.set_title("가격 변동 시트 (지난 수집과 자동 비교)", fontweight="bold", loc="left", color=NAVY)
    view = changes.groupby("상태", sort=False).head(3).head(10).copy()
    view["상품명"] = view["상품명"].map(shorten)
    for col in ("이전 가격(£)", "현재 가격(£)"):
        view[col] = view[col].map(lambda v: "" if pd.isna(v) else f"£{v:.2f}")
    view["변동률(%)"] = view["변동률(%)"].map(lambda v: "" if pd.isna(v) else f"{v:+.0f}%")
    view = view[["상태", "카테고리", "상품명", "이전 가격(£)", "현재 가격(£)", "변동률(%)"]]

    table = ax.table(cellText=view.values, colLabels=list(view.columns), loc="upper center", cellLoc="center",
                     colWidths=[0.1, 0.14, 0.4, 0.12, 0.12, 0.1])
    table.auto_set_font_size(False)
    table.set_fontsize(10)
    table.scale(1, 1.45)
    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor("#BFBFBF")
        if r == 0:
            cell.set_facecolor(NAVY)
            cell.set_text_props(color="white", fontweight="bold")
        else:
            cell.set_facecolor(STATUS_COLORS.get(view.iloc[r - 1]["상태"], "white"))

    fig.savefig(IMAGE_DIR / "result.png", dpi=130, bbox_inches="tight")
    plt.close(fig)
    print(f"이미지 저장: {IMAGE_DIR / 'result.png'}")


if __name__ == "__main__":
    main()
