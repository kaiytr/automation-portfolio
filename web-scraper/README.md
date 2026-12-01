# 쇼핑몰 상품 수집 · 가격 변동 감지 (Web Scraper)

공개 쇼핑몰의 상품 정보를 모두 모아 엑셀로 정리하고, 지난번 수집과 비교해 가격이 바뀐 상품을 자동으로 찾아냅니다.

> Collects every product from a public online store into Excel and automatically detects price changes, new products, and discontinued products since the last run.

![결과](images/result.png)

완성된 엑셀 보고서는 [examples/상품수집_예시.xlsx](examples/상품수집_예시.xlsx)에서 내려받아 볼 수 있습니다.

## 수집 대상
[books.toscrape.com](https://books.toscrape.com/)은 **크롤링 연습용으로 공개된 가상 서점**입니다. 실제 의뢰에서는 고객이 원하는 사이트에 맞춰 수집 항목과 규칙만 바꿉니다.

## 사용 방법
1. 처음 한 번 `pip install -r requirements.txt`를 실행합니다.
2. `run.bat`을 더블클릭합니다.
3. `output` 폴더에 `상품수집_날짜_시각.xlsx`가 만들어집니다.

특정 카테고리만 모으거나 요청 간격을 바꿀 수도 있습니다.
```
python scraper.py --category Travel --category Mystery
python scraper.py --delay 1.0
```

## 기능
- 카테고리 50개, 상품 1,000개를 페이지를 넘겨 가며 모두 수집 (약 1분)
- 상품명, 가격, 평점, 재고, 상품 주소 정리
- **가격 변동 감지:** 수집할 때마다 `history` 폴더에 기록을 남기고, 다음 수집 때 비교해서 가격 인상·인하, 신규 상품, 판매 종료를 표시
- 윈도우 작업 스케줄러에 등록하면 매일 자동 수집 가능

## 서버에 부담을 주지 않는 수집
- `robots.txt`에서 금지한 주소는 수집하지 않습니다.
- 요청 사이에 기본 0.5초를 기다립니다.
- 실패한 요청은 간격을 늘려 최대 2번만 다시 시도합니다.

## 보고서 구성
| 시트 | 내용 |
|---|---|
| 요약 | 수집 상품 수, 카테고리 수, 평균 가격, 요청 횟수, 변동 건수 |
| 가격 변동 | 지난 수집과 비교한 인상·인하·신규·판매 종료 (색으로 구분) |
| 전체 상품 | 수집한 전체 상품, 상품 주소는 클릭하면 바로 열림 |
| 카테고리별 통계 | 상품 수, 평균·최저·최고 가격, 평균 평점 |

## 파일 구성
| 파일 | 역할 |
|---|---|
| `scraper.py` | 수집, 비교, 보고서 생성 |
| `run.bat` | 더블클릭 실행용 |
| `make_demo_history.py` | 가격 변동 시연용 가상의 이전 기록 생성 (연습 사이트는 가격이 바뀌지 않기 때문) |
| `make_images.py` | README용 결과 이미지 생성 |

예시 보고서의 가격 변동은 `make_demo_history.py`로 만든 시연용 데이터입니다.
