# 매출 파일 통합 · 월별 보고서 자동화 (Sales Report Merger)

지점마다 양식이 다른 매출 엑셀 파일을 한 번에 합치고, 정리한 뒤 차트가 들어간 보고서를 만듭니다.

> Merges sales Excel files with different layouts from multiple branches, cleans the data, and builds a monthly report with charts in one click.

## 작업 전 → 작업 후

**작업 전:** 지점마다 열 이름이 다르고, 빈 행과 `"5,000원"` 같은 문자 금액이 섞여 있습니다.

![작업 전](images/before.png)

**작업 후:** 클릭 한 번으로 정리된 통합 보고서가 만들어집니다.

![작업 후](images/after.png)

완성된 엑셀 보고서는 [examples/매출보고서_예시.xlsx](examples/매출보고서_예시.xlsx)에서 내려받아 볼 수 있습니다.

## 사용 방법
1. 처음 한 번 `pip install -r requirements.txt`를 실행합니다.
2. 매출 엑셀 파일을 `input` 폴더에 넣습니다. 파일 이름은 `지점명_아무거나.xlsx` 형식으로 붙입니다(예: `강남점_2026-11_매출.xlsx`).
3. `run.bat`을 더블클릭합니다.
4. `output` 폴더에 `매출보고서_날짜.xlsx`가 만들어집니다.

## 자동으로 처리하는 것
- 지점마다 다른 열 이름 맞추기 (날짜/판매일/일자, 상품명/메뉴/품목 등)
- 빈 행 제거
- `4,500원` 같은 문자 금액을 숫자로 변환
- 숫자가 아닌 수량 등 잘못된 행 제외
- 주문번호 기준으로 두 번 입력된 주문 제거

## 보고서 구성
| 시트 | 내용 |
|---|---|
| 요약 | 총 매출, 판매수량, 거래 건수, 기간, 데이터 정리 결과 |
| 월별 매출 | 월 × 지점 매출표 + 막대 차트 |
| 지점별 매출 | 매출, 판매수량, 객단가, 비중 |
| 상품 TOP10 | 매출 상위 상품 + 가로 막대 차트 |
| 일별 매출 | 일별 매출 + 추이 차트 |
| 전체 데이터 | 정리된 원본 전체 |

## 새 양식 추가
열 이름이 다른 파일이 생기면 `merge_report.py` 위쪽의 `COLUMN_ALIASES`에 이름만 추가하면 됩니다.

## 파일 구성
| 파일 | 역할 |
|---|---|
| `merge_report.py` | 파일 통합·정리·보고서 생성 |
| `run.bat` | 더블클릭 실행용 |
| `make_sample_data.py` | 시연용 가상 카페 매출 파일 6개 생성 |
| `make_images.py` | README용 작업 전·후 이미지 생성 |

`input` 폴더의 파일은 모두 가상 데이터입니다.
