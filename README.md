# mutomo3

엑셀 주문서들을 모아서 `master.xlsx`를 만들고, 검색 결과 엑셀 생성/판매 반영/출고 리스트/정산까지 처리하는 도구입니다.

## 폴더 구조

- `order_list/`: 원본 주문서(.xlsx) 넣는 폴더
- `dist/`: 실행파일(EXE) 및 배포용 리소스
  - `dist/Mutomo3_Search.exe`
  - `dist/output/master.xlsx`

## 사용 방법 (EXE)

1. `dist/order_list/`에 주문서 엑셀 파일들을 넣습니다.
2. `dist/Mutomo3_Search.exe` 실행
3. 생성되는 `dist/output/master.xlsx`를 열어 확인합니다.

> `master.xlsx`를 다시 만들 때 **엑셀이 파일을 열고 있으면 잠겨서 갱신이 실패**할 수 있습니다.  
> 그 경우 `master.xlsx`를 닫고 다시 실행하세요.

## 정산 기능

`master.xlsx`에 아래 시트/컬럼이 추가됩니다.

- `prices` 시트: 제품별 단가표
  - `product`: `items` 시트의 `product`와 **완전히 동일한 문자열**로 입력
  - `unit_price`: 단가(숫자)
- `orders` 시트: 입금관리
  - `paid`: 입금 완료 여부 (TRUE/FALSE 또는 `입금` 등)
  - `paid_at`: 입금일(텍스트로 기록)
- `정산` 시트:
  - **월별(출고예정일 `outbound_due_raw` 기준)**로 직납/택배 건수, 총금액, 입금완료금액/미입금금액을 집계합니다.

### 정산 흐름

1. `prices` 시트에 제품별 단가를 입력
2. `orders` 시트에서 입금완료면 `paid` / `paid_at` 기록
3. `master.xlsx`를 다시 생성하면 `정산` 시트 집계가 반영됩니다.

## 개발 실행 (Python)

```powershell
python -m mutomo3.cli --order-list-dir order_list --out output\master.xlsx
```

