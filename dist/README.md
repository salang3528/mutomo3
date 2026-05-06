# mutomo3

`order_list/` 안의 주문서 엑셀 파일들을 읽어서 **표준화된 master 엑셀**(`output/master.xlsx`)을 생성합니다.

## 빠른 시작

```powershell
cd c:\python\mutomo3
python -m pip install -e .
mutomo-build-master
```

## 입력/출력

- 입력: `order_list/*.xlsx`
- 출력: `output/master.xlsx`
  - `orders` 시트: 주문(배송/수령자 등) 단위
  - `items` 시트: 품목(제품/옵션/수량/판매상태 등) 단위

## 다음 단계(엑셀 대시보드)

master 파일이 만들어지면, 엑셀에서

- 카드형 3열 적층 표시(검색 결과)
- 판매 버튼(판매완료 처리 + 원본 색상 변경)
- 판매완료 빠른 검색
- 옵션 선택 시 단가/금액 변동
- 배송방식(직접/택배)별 기간 집계/청구

를 대시보드로 얹을 수 있습니다.

