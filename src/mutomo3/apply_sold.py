from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import Iterable

from openpyxl import load_workbook


@dataclass(frozen=True)
class SoldMark:
    action: str  # "sell" | "unsell"
    item_key: str
    order_key: str


def _header_map(header_row: Iterable[object]) -> dict[str, int]:
    m: dict[str, int] = {}
    for idx0, v in enumerate(header_row, start=1):
        if v is None:
            continue
        k = str(v).strip()
        if not k:
            continue
        m[k] = idx0
    return m


def _iter_sold_marks(search_result_path: str) -> list[SoldMark]:
    wb = load_workbook(search_result_path, data_only=True, read_only=True)
    if "Items" not in wb.sheetnames:
        raise ValueError("검색 결과 파일에 'Items' 시트가 없습니다. 최신 SearchResult로 다시 생성하세요.")
    ws = wb["Items"]
    rows = ws.iter_rows(values_only=True)
    header = next(rows, None)
    if not header:
        return []
    hm = _header_map(header)
    for required in ("sold_mark", "order_key"):
        if required not in hm:
            raise ValueError(f"'Items' 시트에 '{required}' 컬럼이 없습니다. 최신 SearchResult로 다시 생성하세요.")

    marks: list[SoldMark] = []
    for r in rows:
        mark = (r[hm["sold_mark"] - 1] if hm["sold_mark"] - 1 < len(r) else "") or ""
        mark_s = str(mark).strip()
        if mark_s not in ("판매", "취소"):
            continue
        ok = (r[hm["order_key"] - 1] if hm["order_key"] - 1 < len(r) else "") or ""
        ik = (r[hm.get("item_key", 0) - 1] if hm.get("item_key", 0) else "") or ""
        ok_s = str(ok).strip()
        ik_s = str(ik).strip()
        if not ok_s:
            continue
        action = "sell" if mark_s == "판매" else "unsell"
        marks.append(SoldMark(action=action, item_key=ik_s, order_key=ok_s))
    return marks


def apply_sold_marks(master_path: str, search_result_path: str) -> int:
    marks = _iter_sold_marks(search_result_path)
    if not marks:
        return 0

    wb = load_workbook(master_path)
    if "items" not in wb.sheetnames:
        raise ValueError("master.xlsx에 'items' 시트가 없습니다.")
    ws = wb["items"]

    header = [c.value for c in ws[1]]
    hm = _header_map(header)
    if "order_key" not in hm:
        raise ValueError("master items 시트에 'order_key' 컬럼이 없습니다.")

    sold_col = hm.get("sold")
    sold_at_col = hm.get("sold_at")
    if sold_col is None or sold_at_col is None:
        raise ValueError("master items 시트에 sold / sold_at 컬럼이 없습니다. master를 다시 생성하세요.")

    item_key_col = hm.get("item_key")
    now_s = datetime.now().isoformat(timespec="seconds")

    sell_item_keys: set[str] = {m.item_key for m in marks if m.action == "sell" and m.item_key}
    sell_order_keys: set[str] = {m.order_key for m in marks if m.action == "sell"}
    unsell_item_keys: set[str] = {m.item_key for m in marks if m.action == "unsell" and m.item_key}
    unsell_order_keys: set[str] = {m.order_key for m in marks if m.action == "unsell"}

    updated = 0
    for r in range(2, ws.max_row + 1):
        ok = ws.cell(row=r, column=hm["order_key"]).value
        ok_s = "" if ok is None else str(ok).strip()
        if not ok_s:
            continue

        ik_s = ""
        if item_key_col is not None:
            ik = ws.cell(row=r, column=item_key_col).value
            ik_s = "" if ik is None else str(ik).strip()

        # 취소가 판매보다 우선(같은 키가 둘 다 찍힌 경우)
        if (ik_s and ik_s in unsell_item_keys) or (ok_s in unsell_order_keys):
            ws.cell(row=r, column=sold_col).value = False
            ws.cell(row=r, column=sold_at_col).value = ""
            updated += 1
            continue

        if (ik_s and ik_s in sell_item_keys) or (ok_s in sell_order_keys):
            ws.cell(row=r, column=sold_col).value = True
            ws.cell(row=r, column=sold_at_col).value = now_s
            updated += 1
            continue

    wb.save(master_path)
    return updated

