from __future__ import annotations

import glob
import os
import re
from dataclasses import asdict
from typing import Iterator

import openpyxl

from .types import OrderHeader, OrderItem

_RE_INT = re.compile(r"^\s*\d+\s*$")


def _s(v) -> str:
    if v is None:
        return ""
    return str(v).strip()


def _is_note_row(row: tuple) -> bool:
    if row is None:
        return True
    first = _s(row[0])
    if not first:
        return False
    second = _s(row[1]) if len(row) > 1 else ""
    if second:
        return False
    nonempty = sum(1 for v in row if _s(v))
    return nonempty <= 1


def _is_header_row(row: tuple) -> bool:
    return _s(row[0]) == "출고일자" and _s(row[1]) == "번호"


def _is_new_order_row(row: tuple) -> bool:
    if _is_note_row(row):
        return False
    order_no = _s(row[1]) if len(row) > 1 else ""
    return bool(order_no and _RE_INT.match(order_no))


def iter_orders_from_xlsx(path: str) -> Iterator[tuple[OrderHeader, list[OrderItem]]]:
    wb = openpyxl.load_workbook(path)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        start_idx = 1 if rows and _is_header_row(rows[0]) else 0

        current_header: OrderHeader | None = None
        current_items: list[OrderItem] = []

        for idx0, row in enumerate(rows[start_idx:], start=start_idx + 1):
            if row is None:
                continue
            if _is_note_row(row):
                continue

            if _is_new_order_row(row):
                if current_header is not None:
                    yield current_header, current_items
                current_items = []

                current_header = OrderHeader(
                    source_file=os.path.basename(path),
                    source_sheet=sheet_name,
                    row_number=idx0,
                    outbound_due_raw=_s(row[0]),
                    order_no=_s(row[1]),
                    recipient=_s(row[2]),
                    purchase_date_raw=_s(row[3]),
                    ship_method=_s(row[9]),
                    address=_s(row[10]),
                    phone=_s(row[11]),
                    ship_request=_s(row[12]),
                )
                order_key = f"{current_header.source_file}:{current_header.source_sheet}:{current_header.row_number}"
                qty_raw = _s(row[8])
                try:
                    qty = int(qty_raw) if qty_raw else 0
                except ValueError:
                    qty = 0
                item = OrderItem(
                    source_file=os.path.basename(path),
                    source_sheet=sheet_name,
                    row_number=idx0,
                    order_key=order_key,
                    order_no=_s(row[1]),
                    product=_s(row[4]),
                    size=_s(row[5]),
                    bookshelf_color=_s(row[6]),
                    leg_color=_s(row[7]),
                    options_raw="",
                    qty=qty,
                )
                current_items.append(item)
                continue

            if current_header is None:
                continue

            product = _s(row[4])
            size = _s(row[5])
            if not (product or size):
                continue

            qty_raw = _s(row[8])
            try:
                qty = int(qty_raw) if qty_raw else 0
            except ValueError:
                qty = 0

            current_items.append(
                OrderItem(
                    source_file=os.path.basename(path),
                    source_sheet=sheet_name,
                    row_number=idx0,
                    order_key=f"{current_header.source_file}:{current_header.source_sheet}:{current_header.row_number}",
                    order_no=current_header.order_no,
                    product=product,
                    size=size,
                    bookshelf_color=_s(row[6]),
                    leg_color=_s(row[7]),
                    options_raw="",
                    qty=qty,
                )
            )

        if current_header is not None:
            yield current_header, current_items


def iter_all_orders(order_list_dir: str) -> Iterator[tuple[OrderHeader, list[OrderItem]]]:
    if not os.path.isdir(order_list_dir):
        raise FileNotFoundError(
            "order_list 폴더를 찾을 수 없습니다.\n"
            f"- 입력 폴더: {os.path.abspath(order_list_dir)}\n"
            "- 주문서(.xlsx) 파일들을 해당 폴더에 넣은 뒤 다시 실행하세요.\n"
            "  (또는 --order-list-dir 옵션으로 올바른 폴더를 지정하세요.)"
        )

    paths = sorted(glob.glob(os.path.join(order_list_dir, "*.xlsx")))
    paths = [p for p in paths if not os.path.basename(p).startswith("~$")]
    if not paths:
        raise FileNotFoundError(
            "order_list 폴더에 주문서(.xlsx) 파일이 없습니다.\n"
            f"- 입력 폴더: {os.path.abspath(order_list_dir)}\n"
            "- 주문서 파일을 넣은 뒤 master.xlsx를 다시 생성하세요."
        )

    for path in paths:
        yield from iter_orders_from_xlsx(path)


def to_rows(order_list_dir: str) -> tuple[list[dict], list[dict]]:
    orders: list[dict] = []
    items: list[dict] = []
    for header, its in iter_all_orders(order_list_dir):
        order_key = f"{header.source_file}:{header.source_sheet}:{header.row_number}"
        h = asdict(header)
        h["order_key"] = order_key
        orders.append(h)
        for item_idx, it in enumerate(its, start=1):
            d = asdict(it)
            d["item_idx"] = item_idx
            d["item_key"] = f"{it.source_file}:{it.source_sheet}:{it.row_number}"
            items.append(d)
    return orders, items

