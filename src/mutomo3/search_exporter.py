from __future__ import annotations

import os
import re
import sys

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins


def _apply_a4_print(ws) -> None:
    try:
        last_row = max(ws.max_row or 1, 1)
        last_col = max(ws.max_column or 1, 1)
        ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"
        ws.page_setup.paperSize = 9
        ws.page_setup.orientation = "portrait"
        ws.print_options.horizontalCentered = True
        ws.page_margins = PageMargins(left=0.5, right=0.5, top=0.6, bottom=0.6, header=0.3, footer=0.3)
    except Exception:
        pass


def _cell_str(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v).strip()


def _qty_display(qty_v) -> str:
    if qty_v is None or (isinstance(qty_v, float) and pd.isna(qty_v)):
        return ""
    if isinstance(qty_v, str) and not qty_v.strip():
        return ""
    try:
        q = float(qty_v)
        if abs(q - round(q)) < 1e-9:
            return str(int(round(q)))
        return str(qty_v).strip()
    except (ValueError, TypeError):
        return str(qty_v).strip()


def _item_spec_line(row: pd.Series) -> str:
    parts: list[str] = []
    for key in ("size", "bookshelf_color", "leg_color"):
        if key not in row.index:
            continue
        s = _cell_str(row.get(key))
        if s:
            parts.append(s)
    return " · ".join(parts) if parts else "-"


def _order_key_from_order_row(order: pd.Series) -> str:
    sf = "" if pd.isna(order["source_file"]) else str(order["source_file"]).strip()
    sh = "" if pd.isna(order["source_sheet"]) else str(order["source_sheet"]).strip()
    rn = order["row_number"]
    if pd.isna(rn):
        rn_s = ""
    else:
        try:
            rn_s = str(int(float(rn)))
        except (ValueError, TypeError):
            rn_s = str(rn).strip()
    return f"{sf}:{sh}:{rn_s}"


def _template_candidates(output_dir: str) -> list[str]:
    cands: list[str] = []
    cands.append(os.path.join(output_dir, "SearchResult_Template.xlsm"))
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        cands.append(os.path.join(exe_dir, "excel", "SearchResult_Template.xlsm"))
    return cands


def _open_or_create_workbook(output_dir: str):
    for p in _template_candidates(output_dir):
        if os.path.isfile(p):
            return load_workbook(p, keep_vba=True)
    return Workbook()


def export_search_result(master_path: str, query: str, output_dir: str) -> str:
    if not os.path.exists(master_path):
        raise FileNotFoundError(f"Master file not found: {master_path}")

    orders_df = pd.read_excel(master_path, sheet_name="orders", engine="openpyxl")
    items_df = pd.read_excel(master_path, sheet_name="items", engine="openpyxl")

    if orders_df.empty or "recipient" not in orders_df.columns:
        raise ValueError(
            "master.xlsx의 orders 시트가 비어있거나 형식이 맞지 않습니다.\n"
            "- order_list 폴더에 주문서(.xlsx) 파일을 넣고 master.xlsx를 다시 생성한 뒤 검색하세요."
        )

    names = [n.strip() for n in query.split(",") if n.strip()]
    if not names:
        raise ValueError("No valid search names provided.")

    pattern = "|".join(re.escape(n) for n in names)
    matches = orders_df[orders_df["recipient"].fillna("").str.contains(pattern, na=False, regex=True)].copy()
    if matches.empty:
        raise ValueError(f"No orders found for recipients: {', '.join(names)}")

    combined_names = names[0] if len(names) == 1 else ",".join(names)
    safe_query = "".join([c for c in combined_names if c.isalnum() or c in "._- ,"]).strip()
    if len(safe_query) > 50:
        safe_query = safe_query[:47] + "..."

    # 템플릿(.xlsm)이 있으면 .xlsm로 저장, 없으면 기존처럼 .xlsx
    has_template = any(os.path.isfile(p) for p in _template_candidates(output_dir))
    ext = "xlsm" if has_template else "xlsx"
    filename = f"SearchResult_{safe_query}.{ext}"
    output_path = os.path.join(output_dir, filename)

    wb = _open_or_create_workbook(output_dir)

    # Ensure sheets exist
    if "Search Result" in wb.sheetnames:
        ws = wb["Search Result"]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.active
        ws.title = "Search Result"

    if "Items" in wb.sheetnames:
        ws_items = wb["Items"]
        ws_items.delete_rows(1, ws_items.max_row)
    else:
        ws_items = wb.create_sheet("Items")

    # Items header + dropdown
    ws_items.append(
        [
            "sold_mark",
            "order_key",
            "item_key",
            "recipient",
            "phone",
            "ship_method",
            "outbound_due_raw",
            "product",
            "size",
            "bookshelf_color",
            "leg_color",
            "qty",
        ]
    )
    # 드롭다운: 공백 / 판매 / 취소
    dv = DataValidation(type="list", formula1='"판매,취소"', allow_blank=True)
    ws_items.add_data_validation(dv)

    header_fill = PatternFill("solid", fgColor="E2E8F0")
    bold_font = Font(bold=True)
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")
    left_wrap = Alignment(horizontal="left", vertical="top", wrap_text=True)

    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    current_row = 1
    items_write_row = 2

    for _, order in matches.iterrows():
        ws.cell(row=current_row, column=1, value=f"주문자: {order['recipient']}").font = Font(bold=True, size=14)
        current_row += 1

        info_map = [
            ("연락처", order.get("phone")),
            ("배송방법", order.get("ship_method")),
            ("출고예정일", order.get("outbound_due_raw")),
            ("주소", order.get("address")),
            ("특이사항", order.get("ship_request")),
        ]
        for label, value in info_map:
            cell_label = ws.cell(row=current_row, column=1, value=label)
            cell_val = ws.cell(row=current_row, column=2, value=value)
            cell_label.fill = header_fill
            cell_label.font = bold_font
            cell_label.border = thin_border
            cell_val.border = thin_border
            cell_val.alignment = left_wrap if label in ("주소", "특이사항") else left_align
            if label == "특이사항":
                cell_val.font = Font(bold=True, color="FF0000")
            current_row += 1

        current_row += 1
        ws.cell(row=current_row, column=1, value="[ 주문 물품 리스트 ]").font = bold_font
        current_row += 1

        order_unique_key = _order_key_from_order_row(order)
        order_items = items_df[items_df["order_key"] == order_unique_key].copy() if "order_key" in items_df.columns else pd.DataFrame()

        if order_items.empty:
            ws.cell(row=current_row, column=1, value="등록된 물품 정보가 없습니다.")
            current_row += 2
            continue

        for c_idx, title in enumerate(("품목", "규격·색", "수량"), start=1):
            cell = ws.cell(row=current_row, column=c_idx, value=title)
            cell.fill = header_fill
            cell.font = bold_font
            cell.border = thin_border
            cell.alignment = center_align
        current_row += 1

        for _, it in order_items.iterrows():
            prod = _cell_str(it.get("product"))
            spec = _item_spec_line(it)
            qty_s = _qty_display(it.get("qty"))

            c1 = ws.cell(row=current_row, column=1, value=prod or "-")
            c1.border = thin_border
            c1.alignment = left_wrap
            c2 = ws.cell(row=current_row, column=2, value=spec)
            c2.border = thin_border
            c2.alignment = left_wrap
            c3 = ws.cell(row=current_row, column=3, value=qty_s)
            c3.border = thin_border
            c3.alignment = center_align

            item_key = _cell_str(it.get("item_key"))
            ws_items.cell(row=items_write_row, column=1, value="")
            ws_items.cell(row=items_write_row, column=2, value=order_unique_key)
            ws_items.cell(row=items_write_row, column=3, value=item_key)
            ws_items.cell(row=items_write_row, column=4, value=_cell_str(order.get("recipient")))
            ws_items.cell(row=items_write_row, column=5, value=_cell_str(order.get("phone")))
            ws_items.cell(row=items_write_row, column=6, value=_cell_str(order.get("ship_method")))
            ws_items.cell(row=items_write_row, column=7, value=_cell_str(order.get("outbound_due_raw")))
            ws_items.cell(row=items_write_row, column=8, value=prod or "-")
            ws_items.cell(row=items_write_row, column=9, value=_cell_str(it.get("size")))
            ws_items.cell(row=items_write_row, column=10, value=_cell_str(it.get("bookshelf_color")))
            ws_items.cell(row=items_write_row, column=11, value=_cell_str(it.get("leg_color")))
            ws_items.cell(row=items_write_row, column=12, value=qty_s)
            dv.add(ws_items.cell(row=items_write_row, column=1))
            items_write_row += 1

            current_row += 1

        current_row += 2

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 42
    ws.column_dimensions["C"].width = 8

    ws_items.freeze_panes = "A2"
    for col, w in [("A", 10), ("B", 28), ("C", 28), ("D", 12), ("E", 14), ("F", 10), ("G", 14), ("H", 18), ("I", 12), ("J", 14), ("K", 12), ("L", 6)]:
        ws_items.column_dimensions[col].width = w

    # 판매/취소 표시: sold_mark 값에 따라 행 하이라이트
    if items_write_row > 2:
        last_items_row = items_write_row - 1
        fill_sell = PatternFill("solid", fgColor="FEE2E2")  # red-100
        font_sell = Font(color="991B1B", bold=True)  # red-800
        rule_sell = FormulaRule(formula=['=$A2="판매"'], fill=fill_sell, font=font_sell)
        ws_items.conditional_formatting.add(f"A2:L{last_items_row}", rule_sell)

        fill_unsell = PatternFill("solid", fgColor="FEF3C7")  # amber-100
        font_unsell = Font(color="92400E", bold=True)  # amber-800
        rule_unsell = FormulaRule(formula=['=$A2="취소"'], fill=fill_unsell, font=font_unsell)
        ws_items.conditional_formatting.add(f"A2:L{last_items_row}", rule_unsell)

    _apply_a4_print(ws)

    os.makedirs(output_dir, exist_ok=True)
    wb.save(output_path)
    return output_path

