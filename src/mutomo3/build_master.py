from __future__ import annotations

import os
import re
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import Reference
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils.dataframe import dataframe_to_rows

from .load_orders import to_rows


def _safe_mtime_iso(path: str) -> str:
    try:
        ts = os.path.getmtime(path)
    except OSError:
        return ""
    return datetime.fromtimestamp(ts).isoformat(timespec="seconds")


def _promote_pending(output_path: str) -> bool:
    out_dir = os.path.dirname(output_path) or "."
    base = os.path.basename(output_path)
    pending_path = os.path.join(out_dir, f"{base}.pending.xlsx")
    if not os.path.exists(pending_path):
        return False
    try:
        os.replace(pending_path, output_path)
        return True
    except PermissionError:
        return False


def _load_previous_sold_map(master_path: str) -> tuple[dict[str, tuple[bool, str]], dict[str, tuple[bool, str]]]:
    """
    기존 master.xlsx에서 sold/sold_at을 읽어 다음 빌드에 보존한다.
    - 우선 item_key 기준
    - item_key가 없는 데이터(구버전)는 order_key로 보조 매칭
    """
    by_item_key: dict[str, tuple[bool, str]] = {}
    by_order_key: dict[str, tuple[bool, str]] = {}
    if not master_path or not os.path.isfile(master_path):
        return by_item_key, by_order_key

    try:
        prev = pd.read_excel(master_path, sheet_name="items", engine="openpyxl")
    except Exception:
        return by_item_key, by_order_key

    if prev.empty:
        return by_item_key, by_order_key

    needed = {"sold", "sold_at"}
    if not needed.issubset(set(prev.columns)):
        return by_item_key, by_order_key

    def to_bool(v) -> bool:
        if isinstance(v, bool):
            return v
        s = str(v).strip().lower()
        return s in ("true", "1", "y", "yes", "판매", "o")

    for _, row in prev.iterrows():
        sold = to_bool(row.get("sold", False))
        sold_at = "" if pd.isna(row.get("sold_at")) else str(row.get("sold_at")).strip()
        if not sold and not sold_at:
            continue

        ik = "" if pd.isna(row.get("item_key")) else str(row.get("item_key")).strip()
        ok = "" if pd.isna(row.get("order_key")) else str(row.get("order_key")).strip()
        val = (sold, sold_at)
        if ik:
            by_item_key[ik] = val
        if ok and ok not in by_order_key:
            by_order_key[ok] = val

    return by_item_key, by_order_key


def _load_previous_paid_map(master_path: str) -> dict[str, tuple[bool, str]]:
    """
    기존 master.xlsx orders 시트에서 paid/paid_at을 읽어 다음 빌드에 보존한다. (order_key 기준)
    """
    by_order_key: dict[str, tuple[bool, str]] = {}
    if not master_path or not os.path.isfile(master_path):
        return by_order_key
    try:
        prev = pd.read_excel(master_path, sheet_name="orders", engine="openpyxl")
    except Exception:
        return by_order_key
    if prev.empty:
        return by_order_key
    if not {"order_key", "paid", "paid_at"}.issubset(set(prev.columns)):
        return by_order_key

    def to_bool(v) -> bool:
        if isinstance(v, bool):
            return v
        s = str(v).strip().lower()
        return s in ("true", "1", "y", "yes", "입금", "o")

    for _, row in prev.iterrows():
        ok = "" if pd.isna(row.get("order_key")) else str(row.get("order_key")).strip()
        if not ok:
            continue
        paid = to_bool(row.get("paid", False))
        paid_at = "" if pd.isna(row.get("paid_at")) else str(row.get("paid_at")).strip()
        if paid or paid_at:
            by_order_key[ok] = (paid, paid_at)
    return by_order_key


def _load_previous_prices(master_path: str) -> pd.DataFrame:
    """
    기존 master.xlsx prices 시트(제품 가격표)를 읽어 보존한다.
    """
    cols = ["product", "unit_price"]
    if not master_path or not os.path.isfile(master_path):
        return pd.DataFrame(columns=cols)
    try:
        prev = pd.read_excel(master_path, sheet_name="prices", engine="openpyxl")
    except Exception:
        return pd.DataFrame(columns=cols)
    if prev.empty:
        return pd.DataFrame(columns=cols)
    # normalize columns
    m = {c: c for c in prev.columns}
    if "product" not in m or "unit_price" not in m:
        # try Korean headers
        for c in prev.columns:
            cs = str(c).strip()
            if cs in ("제품", "품목", "상품명"):
                m[c] = "product"
            if cs in ("가격", "단가", "판매가"):
                m[c] = "unit_price"
        prev = prev.rename(columns=m)
    if "product" not in prev.columns or "unit_price" not in prev.columns:
        return pd.DataFrame(columns=cols)
    out = prev[["product", "unit_price"]].copy()
    out["product"] = out["product"].fillna("").astype(str).str.strip()
    out = out[out["product"] != ""]
    out["unit_price"] = pd.to_numeric(out["unit_price"], errors="coerce").fillna(0)
    return out.reset_index(drop=True)


def _normalize_ship_method(v: object) -> str:
    """
    배송방법 표기 통일:
    - '지정(문앞배송)' 등은 실무상 '직접'으로 같이 보고 싶다는 요청이 있어 묶는다.
    """
    s = "" if v is None else str(v).strip()
    if not s:
        return ""
    if "문앞" in s or s.startswith("지정"):
        return "직접"
    return s


_RE_MD = re.compile(r"(?P<m>\d{1,2})\s*[\.\-/]\s*(?P<d>\d{1,2})")
_RE_M_ONLY = re.compile(r"(?P<m>\d{1,2})\s*월")


def _month_key_from_outbound_due(raw: object) -> str:
    """
    outbound_due_raw에서 월을 뽑아 'YYYY-MM' 형태로 반환 (못 뽑으면 빈 문자열).
    """
    s = "" if raw is None else str(raw)
    s = s.replace("\n", " ").strip()
    if not s:
        return ""
    m = _RE_MD.search(s)
    if m:
        mm = int(m.group("m"))
    else:
        m2 = _RE_M_ONLY.search(s)
        if not m2:
            return ""
        mm = int(m2.group("m"))
    if mm < 1 or mm > 12:
        return ""
    yyyy = datetime.now().year
    return f"{yyyy:04d}-{mm:02d}"


def _apply_sheet_base_style(ws) -> None:
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 115
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.outlinePr.summaryBelow = True
    ws.sheet_properties.outlinePr.summaryRight = True
    ws.sheet_properties.tabColor = None
    ws.sheet_format.defaultRowHeight = 18
    ws.sheet_format.defaultColWidth = 10
    ws.sheet_view.showRowColHeaders = True


def _apply_dark_dashboard_base(ws) -> None:
    _apply_sheet_base_style(ws)
    ws.sheet_view.zoomScale = 120
    # dark background across a reasonable canvas
    bg = PatternFill("solid", fgColor="0B1020")  # near-black navy
    # Limit canvas to the dashboard area we actually use
    for row in ws["A1:F55"]:
        for c in row:
            c.fill = bg
            c.font = Font(color="E5E7EB", name="Malgun Gothic")
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 10

    # Hide extra columns/rows to reduce "empty cell" noise
    for col in "GHIJKLMNOPQRSTUVWXYZ":
        ws.column_dimensions[col].hidden = True
    for r in range(56, 201):
        ws.row_dimensions[r].hidden = True


def _card(
    ws,
    cell_range: str,
    *,
    title_cell: str,
    title: str,
    accent_rgb: str,
) -> None:
    """
    Dark dashboard card with neon-ish border.
    """
    border_side = Side(style="medium", color=accent_rgb)
    border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)
    inner_fill = PatternFill("solid", fgColor="0F172A")  # slate-900
    for row in ws[cell_range]:
        for c in row:
            c.fill = inner_fill
            c.border = border
            c.font = Font(color="E5E7EB", name="Malgun Gothic")
            c.alignment = Alignment(vertical="center")

    t = ws[title_cell]
    t.value = title
    t.font = Font(bold=True, size=12, color=accent_rgb, name="Malgun Gothic")
    t.alignment = Alignment(horizontal="left", vertical="center")


def _box(ws, cell_range: str, *, fill: PatternFill | None = None) -> None:
    thin = Side(style="thin", color="E5E7EB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws[cell_range]:
        for c in row:
            c.border = border
            if fill is not None:
                c.fill = fill


def build_master_xlsx(order_list_dir: str, output_path: str) -> None:
    _promote_pending(output_path)

    orders_rows, items_rows = to_rows(order_list_dir)

    orders_df = pd.DataFrame(orders_rows)
    items_df = pd.DataFrame(items_rows)

    # 기존 master가 있으면 판매/입금/가격표 기록 보존
    prev_by_item, prev_by_order = _load_previous_sold_map(output_path)
    prev_paid_by_order = _load_previous_paid_map(output_path)
    prices_df = _load_previous_prices(output_path)

    if not orders_df.empty:
        orders_df = orders_df.fillna("")
    if not items_df.empty:
        items_df = items_df.fillna("")

    # items에 주문자/연락처/배송정보를 붙여 가독성(파일이름/주문자/수량 등) 개선
    if not orders_df.empty and not items_df.empty and "order_key" in orders_df.columns and "order_key" in items_df.columns:
        enrich_cols = [
            c
            for c in ("recipient", "phone", "ship_method", "outbound_due_raw", "order_no")
            if c in orders_df.columns
        ]
        if enrich_cols:
            # items에 이미 있는 컬럼은 중복 merge로 *_order가 생기므로 제외
            enrich_cols = [c for c in enrich_cols if c not in items_df.columns]
            enrich = orders_df[["order_key", *enrich_cols]].copy()
            items_df = items_df.merge(enrich, on="order_key", how="left", suffixes=("", "_order"))
            items_df = items_df.fillna("")
            # 혹시 남아있을 수 있는 *_order 정리
            for c in list(items_df.columns):
                if c.endswith("_order") and c[:-6] in items_df.columns:
                    items_df = items_df.drop(columns=[c])

    if not items_df.empty:
        if "sold" not in items_df.columns:
            items_df["sold"] = False
        if "sold_at" not in items_df.columns:
            items_df["sold_at"] = ""

    # 판매기록 복원(기본값이 False라도 이전 값이 있으면 덮어쓴다)
    if not items_df.empty and (prev_by_item or prev_by_order):
        if "item_key" in items_df.columns:
            ik_series = items_df["item_key"].astype(str).str.strip()
        else:
            ik_series = pd.Series([""] * len(items_df))
        ok_series = items_df["order_key"].astype(str).str.strip() if "order_key" in items_df.columns else pd.Series([""] * len(items_df))

        restored_sold: list[bool] = []
        restored_at: list[str] = []
        for ik, ok, cur_sold, cur_at in zip(
            ik_series.tolist(),
            ok_series.tolist(),
            items_df["sold"].tolist(),
            items_df["sold_at"].tolist(),
            strict=False,
        ):
            if ik and ik in prev_by_item:
                s, at = prev_by_item[ik]
                restored_sold.append(bool(s))
                restored_at.append(at)
                continue
            if ok and ok in prev_by_order:
                s, at = prev_by_order[ok]
                restored_sold.append(bool(s))
                restored_at.append(at)
                continue
            restored_sold.append(bool(cur_sold))
            restored_at.append("" if pd.isna(cur_at) else str(cur_at))

        items_df["sold"] = restored_sold
        items_df["sold_at"] = restored_at

    # items 컬럼 순서 고정(요청: 파일이름/주문자/주문수량 등)
    if not items_df.empty:
        preferred = [
            "source_file",
            "recipient",
            "product",
            "qty",
            "size",
            "bookshelf_color",
            "leg_color",
            "ship_method",
            "outbound_due_raw",
            "phone",
            "order_no",
            "sold",
            "sold_at",
            # 추적용 메타
            "source_sheet",
            "row_number",
            "order_key",
            "item_key",
            "item_idx",
            "options_raw",
        ]
        cols = list(items_df.columns)
        ordered = [c for c in preferred if c in cols]
        tail = [c for c in cols if c not in ordered]
        items_df = items_df[ordered + tail]

    dashboard_rows: list[dict] = []
    if not orders_df.empty and "source_file" in orders_df.columns:
        counts = orders_df.groupby("source_file", dropna=False).size().sort_values(ascending=False)
        for source_file, cnt in counts.items():
            src_path = os.path.join(order_list_dir, str(source_file))
            dashboard_rows.append(
                {"파일": str(source_file), "주문건수": int(cnt), "마지막수집": _safe_mtime_iso(src_path)}
            )
    dashboard_df = pd.DataFrame(dashboard_rows, columns=["파일", "주문건수", "마지막수집"]).fillna("")

    wb = Workbook()
    ws_dash = wb.active
    ws_dash.title = "대시보드"

    ws_items = wb.create_sheet("items")
    for r in dataframe_to_rows(items_df, index=False, header=True):
        ws_items.append(r)

    ws_orders = wb.create_sheet("orders")
    # orders에 입금 컬럼 추가 + 이전 기록 복원
    if not orders_df.empty:
        if "paid" not in orders_df.columns:
            orders_df["paid"] = False
        if "paid_at" not in orders_df.columns:
            orders_df["paid_at"] = ""
        if prev_paid_by_order and "order_key" in orders_df.columns:
            paid_vals: list[bool] = []
            paid_at_vals: list[str] = []
            for ok, cur_paid, cur_at in zip(
                orders_df["order_key"].astype(str).str.strip().tolist(),
                orders_df["paid"].tolist(),
                orders_df["paid_at"].tolist(),
                strict=False,
            ):
                if ok in prev_paid_by_order:
                    p, p_at = prev_paid_by_order[ok]
                    paid_vals.append(bool(p))
                    paid_at_vals.append(p_at)
                else:
                    paid_vals.append(bool(cur_paid))
                    paid_at_vals.append("" if pd.isna(cur_at) else str(cur_at))
            orders_df["paid"] = paid_vals
            orders_df["paid_at"] = paid_at_vals
    for r in dataframe_to_rows(orders_df, index=False, header=True):
        ws_orders.append(r)

    # 파일별 요약(기존 '대시보드' 성격의 표)
    ws_files = wb.create_sheet("파일별")
    for r in dataframe_to_rows(dashboard_df, index=False, header=True):
        ws_files.append(r)
    ws_files.freeze_panes = "A2"
    ws_files.auto_filter.ref = f"A1:C{ws_files.max_row}"
    ws_files.column_dimensions["A"].width = 34
    ws_files.column_dimensions["B"].width = 10
    ws_files.column_dimensions["C"].width = 22

    # 스타일 기본
    _apply_sheet_base_style(ws_items)
    _apply_sheet_base_style(ws_orders)
    _apply_sheet_base_style(ws_files)

    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(color="FFFFFF", bold=True)
    header_align = Alignment(vertical="center")
    for ws in (ws_files, ws_orders, ws_items):
        ws.freeze_panes = "A2"
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align

    for cell in ws_files["B"][1:]:
        cell.alignment = Alignment(horizontal="right")
    for cell in ws_files["C"][1:]:
        cell.alignment = Alignment(horizontal="left")

    # --- Dark, card-based dashboard (similar vibe to reference image) ---
    _apply_dark_dashboard_base(ws_dash)
    ws_dash.column_dimensions["A"].width = 22
    ws_dash.column_dimensions["B"].width = 14
    ws_dash.column_dimensions["C"].width = 2
    ws_dash.column_dimensions["D"].width = 22
    ws_dash.column_dimensions["E"].width = 34
    ws_dash.column_dimensions["F"].width = 14

    # Title
    ws_dash["A1"] = "대시보드"
    ws_dash["A1"].font = Font(bold=True, size=26, color="FFFFFF", name="Malgun Gothic")
    ws_dash.merge_cells("A1:F1")
    ws_dash["A1"].alignment = Alignment(horizontal="center", vertical="center")

    # KPIs (computed snapshot)
    total_orders = int(len(orders_df)) if not orders_df.empty else 0
    total_items = int(len(items_df)) if not items_df.empty else 0
    sold_items = int((items_df["sold"] == True).sum()) if (not items_df.empty and "sold" in items_df.columns) else 0
    unsold_items = int(total_items - sold_items)

    # Cards
    _card(ws_dash, "A3:B9", title_cell="A3", title="KPI", accent_rgb="10B981")  # emerald
    ws_dash["A5"] = "주문"
    ws_dash["B5"] = total_orders
    ws_dash["A6"] = "품목"
    ws_dash["B6"] = total_items
    ws_dash["A7"] = "판매완료"
    ws_dash["B7"] = sold_items
    ws_dash["A8"] = "미판매"
    ws_dash["B8"] = unsold_items
    for rr in range(5, 9):
        ws_dash[f"A{rr}"].font = Font(bold=True, color="E5E7EB", name="Malgun Gothic")
        ws_dash[f"B{rr}"].font = Font(bold=True, color="FFFFFF", name="Malgun Gothic")
        ws_dash[f"B{rr}"].number_format = "#,##0"
        ws_dash[f"B{rr}"].alignment = Alignment(horizontal="right", vertical="center")

    _card(ws_dash, "D3:E9", title_cell="D3", title="판매 현황", accent_rgb="F59E0B")  # amber
    ws_dash["D6"] = "판매완료"
    ws_dash["E6"] = sold_items
    ws_dash["D7"] = "미판매"
    ws_dash["E7"] = unsold_items
    for rr in (6, 7):
        ws_dash[f"D{rr}"].font = Font(bold=True, color="E5E7EB", name="Malgun Gothic")
        ws_dash[f"E{rr}"].font = Font(bold=True, color="FFFFFF", name="Malgun Gothic")
        ws_dash[f"E{rr}"].number_format = "#,##0"
        ws_dash[f"E{rr}"].alignment = Alignment(horizontal="right", vertical="center")

    _card(ws_dash, "A11:B22", title_cell="A11", title="배송방법별 주문", accent_rgb="60A5FA")  # blue
    ws_dash["A13"] = "배송"
    ws_dash["B13"] = "건수"
    ws_dash["A13"].font = Font(bold=True, color="FFFFFF", name="Malgun Gothic")
    ws_dash["B13"].font = Font(bold=True, color="FFFFFF", name="Malgun Gothic")

    ship_counts = (
        orders_df["ship_method"].map(_normalize_ship_method).fillna("").astype(str).str.strip().value_counts()
        if (not orders_df.empty and "ship_method" in orders_df.columns)
        else pd.Series(dtype=int)
    )
    r = 14
    for method, cnt in ship_counts.items():
        if r > 22:
            break
        ws_dash.cell(row=r, column=1, value=method if method else "(빈값)")
        ws_dash.cell(row=r, column=2, value=int(cnt))
        ws_dash.cell(row=r, column=2).number_format = "#,##0"
        ws_dash.cell(row=r, column=2).alignment = Alignment(horizontal="right", vertical="center")
        r += 1
    if r == 14:
        ws_dash["A14"] = "(데이터 없음)"
        ws_dash["B14"] = 0

    _card(ws_dash, "D11:F55", title_cell="D11", title="만들어야 하는 제품 (미판매)", accent_rgb="A78BFA")  # purple
    ws_dash["D13"] = "제품"
    ws_dash["F13"] = "수량"
    ws_dash["D13"].font = Font(bold=True, color="FFFFFF", name="Malgun Gothic")
    ws_dash["F13"].font = Font(bold=True, color="FFFFFF", name="Malgun Gothic")

    if not items_df.empty and {"product", "qty", "sold"}.issubset(set(items_df.columns)):
        need = items_df[items_df["sold"].astype(bool) == False].copy()
        qty_s = pd.to_numeric(need["qty"], errors="coerce").fillna(0)
        prod_sum = (
            need.assign(_qty=qty_s, _p=need["product"].fillna("").astype(str).str.strip().replace("", "(빈값)"))
            .groupby("_p")["_qty"]
            .sum()
            .sort_values(ascending=False)
        )
    elif not items_df.empty and {"product", "qty"}.issubset(set(items_df.columns)):
        qty_s = pd.to_numeric(items_df["qty"], errors="coerce").fillna(0)
        prod_sum = (
            items_df.assign(_qty=qty_s, _p=items_df["product"].fillna("").astype(str).str.strip().replace("", "(빈값)"))
            .groupby("_p")["_qty"]
            .sum()
            .sort_values(ascending=False)
        )
    else:
        prod_sum = pd.Series(dtype=float)

    rr = 14
    for prod, cnt in prod_sum.items():
        if rr > 55:
            break
        ws_dash.cell(row=rr, column=4, value=str(prod))
        ws_dash.cell(row=rr, column=6, value=float(cnt))
        ws_dash.cell(row=rr, column=6).number_format = "#,##0"
        ws_dash.cell(row=rr, column=6).alignment = Alignment(horizontal="right", vertical="center")
        rr += 1

    # prices 시트(제품 가격표)
    ws_prices = wb.create_sheet("prices")
    if prices_df.empty:
        prices_df = pd.DataFrame([{"product": "", "unit_price": 0}], columns=["product", "unit_price"])
    for r in dataframe_to_rows(prices_df, index=False, header=True):
        ws_prices.append(r)
    _apply_sheet_base_style(ws_prices)
    ws_prices.freeze_panes = "A2"
    ws_prices.column_dimensions["A"].width = 28
    ws_prices.column_dimensions["B"].width = 12
    for cell in ws_prices[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    # 정산 시트(月별, 출고예정일 기준 / 직납 vs 택배 / 가격표 매칭 / 입금)
    ws_settle = wb.create_sheet("정산")
    _apply_sheet_base_style(ws_settle)
    ws_settle["A1"] = "정산 (월별 · 출고예정일 기준)"
    ws_settle["A1"].font = Font(bold=True, size=16)
    ws_settle.merge_cells("A1:H1")
    ws_settle["A1"].alignment = Alignment(horizontal="left", vertical="center")

    # assemble settlement dataframe
    if orders_df.empty or items_df.empty:
        settle_df = pd.DataFrame(
            columns=["월", "직납건수", "택배건수", "주문건수", "총수량", "총금액", "입금완료금액", "미입금금액"]
        )
    else:
        o = orders_df.copy()
        o["month"] = o.get("outbound_due_raw", "").map(_month_key_from_outbound_due)
        o["ship_norm"] = o.get("ship_method", "").map(_normalize_ship_method)
        o["paid_bool"] = o.get("paid", False).astype(bool)

        i = items_df.copy()
        i["month"] = i.get("outbound_due_raw", "").map(_month_key_from_outbound_due)
        i["ship_norm"] = i.get("ship_method", "").map(_normalize_ship_method)
        # price map
        price_map = {}
        if not prices_df.empty:
            price_map = dict(
                zip(
                    prices_df["product"].fillna("").astype(str).str.strip().tolist(),
                    pd.to_numeric(prices_df["unit_price"], errors="coerce").fillna(0).tolist(),
                    strict=False,
                )
            )
        i["unit_price"] = i.get("product", "").fillna("").astype(str).str.strip().map(price_map).fillna(0)
        qty_num = pd.to_numeric(i.get("qty", 0), errors="coerce").fillna(0)
        i["qty_num"] = qty_num
        i["amount"] = i["unit_price"] * i["qty_num"]

        # join paid status to items by order_key
        paid_map = dict(zip(o["order_key"].astype(str).str.strip(), o["paid_bool"].tolist(), strict=False))
        i["paid_bool"] = i.get("order_key", "").astype(str).str.strip().map(paid_map).fillna(False)

        def _is_direct(s: str) -> bool:
            return str(s).strip() == "직접"

        agg = []
        months = sorted(set(m for m in o["month"].tolist() if m) | set(m for m in i["month"].tolist() if m))
        for m in months:
            om = o[o["month"] == m]
            im = i[i["month"] == m]
            direct_cnt = int(sum(_is_direct(x) for x in om["ship_norm"].tolist()))
            parcel_cnt = int(len(om) - direct_cnt)
            order_cnt = int(len(om))
            total_qty = float(im["qty_num"].sum()) if not im.empty else 0.0
            total_amt = float(im["amount"].sum()) if not im.empty else 0.0
            paid_amt = float(im[im["paid_bool"] == True]["amount"].sum()) if not im.empty else 0.0
            unpaid_amt = float(total_amt - paid_amt)
            agg.append(
                {
                    "월": m,
                    "직납건수": direct_cnt,
                    "택배건수": parcel_cnt,
                    "주문건수": order_cnt,
                    "총수량": total_qty,
                    "총금액": total_amt,
                    "입금완료금액": paid_amt,
                    "미입금금액": unpaid_amt,
                }
            )
        settle_df = pd.DataFrame(agg)

    start_row = 3
    headers = list(settle_df.columns)
    for c, h in enumerate(headers, start=1):
        cell = ws_settle.cell(row=start_row, column=c, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
    for r_idx, row in enumerate(settle_df.itertuples(index=False), start=start_row + 1):
        for c_idx, v in enumerate(row, start=1):
            ws_settle.cell(row=r_idx, column=c_idx, value=v)

    # formats
    money_cols = {"총금액", "입금완료금액", "미입금금액"}
    for c, h in enumerate(headers, start=1):
        col_letter = ws_settle.cell(row=start_row, column=c).column_letter
        ws_settle.column_dimensions[col_letter].width = 14 if h in money_cols else 12
        if h in money_cols:
            for rr2 in range(start_row + 1, start_row + 1 + len(settle_df)):
                ws_settle.cell(row=rr2, column=c).number_format = "#,##0"

    ws_settle.freeze_panes = f"A{start_row+1}"

    if not items_df.empty and "sold" in items_df.columns:
        sold_col_idx = list(items_df.columns).index("sold") + 1
        sold_col_letter = ws_items.cell(row=1, column=sold_col_idx).column_letter
        last_col_letter = ws_items.cell(row=1, column=ws_items.max_column).column_letter
        last_row = ws_items.max_row
        formula = f"=(${sold_col_letter}2=TRUE)"
        # 판매완료 표시(연한 빨강)
        gray_fill = PatternFill("solid", fgColor="FEE2E2")  # red-100
        ws_items.conditional_formatting.add(
            f"A2:{last_col_letter}{last_row}",
            FormulaRule(formula=[formula], fill=gray_fill),
        )

    ws_meta = wb.create_sheet("meta")
    ws_meta.append(["generated_at", datetime.now().isoformat(timespec="seconds")])
    ws_meta.append(["order_list_dir", os.path.abspath(order_list_dir)])
    ws_meta.append(["output_path", os.path.abspath(output_path)])

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    out_dir = os.path.dirname(output_path) or "."
    base = os.path.basename(output_path)
    tmp_path = os.path.join(out_dir, f".{base}.tmp")
    pending_path = os.path.join(out_dir, f"{base}.pending.xlsx")

    wb.save(tmp_path)
    try:
        os.replace(tmp_path, output_path)
        try:
            if os.path.exists(pending_path):
                os.remove(pending_path)
        except OSError:
            pass
    except PermissionError:
        os.replace(tmp_path, pending_path)

