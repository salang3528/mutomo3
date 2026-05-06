from __future__ import annotations

import os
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

    # 기존 master가 있으면 판매기록 보존
    prev_by_item, prev_by_order = _load_previous_sold_map(output_path)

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
    ws_home = wb.active
    ws_home.title = "요약"

    ws_items = wb.create_sheet("items")
    for r in dataframe_to_rows(items_df, index=False, header=True):
        ws_items.append(r)

    ws_orders = wb.create_sheet("orders")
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

    # 진짜 대시보드(지표/차트)
    ws_dash = wb.create_sheet("대시보드")
    _apply_sheet_base_style(ws_dash)
    _apply_sheet_base_style(ws_home)
    _apply_sheet_base_style(ws_files)
    _apply_sheet_base_style(ws_items)
    _apply_sheet_base_style(ws_orders)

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

    # 요약(첫 시트) 채우기
    title_font = Font(bold=True, size=16)
    kpi_label_font = Font(bold=True, color="111827")
    kpi_val_font = Font(bold=True, size=14, color="111827")
    mono_num = "#,##0"
    fill_bg = PatternFill("solid", fgColor="F8FAFC")  # slate-50
    fill_card = PatternFill("solid", fgColor="FFFFFF")
    fill_soft = PatternFill("solid", fgColor="F1F5F9")  # slate-100

    generated_at = datetime.now().isoformat(timespec="seconds")
    total_orders = int(len(orders_df)) if not orders_df.empty else 0

    # items 건수/판매완료는 버튼으로 업데이트될 수 있으므로, 값이 아니라 Excel 수식으로 연결한다.
    # (파일을 다시 만들지 않아도 요약이 자동 갱신)
    items_last_row = max(ws_items.max_row, 2)
    items_cols = [c.value for c in ws_items[1]]
    try:
        sold_col_idx = items_cols.index("sold") + 1
        sold_col_letter = ws_items.cell(row=1, column=sold_col_idx).column_letter
    except ValueError:
        sold_col_letter = "A"

    ws_home["A1"] = "Mutomo3 주문 마스터"
    ws_home["A1"].font = title_font
    ws_home.merge_cells("A1:B1")
    ws_home["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_home["A1"].fill = fill_soft
    ws_home.row_dimensions[1].height = 28
    ws_home["A3"] = "생성시각"
    ws_home["B3"] = generated_at
    ws_home["A4"] = "주문 건수"
    ws_home["B4"] = total_orders
    ws_home["A5"] = "품목 건수"
    ws_home["B5"] = f"=MAX(0,COUNTA(items!A:A)-1)"
    ws_home["A6"] = "판매완료 품목"
    ws_home["B6"] = f'=COUNTIF(items!{sold_col_letter}2:{sold_col_letter}{items_last_row},TRUE)'
    ws_home["A7"] = "미판매 품목"
    ws_home["B7"] = "=B5-B6"
    for r in range(3, 8):
        ws_home[f"A{r}"].font = kpi_label_font
        ws_home[f"B{r}"].font = kpi_val_font
        ws_home[f"B{r}"].number_format = mono_num
    ws_home.column_dimensions["A"].width = 18
    ws_home.column_dimensions["B"].width = 32
    _box(ws_home, "A3:B7", fill=fill_card)

    ws_home["A9"] = "빠른 이동"
    ws_home["A9"].font = Font(bold=True)
    ws_home["A10"] = "대시보드 →"
    ws_home["B10"] = "=HYPERLINK(\"#'대시보드'!A1\",\"대시보드\")"
    ws_home["A11"] = "품목(items) →"
    ws_home["B11"] = "=HYPERLINK(\"#'items'!A1\",\"items\")"
    ws_home["A12"] = "주문(orders) →"
    ws_home["B12"] = "=HYPERLINK(\"#'orders'!A1\",\"orders\")"
    ws_home["A13"] = "파일별 →"
    ws_home["B13"] = "=HYPERLINK(\"#'파일별'!A1\",\"파일별\")"

    # 대시보드 시트 채우기(진짜 대시보드: KPI + 판매현황 + 배송현황 + Top 목록)
    ws_dash["A1"] = "대시보드"
    ws_dash["A1"].font = title_font
    ws_dash.merge_cells("A1:F1")
    ws_dash["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws_dash["A1"].fill = fill_soft
    ws_dash.row_dimensions[1].height = 28
    # 레이아웃: A열 영역(요약표들) + E열 영역(만들어야 하는 제품 표)
    ws_dash.column_dimensions["A"].width = 20
    ws_dash.column_dimensions["B"].width = 14
    ws_dash.column_dimensions["C"].width = 2
    ws_dash.column_dimensions["D"].width = 2
    ws_dash.column_dimensions["E"].width = 30
    ws_dash.column_dimensions["F"].width = 14

    # KPI (A열에 세로로)
    ws_dash["A3"] = "KPI"
    ws_dash["A3"].font = Font(bold=True)
    ws_dash["A3"].fill = fill_bg
    ws_dash["A3"].alignment = Alignment(horizontal="left")
    total_items = int(len(items_df)) if not items_df.empty else 0
    sold_items = int((items_df["sold"] == True).sum()) if (not items_df.empty and "sold" in items_df.columns) else 0
    unsold_items = int(total_items - sold_items)
    kpi_rows = [
        ("주문 건수", total_orders),
        ("품목 건수", total_items),
        ("판매완료 품목", sold_items),
        ("미판매 품목", unsold_items),
    ]
    r0 = 4
    for i, (k, v) in enumerate(kpi_rows):
        rr = r0 + i
        ws_dash.cell(row=rr, column=1, value=k).font = kpi_label_font
        ws_dash.cell(row=rr, column=2, value=int(v)).font = kpi_val_font
        ws_dash.cell(row=rr, column=2).number_format = mono_num
        ws_dash.cell(row=rr, column=1).alignment = Alignment(vertical="center")
        ws_dash.cell(row=rr, column=2).alignment = Alignment(horizontal="right", vertical="center")
    _box(ws_dash, "A4:B7", fill=fill_card)

    # 판매 현황(표만, 차트 제거) - A열 아래로 이어서
    ws_dash["A9"] = "판매 현황"
    ws_dash["A9"].font = Font(bold=True)
    ws_dash["A9"].fill = fill_bg
    ws_dash["A10"] = "구분"
    ws_dash["B10"] = "건수"
    for cell in (ws_dash["A10"], ws_dash["B10"]):
        cell.font = header_font
        cell.fill = header_fill
    ws_dash["A11"] = "판매완료"
    ws_dash["B11"] = int(sold_items)
    ws_dash["A12"] = "미판매"
    ws_dash["B12"] = int(unsold_items)
    ws_dash["B11"].number_format = mono_num
    ws_dash["B12"].number_format = mono_num
    _box(ws_dash, "A10:B12", fill=fill_card)

    # 배송방법별 주문(표만, 차트 제거) - A열 아래로 이어서
    ws_dash["A14"] = "배송방법별 주문"
    ws_dash["A14"].font = Font(bold=True)
    ws_dash["A14"].fill = fill_bg
    ws_dash["A15"] = "배송방법"
    ws_dash["B15"] = "건수"
    for cell in (ws_dash["A15"], ws_dash["B15"]):
        cell.font = header_font
        cell.fill = header_fill

    ship_counts = (
        orders_df["ship_method"].map(_normalize_ship_method).fillna("").astype(str).str.strip().value_counts()
        if (not orders_df.empty and "ship_method" in orders_df.columns)
        else pd.Series(dtype=int)
    )
    row = 16
    for method, cnt in ship_counts.items():
        ws_dash.cell(row=row, column=1, value=method if method else "(빈값)")
        ws_dash.cell(row=row, column=2, value=int(cnt))
        ws_dash.cell(row=row, column=2).number_format = mono_num
        row += 1
    if row == 16:
        ws_dash.cell(row=row, column=1, value="(데이터 없음)")
        ws_dash.cell(row=row, column=2, value=0)
        row += 1
    _box(ws_dash, f"A15:B{row-1}", fill=fill_card)

    # 만들어야 하는 제품: Top 제한 없이 전체 (E열에 배치)
    ws_dash["E3"] = "만들어야 하는 제품 (미판매, 수량)"
    ws_dash["E3"].font = Font(bold=True)
    ws_dash["E3"].fill = fill_bg
    ws_dash["E4"] = "품목"
    ws_dash["F4"] = "수량"
    for cell in (ws_dash["E4"], ws_dash["F4"]):
        cell.font = header_font
        cell.fill = header_fill
    if not items_df.empty and {"product", "qty", "sold"}.issubset(set(items_df.columns)):
        need = items_df[items_df["sold"].astype(bool) == False].copy()
        qty_s = pd.to_numeric(need["qty"], errors="coerce").fillna(0)
        top_prod = (
            need.assign(_qty=qty_s, _p=need["product"].fillna("").astype(str).str.strip().replace("", "(빈값)"))
            .groupby("_p")["_qty"]
            .sum()
            .sort_values(ascending=False)
        )
    elif not items_df.empty and {"product", "qty"}.issubset(set(items_df.columns)):
        qty_s = pd.to_numeric(items_df["qty"], errors="coerce").fillna(0)
        top_prod = (
            items_df.assign(_qty=qty_s, _p=items_df["product"].fillna("").astype(str).str.strip().replace("", "(빈값)"))
            .groupby("_p")["_qty"]
            .sum()
            .sort_values(ascending=False)
        )
    else:
        top_prod = pd.Series(dtype=float)
    rr = 5
    for prod, cnt in top_prod.items():
        ws_dash.cell(row=rr, column=5, value=prod)
        ws_dash.cell(row=rr, column=6, value=float(cnt))
        ws_dash.cell(row=rr, column=6).number_format = mono_num
        rr += 1
    _box(ws_dash, f"E4:F{max(rr-1, 4)}", fill=fill_card)
    try:
        t2 = Table(displayName="NeedAllProducts", ref=f"E4:F{max(rr-1, 4)}")
        t2.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showColumnStripes=False)
        ws_dash.add_table(t2)
    except Exception:
        pass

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

