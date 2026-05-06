from __future__ import annotations

import os
from datetime import date

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows


def make_shipping_list(master_path: str, output_path: str) -> None:
    """
    간단 출고 리스트 생성.
    - orders 시트에서 ship_method 기준으로 시트 분리
    - '오늘' 판별은 보수적으로 처리(프로젝트별 규칙이 다를 수 있어 일단 전체를 내보냄)
    """
    orders_df = pd.read_excel(master_path, sheet_name="orders", engine="openpyxl")
    if orders_df.empty:
        raise ValueError("master.xlsx orders 시트가 비어있습니다.")

    wb = Workbook()
    ws_all = wb.active
    ws_all.title = "ALL"
    for r in dataframe_to_rows(orders_df, index=False, header=True):
        ws_all.append(r)

    if "ship_method" in orders_df.columns:
        for method in sorted(set(str(x).strip() for x in orders_df["ship_method"].fillna("").tolist() if str(x).strip())):
            ws = wb.create_sheet(method[:31])
            sub = orders_df[orders_df["ship_method"].fillna("").astype(str).str.strip() == method]
            for r in dataframe_to_rows(sub, index=False, header=True):
                ws.append(r)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)

