from __future__ import annotations

import os
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


def make_search_template(output_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Search"

    ws["A1"] = "이름 검색"
    ws["A1"].font = Font(bold=True, size=16)

    ws["A3"] = "검색어(받는분)"
    ws["A3"].font = Font(bold=True)
    ws["B3"] = ""
    ws["B3"].fill = PatternFill("solid", fgColor="FFF7ED")
    ws["B3"].alignment = Alignment(horizontal="left")
    ws["B3"].font = Font(bold=True)

    ws["D3"] = "매크로"
    ws["E3"] = "Alt+F8 → SearchOrders 실행"
    ws["D3"].font = Font(bold=True, color="FFFFFF")
    ws["D3"].fill = PatternFill("solid", fgColor="111827")

    ws["A5"] = "검색 결과(카드형 3열 적층)"
    ws["A5"].font = Font(bold=True)

    ws["A7"] = "이 영역은 매크로가 자동으로 채웁니다."
    ws["A7"].font = Font(color="6B7280")

    for col, w in [
        ("A", 18),
        ("B", 28),
        ("C", 2),
        ("D", 10),
        ("E", 28),
        ("F", 2),
        ("G", 10),
        ("H", 28),
    ]:
        ws.column_dimensions[col].width = w

    ws2 = wb.create_sheet("Info")
    ws2["A1"] = "이 파일은 'output/master.xlsx'를 읽어서 검색 결과를 카드형으로 보여주는 템플릿입니다."
    ws2["A2"] = "VBA 모듈(excel/SearchDashboard.bas)을 이 파일에 가져오기 후 사용하세요."
    ws2["A3"] = f"생성시각: {datetime.now().isoformat(timespec='seconds')}"

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)

