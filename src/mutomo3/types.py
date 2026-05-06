from __future__ import annotations

from dataclasses import dataclass
from typing import Optional


@dataclass(frozen=True)
class OrderHeader:
    source_file: str
    source_sheet: str
    row_number: int

    outbound_due_raw: str
    order_no: str
    recipient: str
    purchase_date_raw: str
    ship_method: str
    address: str
    phone: str
    ship_request: str


@dataclass(frozen=True)
class OrderItem:
    source_file: str
    source_sheet: str
    row_number: int
    order_key: str
    order_no: str

    product: str
    size: str
    bookshelf_color: str
    leg_color: str
    options_raw: str
    qty: int

    sold: bool = False
    sold_at: Optional[str] = None

