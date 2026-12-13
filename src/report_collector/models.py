from dataclasses import dataclass
from datetime import date


@dataclass
class Sale:
    order_id: str
    date: date
    customer: str | None
    product: str
    category: str | None
    quantity: int
    unit_price: float
    discount: float
    total: float | None
    seller: str | None
    region: str | None
