from datetime import date, datetime


def parse_text(v) -> str:
    """'  Ana   Gutiérrez ' -> 'Ana Gutiérrez'."""
    return " ".join(str(v).split())


def parse_name(v) -> str:
    """'ANA GUTIÉRREZ ' -> 'Ana Gutiérrez'."""
    return parse_text(v).title()


def parse_product(v) -> str:
    """'DETERGENTE 3KG' -> 'Detergente 3kg'."""
    return parse_text(v).capitalize()


def parse_date(v) -> date:
    """datetime, 'dd/mm/yyyy' o 'yyyy-mm-dd' -> date."""
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    text = str(v).strip()
    fmt = "%d/%m/%Y" if "/" in text else "%Y-%m-%d"
    return datetime.strptime(text, fmt).date()


def parse_number(v) -> float:
    """4.33, 6 o '$ 1,39' -> float."""
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace("$", "").replace(",", ".").strip())


def parse_quantity(v) -> int:
    """21 o '18' -> int. Rechaza decimales como 2.5."""
    number = parse_number(v)
    if not number.is_integer():
        raise ValueError(f"cantidad no entera: {v!r}")
    return int(number)


def parse_discount(v) -> float:
    """0.15, 0 o '15%' -> 0.15."""
    if isinstance(v, str) and "%" in v:
        return parse_number(v.replace("%", "")) / 100
    return parse_number(v)


PARSERS = {
    "order_id":   parse_text,
    "date":       parse_date,
    "customer":   parse_name,
    "product":    parse_product,
    "category":   parse_text,
    "quantity":   parse_quantity,
    "unit_price": parse_number,
    "discount":   parse_discount,
    "total":      parse_number,
    "seller":     parse_name,
    "region":     parse_name,
}
