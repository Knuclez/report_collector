import re
import unicodedata

def normalize_header(value) -> str:
    """'N° Pedido' -> 'n pedido', 'Región' -> 'region', 'precio_unit' -> 'precio unit'."""
    text = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode()
    text = re.sub(r"[^a-z0-9]+", " ", text.lower())
    return text.strip()