"""
excel_reader.py
Lee el Excel de lista de precios y devuelve datos estructurados por categoría.
"""

import os
import json
import openpyxl


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CATEGORY_FILE = os.path.join(BASE_DIR, "category_names.json")

# Carga el mapa de prefijos → nombres de categoría
def load_category_names():
    if os.path.exists(CATEGORY_FILE):
        with open(CATEGORY_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_category_names(mapping: dict):
    with open(CATEGORY_FILE, "w", encoding="utf-8") as f:
        json.dump(mapping, f, ensure_ascii=False, indent=2)


def parse_price(value) -> float:
    """Convierte un valor de celda a float limpio."""
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    # Puede venir como string con coma decimal: "1.303,57"
    try:
        s = str(value).strip().replace(".", "").replace(",", ".")
        return float(s)
    except Exception:
        return 0.0


def format_price(value: float) -> str:
    """Formatea un precio como $ 1.300 (puntos como miles, sin centavos)."""
    rounded = int(round(value))
    # Formateo manual con puntos de miles
    s = f"{rounded:,}".replace(",", ".")
    return f"$ {s}"


def is_valid_price(value: float) -> bool:
    """Devuelve True si el precio es válido (no 0 ni -100)."""
    return value > 0 and abs(value + 100) > 0.01


def read_stock_codes(stock_filepath: str) -> set:
    """
    Lee el archivo de stock y devuelve un conjunto de códigos (str) que tienen stock > 0.
    """
    if not stock_filepath or not os.path.exists(stock_filepath):
        return None

    try:
        wb = openpyxl.load_workbook(stock_filepath, read_only=True, data_only=True)
        ws = wb.active

        # Buscar índices de columnas 'Código' y 'Stock' por si cambian de orden
        header = next(ws.iter_rows(max_row=1, values_only=True), None)
        if not header:
            wb.close()
            return set()

        col_code = -1
        col_stock = -1
        for idx, col_name in enumerate(header):
            if col_name:
                col_name_lower = str(col_name).strip().lower()
                if col_name_lower in ("código", "codigo"):
                    col_code = idx
                elif col_name_lower == "stock":
                    col_stock = idx

        if col_code == -1 or col_stock == -1:
            col_code = 0
            col_stock = 3

        stock_codes = set()
        for row in ws.iter_rows(min_row=2, values_only=True):
            if len(row) <= max(col_code, col_stock):
                continue
            code = row[col_code]
            stock_val = row[col_stock]

            if not code:
                continue

            code_str = str(code).strip()

            # Convertir stock a número
            try:
                # El stock puede venir con comas o puntos si se leyó como string
                if isinstance(stock_val, (int, float)):
                    val = float(stock_val)
                else:
                    s_val = str(stock_val).strip().replace(".", "").replace(",", ".")
                    val = float(s_val) if s_val else 0.0
            except Exception:
                val = 0.0

            if val > 0:
                stock_codes.add(code_str)

        wb.close()
        return stock_codes
    except Exception as e:
        print(f"Error al leer stock: {e}")
        return set()


def read_excel(filepath: str, lista: int, stock_codes: set = None) -> dict:
    """
    Lee el Excel y devuelve un dict:
      {
        "prefix_01": {
          "name": "Bebidas",
          "prefix": "01",
          "products": [
            {"name": "COCA COLA LIGHT X 600cc", "price": "$ 2.300"},
            ...
          ]
        },
        ...
      }
    lista: 1 → Lista 1 (col índice 10), 2 → Lista 2 (col índice 12)
    """
    col_price = 10 if lista == 1 else 12  # 0-indexed en values_only

    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active

    category_map = load_category_names()
    categories = {}  # prefix -> {"name": ..., "prefix": ..., "products": [...]}
    unknown_prefixes = set()

    for row in ws.iter_rows(min_row=2, values_only=True):
        code = row[1]
        name = row[2]
        price_raw = row[col_price]

        if not code or not name:
            continue

        code_str = str(code).strip()
        if "-" not in code_str:
            continue

        prefix = code_str.split("-")[0]
        price_val = parse_price(price_raw)

        # Omitir productos sin precio válido
        if not is_valid_price(price_val):
            continue

        # Omitir si se está filtrando por stock y el producto no tiene stock
        if stock_codes is not None and code_str not in stock_codes:
            continue

        category_key = f"prefix_{prefix}"
        if category_key not in categories:
            cat_name = category_map.get(prefix, f"Categoría {prefix}")
            if prefix not in category_map:
                unknown_prefixes.add(prefix)
            categories[category_key] = {
                "name": cat_name,
                "prefix": prefix,
                "products": []
            }

        categories[category_key]["products"].append({
            "name": str(name).strip(),
            "price": format_price(price_val)
        })

    wb.close()

    # Ordenar productos alfabéticamente dentro de cada categoría
    for cat in categories.values():
        cat["products"].sort(key=lambda p: p["name"].upper())

    # Ordenar categorías por prefijo numérico
    sorted_cats = dict(
        sorted(categories.items(), key=lambda x: (len(x[1]["prefix"]), x[1]["prefix"]))
    )

    return sorted_cats, list(unknown_prefixes)
