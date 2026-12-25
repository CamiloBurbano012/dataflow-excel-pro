"""
Genera 12 archivos CSV/Excel "sucios" (datos 100 % ficticios) en ./input/
para grabar un demo antes/despues de consolidacion y limpieza de datos.
"""

from __future__ import annotations

import random
from pathlib import Path
import pandas as pd

INPUT_DIR = Path(__file__).parent / "input"

VENDORS = [
    "Distribuidora Norte",
    "distribuidora norte ",
    "TechParts SAS",
    "TECHPARTS S.A.S.",
    "Soluciones Beta",
    "  soluciones beta",
    "ElectroSur",
    "electrosur ",
]

CATEGORIES = [
    "Componentes",
    "componentes ",
    "Herramientas",
    "HERRAMIENTAS",
    "Repuestos",
    "Servicio Tecnico",
    "servicio técnico",
]

PRODUCTS = [
    ("Resistencia SMD 10k", 25.0),
    ("Fuente 12V 5A", 18.5),
    ("Multimetro Digital", 42.0),
    ("Kit Cautin Pro", 35.0),
    ("Capacitor 470uF", 6.5),
    ("Modulo ESP32-WROOM", 9.8),
    ("Sensor Ultrasonico", 4.2),
    ("Conector USB-C", 3.1),
    ("Diagnostico Placa", 30.0),
    ("Soldadura Estano 500g", 22.0),
]

DATE_FORMATS = [
    "%Y-%m-%d",
    "%d/%m/%Y",
    "%m-%d-%Y",
    "%d-%b-%Y",
]


def format_dirty_amount(value: float, rng: random.Random) -> str:
    style = rng.choice(["plain", "usd_prefix", "dollar_comma", "eu_style", "spaces"])
    if style == "plain":
        return f"{value:.2f}"
    if style == "usd_prefix":
        return f"USD {value:.2f}"
    if style == "dollar_comma":
        return f"${value:,.2f}"
    if style == "eu_style":
        return f"{value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"  $ {value:.2f}  "


def build_month_rows(month: int, rng: random.Random) -> list[dict]:
    rows: list[dict] = []
    num_rows = rng.randint(18, 28)

    for idx in range(num_rows):
        day = rng.randint(1, 28)
        date_str = f"2026-{month:02d}-{day:02d}"
        date_obj = pd.Timestamp(date_str)
        dirty_date = date_obj.strftime(rng.choice(DATE_FORMATS))

        product, base_price = rng.choice(PRODUCTS)
        qty = rng.randint(1, 15)
        unit_price = round(base_price * rng.uniform(0.9, 1.15), 2)
        total = round(qty * unit_price, 2)

        row = {
            "Fecha": dirty_date,
            "Cliente": rng.choice(VENDORS),
            "Categoria": rng.choice(CATEGORIES),
            "Producto": f" {product} " if rng.random() < 0.35 else product,
            "Cantidad": str(qty),
            "Precio_Unitario": format_dirty_amount(unit_price, rng),
            "Total": format_dirty_amount(total, rng),
            "Factura": f"INV-2026-{month:02d}{idx:03d}",
        }

        # Inyectar duplicados exactos o casi exactos
        rows.append(row)
        if rng.random() < 0.12:
            rows.append(dict(row))

    # Inyectar anomalias realistas para demostrar auditoria
    rows.append(
        {
            "Fecha": "32/13/2026",
            "Cliente": "Cliente Sin Fecha",
            "Categoria": "Repuestos",
            "Producto": "Placa Madre",
            "Cantidad": "2",
            "Precio_Unitario": "$50.00",
            "Total": "$100.00",
            "Factura": f"INV-2026-{month:02d}ERR1",
        }
    )
    rows.append(
        {
            "Fecha": f"2026-{month:02d}-15",
            "Cliente": "ElectroSur",
            "Categoria": "Componentes",
            "Producto": "Modulo Relay",
            "Cantidad": "N/A",
            "Precio_Unitario": "por definir",
            "Total": "",
            "Factura": f"INV-2026-{month:02d}ERR2",
        }
    )
    rows.append(
        {
            "Fecha": f"2026-{month:02d}-20",
            "Cliente": "TechParts SAS",
            "Categoria": "Herramientas",
            "Producto": "Pinza Precision",
            "Cantidad": "5",
            "Precio_Unitario": "$10.00",
            "Total": "$99.00",  # Total inconsistente vs Cantidad * Precio
            "Factura": f"INV-2026-{month:02d}ERR3",
        }
    )
    return rows


def main() -> None:
    rng = random.Random(42)
    INPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Limpiar archivos previos si existen
    for old_file in INPUT_DIR.glob("*"):
        if old_file.is_file():
            old_file.unlink()

    months = [
        "ene", "feb", "mar", "abr", "may", "jun",
        "jul", "ago", "sep", "oct", "nov", "dic",
    ]

    for month_num, month_name in enumerate(months, start=1):
        rows = build_month_rows(month_num, rng)
        df = pd.DataFrame(rows)

        # Mezclar nombres de columnas entre archivos (muy comun en la vida real)
        if month_num % 3 == 0:
            df = df.rename(
                columns={
                    "Fecha": "fecha_venta",
                    "Cliente": "vendor / cliente",
                    "Categoria": "categoría",
                    "Cantidad": "qty",
                    "Precio_Unitario": "unit price",
                    "Total": "monto_total",
                    "Factura": "nro_factura",
                }
            )
            out_path = INPUT_DIR / f"ventas_2026_{month_num:02d}_{month_name}.xlsx"
            df.to_excel(out_path, index=False)
        else:
            sep = ";" if month_num % 2 == 0 else ","
            out_path = INPUT_DIR / f"reporte_{month_name}_2026.csv"
            df.to_csv(out_path, index=False, sep=sep, encoding="utf-8-sig")

    print(f"Listo: 12 archivos desordenados creados en {INPUT_DIR}")


if __name__ == "__main__":
    main()
