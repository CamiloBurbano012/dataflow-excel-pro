"""
Consolidador y limpiador automatico de multiples archivos CSV / Excel (.xlsx).

Expone `consolidate_sources()` para uso desde CLI y desde la interfaz web Streamlit.
Genera un reporte Excel ejecutivo con 3 hojas:
  1. Resumen_Ejecutivo (KPIs + tablas por cliente y mes + grafico de barras)
  2. Datos_Limpios (base consolidada, deduplicada y estandarizada)
  3. Auditoria_Errores (filas rechazadas, corregidas o duplicadas)
"""

from __future__ import annotations

import io
import re
import unicodedata
from pathlib import Path
from typing import Optional

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_FILE = OUTPUT_DIR / "Reporte_Consolidado.xlsx"

COLUMN_ALIASES = {
    "fecha": "Fecha",
    "fecha_venta": "Fecha",
    "date": "Fecha",
    "cliente": "Cliente",
    "vendor / cliente": "Cliente",
    "vendor": "Cliente",
    "categoria": "Categoria",
    "categoría": "Categoria",
    "category": "Categoria",
    "producto": "Producto",
    "product": "Producto",
    "cantidad": "Cantidad",
    "qty": "Cantidad",
    "precio_unitario": "Precio_Unitario",
    "unit price": "Precio_Unitario",
    "precio": "Precio_Unitario",
    "total": "Total",
    "monto_total": "Total",
    "amount": "Total",
    "factura": "Factura",
    "nro_factura": "Factura",
    "invoice": "Factura",
}

CANONICAL_COLUMNS = [
    "Fecha",
    "Cliente",
    "Categoria",
    "Producto",
    "Cantidad",
    "Precio_Unitario",
    "Total",
    "Factura",
]

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
KPI_FILL = PatternFill(start_color="EEF3FA", end_color="EEF3FA", fill_type="solid")
ERROR_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
TITLE_FONT = Font(color="1F4E78", bold=True, size=16)
BOLD_FONT = Font(bold=True, size=11)


def strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def normalize_text(value: object) -> str:
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def normalize_vendor(value: object) -> str:
    text = normalize_text(value)
    if not text:
        return ""
    key = strip_accents(text).lower().replace(".", "")
    if "techparts" in key:
        return "TechParts SAS"
    if "distribuidora norte" in key:
        return "Distribuidora Norte"
    if "soluciones beta" in key:
        return "Soluciones Beta"
    if "electrosur" in key:
        return "ElectroSur"
    return text.title()


def normalize_category(value: object) -> str:
    text = normalize_text(value)
    if not text:
        return "Sin Categoria"
    key = strip_accents(text).lower()
    if "servicio" in key:
        return "Servicio Tecnico"
    return text.title()


def parse_amount(value: object) -> Optional[float]:
    if pd.isna(value):
        return None
    raw = str(value).strip()
    if not raw:
        return None
    raw = re.sub(r"(?i)usd|\$|€|cop|\s+", "", raw)
    if not raw:
        return None

    if "," in raw and "." in raw:
        if raw.rfind(",") > raw.rfind("."):
            raw = raw.replace(".", "").replace(",", ".")
        else:
            raw = raw.replace(",", "")
    elif "," in raw:
        parts = raw.split(",")
        if len(parts[-1]) in (1, 2):
            raw = raw.replace(",", ".")
        else:
            raw = raw.replace(",", "")

    try:
        return round(float(raw), 2)
    except ValueError:
        return None


def parse_date(value: object) -> Optional[pd.Timestamp]:
    if pd.isna(value):
        return None
    raw = normalize_text(value)
    if not raw:
        return None

    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m-%d-%Y", "%d-%b-%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return pd.to_datetime(raw, format=fmt, errors="raise")
        except (ValueError, TypeError):
            continue

    parsed = pd.to_datetime(raw, errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return None
    return parsed


def read_raw_table(filename: str, content: bytes) -> pd.DataFrame:
    """Lee un archivo CSV o Excel desde bytes sin asumir nombres de columnas."""
    suffix = Path(filename).suffix.lower()
    bio = io.BytesIO(content)
    if suffix == ".csv":
        try:
            return pd.read_csv(bio, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
        except UnicodeDecodeError:
            bio.seek(0)
            return pd.read_csv(bio, sep=None, engine="python", dtype=str, encoding="latin-1")
    return pd.read_excel(bio, dtype=str)


def load_source_bytes(filename: str, content: bytes) -> pd.DataFrame:
    """Carga un archivo CSV o Excel y lo mapea al esquema de ventas."""
    df = read_raw_table(filename, content)

    rename_map = {}
    for col in df.columns:
        key = str(col).strip().lower()
        canonical = COLUMN_ALIASES.get(key)
        if canonical:
            rename_map[col] = canonical
    df = df.rename(columns=rename_map)

    for col in CANONICAL_COLUMNS:
        if col not in df.columns:
            df[col] = None

    df = df[CANONICAL_COLUMNS].copy()
    df["Archivo_Origen"] = filename
    return df


def auto_fit_columns(ws, min_width: int = 12, max_width: int = 42) -> None:
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, min_width), max_width)


def style_table_header(ws, row_num: int, end_col: int) -> None:
    for col_idx in range(1, end_col + 1):
        cell = ws.cell(row=row_num, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def consolidate_sources(sources: list[tuple[str, bytes]]) -> tuple[bytes, dict]:
    """
    Procesa una lista de `(nombre_archivo, bytes)` y retorna:
      (excel_bytes, resumen_dict)
    """
    if not sources:
        raise ValueError("No se recibieron archivos para procesar.")

    clean_records: list[dict] = []
    audit_records: list[dict] = []
    seen_keys: set[tuple] = set()
    total_raw_rows = 0
    duplicate_count = 0

    for filename, content in sources:
        raw_df = load_source_bytes(filename, content)
        for idx, row in raw_df.iterrows():
            total_raw_rows += 1
            excel_row_num = idx + 2

            fecha = parse_date(row["Fecha"])
            cliente = normalize_vendor(row["Cliente"])
            categoria = normalize_category(row["Categoria"])
            producto = normalize_text(row["Producto"])
            cantidad = parse_amount(row["Cantidad"])
            precio = parse_amount(row["Precio_Unitario"])
            total = parse_amount(row["Total"])
            factura = normalize_text(row["Factura"]).upper()

            issues: list[str] = []
            if fecha is None:
                issues.append(f"Fecha invalida: '{row['Fecha']}'")
            if not cliente:
                issues.append("Cliente vacio")
            if cantidad is None or cantidad <= 0:
                issues.append(f"Cantidad invalida: '{row['Cantidad']}'")
            if precio is None or precio < 0:
                issues.append(f"Precio invalido: '{row['Precio_Unitario']}'")

            if issues:
                audit_records.append(
                    {
                        "Archivo_Origen": filename,
                        "Fila_Original": excel_row_num,
                        "Factura": factura or "N/A",
                        "Tipo": "RECHAZADA",
                        "Motivo": "; ".join(issues),
                        "Datos_Crudos": f"Fecha={row['Fecha']} | Cliente={row['Cliente']} | Cant={row['Cantidad']} | Total={row['Total']}",
                    }
                )
                continue

            expected_total = round(cantidad * precio, 2)
            if total is None:
                total = expected_total
                audit_records.append(
                    {
                        "Archivo_Origen": filename,
                        "Fila_Original": excel_row_num,
                        "Factura": factura or "N/A",
                        "Tipo": "CORREGIDA",
                        "Motivo": f"Total vacio; recalculado como {expected_total:.2f}",
                        "Datos_Crudos": f"Cant={cantidad} * Precio={precio}",
                    }
                )
            elif abs(total - expected_total) > 0.05:
                audit_records.append(
                    {
                        "Archivo_Origen": filename,
                        "Fila_Original": excel_row_num,
                        "Factura": factura or "N/A",
                        "Tipo": "CORREGIDA",
                        "Motivo": f"Discrepancia: venia {total:.2f}, se corrigio a {expected_total:.2f}",
                        "Datos_Crudos": f"Cant={cantidad} * Precio={precio} != Total={total}",
                    }
                )
                total = expected_total

            dedup_key = (factura, fecha.strftime("%Y-%m-%d"), cliente, producto, cantidad, total)
            if dedup_key in seen_keys:
                duplicate_count += 1
                audit_records.append(
                    {
                        "Archivo_Origen": filename,
                        "Fila_Original": excel_row_num,
                        "Factura": factura or "N/A",
                        "Tipo": "DUPLICADA",
                        "Motivo": "Registro duplicado eliminado automaticamente",
                        "Datos_Crudos": f"{cliente} | {producto} | {total:.2f}",
                    }
                )
                continue

            seen_keys.add(dedup_key)
            clean_records.append(
                {
                    "Fecha": fecha.date(),
                    "Mes": fecha.strftime("%Y-%m"),
                    "Factura": factura,
                    "Cliente": cliente,
                    "Categoria": categoria,
                    "Producto": producto,
                    "Cantidad": int(cantidad) if cantidad.is_integer() else cantidad,
                    "Precio_Unitario": precio,
                    "Total_USD": total,
                    "Archivo_Origen": filename,
                }
            )

    if clean_records:
        clean_df = pd.DataFrame(clean_records).sort_values(["Fecha", "Factura"]).reset_index(drop=True)
        by_vendor = (
            clean_df.groupby("Cliente", as_index=False)
            .agg(Operaciones=("Factura", "count"), Total_USD=("Total_USD", "sum"))
            .sort_values("Total_USD", ascending=False)
        )
        by_month = (
            clean_df.groupby("Mes", as_index=False)
            .agg(Operaciones=("Factura", "count"), Total_USD=("Total_USD", "sum"))
            .sort_values("Mes")
        )
    else:
        clean_df = pd.DataFrame(
            columns=["Fecha", "Mes", "Factura", "Cliente", "Categoria", "Producto", "Cantidad", "Precio_Unitario", "Total_USD", "Archivo_Origen"]
        )
        by_vendor = pd.DataFrame(columns=["Cliente", "Operaciones", "Total_USD"])
        by_month = pd.DataFrame(columns=["Mes", "Operaciones", "Total_USD"])

    audit_df = pd.DataFrame(
        audit_records,
        columns=["Archivo_Origen", "Fila_Original", "Factura", "Tipo", "Motivo", "Datos_Crudos"],
    )

    output_buffer = io.BytesIO()
    with pd.ExcelWriter(output_buffer, engine="openpyxl") as writer:
        clean_df.to_excel(writer, sheet_name="Datos_Limpios", index=False)
        audit_df.to_excel(writer, sheet_name="Auditoria_Errores", index=False)

        wb = writer.book
        ws_summary = wb.create_sheet(title="Resumen_Ejecutivo", index=0)
        ws_summary.views.sheetView[0].showGridLines = False

        ws_summary["A1"] = "REPORTE CONSOLIDADO DE VENTAS (DEMO AUTOMATIZADO)"
        ws_summary["A1"].font = TITLE_FONT
        ws_summary["A2"] = f"Generado automaticamente desde {len(sources)} archivos CSV/Excel"
        ws_summary["A2"].font = Font(italic=True, color="555555", size=10)

        last_clean_row = max(len(clean_df) + 1, 2)
        kpis = [
            ("Archivos procesados", len(sources), "#,##0"),
            ("Filas leidas (crudas)", total_raw_rows, "#,##0"),
            ("Filas limpias finales", f"=COUNTA(Datos_Limpios!C2:C{last_clean_row})", "#,##0"),
            ("Duplicados eliminados", duplicate_count, "#,##0"),
            ("Alertas / errores logueados", len(audit_df), "#,##0"),
            ("Ventas Totales (USD)", f"=SUM(Datos_Limpios!I2:I{last_clean_row})", "$#,##0.00"),
        ]

        kpi_row = 4
        ws_summary.cell(row=kpi_row, column=1, value="Indicador Clave").fill = HEADER_FILL
        ws_summary.cell(row=kpi_row, column=1).font = HEADER_FONT
        ws_summary.cell(row=kpi_row, column=2, value="Valor").fill = HEADER_FILL
        ws_summary.cell(row=kpi_row, column=2).font = HEADER_FONT

        for offset, (label, formula_or_val, num_fmt) in enumerate(kpis, start=1):
            r = kpi_row + offset
            c_label = ws_summary.cell(row=r, column=1, value=label)
            c_val = ws_summary.cell(row=r, column=2, value=formula_or_val)
            c_label.fill = KPI_FILL
            c_val.fill = KPI_FILL
            c_label.font = BOLD_FONT
            c_val.font = Font(bold=True, size=11, color="1F4E78")
            c_val.number_format = num_fmt

        vendor_start_row = 13
        ws_summary.cell(row=vendor_start_row - 1, column=1, value="Resumen por Cliente").font = BOLD_FONT
        for idx, title in enumerate(["Cliente", "Operaciones", "Total USD"], start=1):
            ws_summary.cell(row=vendor_start_row, column=idx, value=title)
        style_table_header(ws_summary, vendor_start_row, 3)

        for i, row in enumerate(by_vendor.itertuples(index=False), start=1):
            r = vendor_start_row + i
            ws_summary.cell(row=r, column=1, value=row.Cliente)
            c_ops = ws_summary.cell(row=r, column=2, value=int(row.Operaciones))
            c_tot = ws_summary.cell(row=r, column=3, value=round(float(row.Total_USD), 2))
            c_ops.number_format = "#,##0"
            c_tot.number_format = "$#,##0.00"

        month_start_row = 13
        month_col = 5
        ws_summary.cell(row=month_start_row - 1, column=month_col, value="Evolucion Mensual").font = BOLD_FONT
        for offset, title in enumerate(["Mes", "Operaciones", "Total USD"]):
            ws_summary.cell(row=month_start_row, column=month_col + offset, value=title)
        for col_idx in range(month_col, month_col + 3):
            cell = ws_summary.cell(row=month_start_row, column=col_idx)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="center")

        for i, row in enumerate(by_month.itertuples(index=False), start=1):
            r = month_start_row + i
            ws_summary.cell(row=r, column=month_col, value=row.Mes)
            c_ops = ws_summary.cell(row=r, column=month_col + 1, value=int(row.Operaciones))
            c_tot = ws_summary.cell(row=r, column=month_col + 2, value=round(float(row.Total_USD), 2))
            c_ops.number_format = "#,##0"
            c_tot.number_format = "$#,##0.00"

        if len(by_month) > 0:
            chart = BarChart()
            chart.type = "col"
            chart.title = "Ventas Consolidadas por Mes (USD)"
            chart.y_axis.title = "USD"
            chart.x_axis.title = "Mes"
            data_ref = Reference(
                ws_summary,
                min_col=month_col + 2,
                min_row=month_start_row,
                max_row=month_start_row + len(by_month),
            )
            cats_ref = Reference(
                ws_summary,
                min_col=month_col,
                min_row=month_start_row + 1,
                max_row=month_start_row + len(by_month),
            )
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.legend = None
            chart.width = 18
            chart.height = 10
            ws_summary.add_chart(chart, "A28")

        ws_clean = writer.sheets["Datos_Limpios"]
        style_table_header(ws_clean, 1, ws_clean.max_column)
        ws_clean.freeze_panes = "A2"
        ws_clean.auto_filter.ref = ws_clean.dimensions
        for r in range(2, ws_clean.max_row + 1):
            ws_clean.cell(row=r, column=1).number_format = "yyyy-mm-dd"
            ws_clean.cell(row=r, column=7).number_format = "#,##0"
            ws_clean.cell(row=r, column=8).number_format = "$#,##0.00"
            ws_clean.cell(row=r, column=9).number_format = "$#,##0.00"

        ws_audit = writer.sheets["Auditoria_Errores"]
        if ws_audit.max_row >= 1:
            style_table_header(ws_audit, 1, ws_audit.max_column)
            ws_audit.freeze_panes = "A2"
            ws_audit.auto_filter.ref = ws_audit.dimensions
            for r in range(2, ws_audit.max_row + 1):
                if ws_audit.cell(row=r, column=4).value == "RECHAZADA":
                    for c in range(1, ws_audit.max_column + 1):
                        ws_audit.cell(row=r, column=c).fill = ERROR_FILL

        auto_fit_columns(ws_summary)
        auto_fit_columns(ws_clean)
        auto_fit_columns(ws_audit)

    total_sales = round(float(clean_df["Total_USD"].sum()), 2) if len(clean_df) else 0.0
    summary = {
        "files_count": len(sources),
        "raw_rows": total_raw_rows,
        "clean_rows": len(clean_df),
        "duplicates": duplicate_count,
        "alerts": len(audit_df),
        "total_sales": total_sales,
        "clean_df": clean_df,
        "audit_df": audit_df,
        "by_vendor": by_vendor,
        "by_month": by_month,
    }
    return output_buffer.getvalue(), summary


def consolidate_universal(sources: list[tuple[str, bytes]]) -> tuple[bytes, dict]:
    """
    Modo Limpieza Universal: acepta cualquier CSV o Excel sin columnas fijas.
    Limpia espacios, elimina filas/columnas vacias, quita duplicados,
    detecta columnas numericas/fecha y genera un Excel limpio con auditoria.
    """
    if not sources:
        raise ValueError("No se recibieron archivos para procesar.")

    frames: list[pd.DataFrame] = []
    file_stats: list[dict] = []
    total_raw_rows = 0
    empty_rows_removed = 0

    for filename, content in sources:
        df = read_raw_table(filename, content)
        raw_count = len(df)
        total_raw_rows += raw_count

        df.columns = [normalize_text(c) or f"Columna_{i + 1}" for i, c in enumerate(df.columns)]
        df = df.dropna(how="all").copy()
        for col in df.columns:
            df[col] = df[col].map(normalize_text)

        non_empty_mask = df.apply(lambda r: any(val != "" for val in r), axis=1)
        cleaned_file_df = df[non_empty_mask].copy()
        dropped_empty = raw_count - len(cleaned_file_df)
        empty_rows_removed += dropped_empty

        cleaned_file_df["Archivo_Origen"] = filename
        frames.append(cleaned_file_df)
        file_stats.append(
            {
                "Archivo": filename,
                "Filas_Originales": raw_count,
                "Filas_Vacias_Quitadas": dropped_empty,
                "Filas_Validas": len(cleaned_file_df),
                "Columnas": len(df.columns),
            }
        )

    combined_df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    combined_df = combined_df.dropna(axis=1, how="all")

    data_cols = [c for c in combined_df.columns if c != "Archivo_Origen"]
    audit_records: list[dict] = []

    # Detectar y registrar duplicados exactos sobre las columnas de datos
    duplicate_mask = combined_df.duplicated(subset=data_cols, keep="first") if data_cols else pd.Series(False, index=combined_df.index)
    duplicate_count = int(duplicate_mask.sum())
    for idx, is_dup in duplicate_mask.items():
        if is_dup:
            audit_records.append(
                {
                    "Archivo_Origen": combined_df.at[idx, "Archivo_Origen"],
                    "Fila_Aprox": int(idx) + 2,
                    "Tipo": "DUPLICADA",
                    "Detalle": "Fila duplicada eliminada automaticamente",
                }
            )

    clean_df = combined_df[~duplicate_mask].reset_index(drop=True)

    # Auto-detectar columnas numericas y registrar celdas vacias
    numeric_cols: list[str] = []
    for col in data_cols:
        non_empty = [v for v in clean_df[col] if v != ""]
        if not non_empty:
            continue
        parsed_nums = [parse_amount(v) for v in non_empty]
        valid_nums = sum(1 for v in parsed_nums if v is not None)
        if valid_nums / len(non_empty) >= 0.75:
            clean_df[col] = clean_df[col].map(parse_amount)
            numeric_cols.append(col)
        elif any(k in strip_accents(col).lower() for k in ("fecha", "date")):
            parsed_dates = [parse_date(v) for v in non_empty]
            if sum(1 for v in parsed_dates if v is not None) / len(non_empty) >= 0.7:
                clean_df[col] = clean_df[col].map(
                    lambda v: parse_date(v).date() if parse_date(v) is not None else v
                )

        missing_count = int((clean_df[col].isna() | (clean_df[col] == "")).sum())
        if missing_count > 0:
            audit_records.append(
                {
                    "Archivo_Origen": "Todos",
                    "Fila_Aprox": "-",
                    "Tipo": "CELDAS_VACIAS",
                    "Detalle": f"Columna '{col}' tiene {missing_count} celda(s) vacia(s)",
                }
            )

    by_file_df = pd.DataFrame(file_stats)
    audit_df = pd.DataFrame(audit_records, columns=["Archivo_Origen", "Fila_Aprox", "Tipo", "Detalle"])

    output_buffer = io.BytesIO()
    with pd.ExcelWriter(output_buffer, engine="openpyxl") as writer:
        clean_df.to_excel(writer, sheet_name="Datos_Limpios", index=False)
        audit_df.to_excel(writer, sheet_name="Auditoria_Limpieza", index=False)

        wb = writer.book
        ws_summary = wb.create_sheet(title="Resumen_Ejecutivo", index=0)
        ws_summary.views.sheetView[0].showGridLines = False

        ws_summary["A1"] = "REPORTE DE LIMPIEZA UNIVERSAL (DATAFLOW EXCEL PRO)"
        ws_summary["A1"].font = TITLE_FONT
        ws_summary["A2"] = f"Consolidacion automatica de {len(sources)} archivo(s) CSV/Excel"
        ws_summary["A2"].font = Font(italic=True, color="555555", size=10)

        kpis = [
            ("Archivos procesados", len(sources), "#,##0"),
            ("Filas leidas (crudas)", total_raw_rows, "#,##0"),
            ("Filas vacias eliminadas", empty_rows_removed, "#,##0"),
            ("Duplicados eliminados", duplicate_count, "#,##0"),
            ("Filas limpias finales", len(clean_df), "#,##0"),
            ("Columnas finales", len(clean_df.columns), "#,##0"),
        ]
        ws_summary.cell(row=4, column=1, value="Indicador Clave").fill = HEADER_FILL
        ws_summary.cell(row=4, column=1).font = HEADER_FONT
        ws_summary.cell(row=4, column=2, value="Valor").fill = HEADER_FILL
        ws_summary.cell(row=4, column=2).font = HEADER_FONT

        for offset, (label, val, num_fmt) in enumerate(kpis, start=1):
            r = 4 + offset
            c_l = ws_summary.cell(row=r, column=1, value=label)
            c_v = ws_summary.cell(row=r, column=2, value=val)
            c_l.fill = KPI_FILL
            c_v.fill = KPI_FILL
            c_l.font = BOLD_FONT
            c_v.font = Font(bold=True, size=11, color="1F4E78")
            c_v.number_format = num_fmt

        start_row = 13
        ws_summary.cell(row=start_row - 1, column=1, value="Detalle por Archivo").font = BOLD_FONT
        headers = ["Archivo", "Filas Originales", "Vacias Quitadas", "Filas Validas", "Columnas"]
        for c_idx, h in enumerate(headers, start=1):
            ws_summary.cell(row=start_row, column=c_idx, value=h)
        style_table_header(ws_summary, start_row, len(headers))

        for i, row in enumerate(by_file_df.itertuples(index=False), start=1):
            r = start_row + i
            ws_summary.cell(row=r, column=1, value=row.Archivo)
            ws_summary.cell(row=r, column=2, value=int(row.Filas_Originales)).number_format = "#,##0"
            ws_summary.cell(row=r, column=3, value=int(row.Filas_Vacias_Quitadas)).number_format = "#,##0"
            ws_summary.cell(row=r, column=4, value=int(row.Filas_Validas)).number_format = "#,##0"
            ws_summary.cell(row=r, column=5, value=int(row.Columnas)).number_format = "#,##0"

        ws_clean = writer.sheets["Datos_Limpios"]
        style_table_header(ws_clean, 1, ws_clean.max_column)
        ws_clean.freeze_panes = "A2"
        ws_clean.auto_filter.ref = ws_clean.dimensions
        for col_idx, col_name in enumerate(clean_df.columns, start=1):
            if col_name in numeric_cols:
                for r in range(2, ws_clean.max_row + 1):
                    ws_clean.cell(row=r, column=col_idx).number_format = "#,##0.00"

        ws_audit = writer.sheets["Auditoria_Limpieza"]
        style_table_header(ws_audit, 1, ws_audit.max_column)
        ws_audit.freeze_panes = "A2"
        ws_audit.auto_filter.ref = ws_audit.dimensions

        auto_fit_columns(ws_summary)
        auto_fit_columns(ws_clean)
        auto_fit_columns(ws_audit)

    summary = {
        "files_count": len(sources),
        "raw_rows": total_raw_rows,
        "clean_rows": len(clean_df),
        "duplicates": duplicate_count,
        "empty_removed": empty_rows_removed,
        "alerts": len(audit_df),
        "clean_df": clean_df,
        "audit_df": audit_df,
        "by_file": by_file_df,
        "numeric_cols": numeric_cols,
    }
    return output_buffer.getvalue(), summary


def main() -> None:
    if not INPUT_DIR.exists():
        raise SystemExit(
            f"No se encontro la carpeta {INPUT_DIR}. Ejecuta primero: python generate_messy_data.py"
        )

    files = sorted(
        p for p in INPUT_DIR.iterdir()
        if p.is_file() and p.suffix.lower() in (".csv", ".xlsx", ".xls")
    )
    if not files:
        raise SystemExit(
            f"No hay archivos CSV o Excel en {INPUT_DIR}. Ejecuta primero: python generate_messy_data.py"
        )

    sources = [(p.name, p.read_bytes()) for p in files]
    excel_bytes, summary = consolidate_sources(sources)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_FILE.write_bytes(excel_bytes)

    print("=========================================")
    print(f"Archivos procesados:   {summary['files_count']}")
    print(f"Filas crudas leidas:   {summary['raw_rows']}")
    print(f"Filas limpias finales: {summary['clean_rows']}")
    print(f"Duplicados quitados:   {summary['duplicates']}")
    print(f"Alertas registradas:   {summary['alerts']}")
    print(f"Reporte generado en:   {OUTPUT_FILE}")
    print("=========================================")


if __name__ == "__main__":
    main()
