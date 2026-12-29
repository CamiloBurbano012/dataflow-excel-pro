"""
Interfaz web visual (Streamlit) bilingue (EN / ES) para DataFlow Excel Pro.
Soporta Limpieza Universal (cualquier Excel/CSV) y Reporte de Ventas (Demo).
"""

from __future__ import annotations

import streamlit as st

from consolidar_excel import INPUT_DIR, consolidate_sources, consolidate_universal
from generate_messy_data import main as generate_demo_files

st.set_page_config(
    page_title="DataFlow Excel Pro",
    page_icon="📊",
    layout="wide",
)

TEXTS = {
    "EN": {
        "title": "📊 DataFlow Excel Pro — Automated Excel & CSV Cleaner",
        "caption": "Upload messy CSV or Excel files and download a clean, deduplicated workbook with an error-audit sheet in seconds.",
        "sidebar_demo_header": "Quick Demo",
        "demo_btn": "🚀 Load 12 messy demo files",
        "demo_help": "Test the **Sales Report Mode** instantly using 12 messy CSV/Excel files (mixed dates, currencies, duplicates, and injected errors).",
        "cta_header": "💼 Need this for your business?",
        "cta_body": "We customize this workflow for your exact **invoices, bookkeeping exports, inventory, or PDFs** in **48 hours**.",
        "wa_btn": "📲 Quote via WhatsApp",
        "mail_btn": "📧 Quote via Email",
        "wa_url": "https://wa.me/573166748083?text=Hi%20Camilo%2C%20I%20tested%20DataFlow%20Excel%20Pro%20and%20would%20like%20a%20custom%20automation%20quote",
        "mail_url": "mailto:ccbv0127@gmail.com?subject=Custom%20Excel%20Automation%20Quote",
        "mode_label": "Choose processing mode:",
        "mode_universal": "🧹 Universal Cleaner (any Excel or CSV)",
        "mode_sales": "📈 Sales Report (Demo / Invoice Schema)",
        "uploader": "Drag and drop your CSV or Excel files (.xlsx, .xls)",
        "spinner": "Cleaning, deduplicating, and building your workbook...",
        "success": "Done! Processed {n} file(s) successfully.",
        "m_files": "Files",
        "m_raw": "Raw rows",
        "m_clean": "Clean rows",
        "m_dups": "Duplicates removed",
        "m_empty": "Empty rows removed",
        "m_alerts": "Alerts logged",
        "m_sales": "Total Sales",
        "download_btn": "⬇️ Download Reporte_Consolidado.xlsx",
        "tabs_sales": ["📈 Summary & Charts", "🧹 Clean Data", "⚠️ Error Audit"],
        "tabs_univ": ["🧹 Clean Data", "📁 File Breakdown", "⚠️ Cleaning Audit"],
        "chart_title": "Monthly Sales (USD)",
        "vendor_title": "Summary by Client",
        "footer_cta": "💡 **Need custom column mapping, PDF-to-Excel extraction, or automated recurring reports?** Use the contact buttons in the left sidebar for a 48h custom build.",
        "empty_hint": "👆 Upload **any CSV or Excel file** in *Universal Cleaner*, or click **🚀 Load 12 messy demo files** in the left sidebar.",
    },
    "ES": {
        "title": "📊 DataFlow Excel Pro — Limpieza y Consolidación Automática",
        "caption": "Sube uno o varios archivos CSV/Excel desordenados y descarga en segundos un Excel limpio, sin duplicados y con auditoría de errores.",
        "sidebar_demo_header": "Modo de prueba rápida",
        "demo_btn": "🚀 Cargar 12 archivos demo",
        "demo_help": "Prueba al instante el **Modo Reporte de Ventas** con 12 archivos CSV/Excel desordenados (fechas mezcladas, monedas distintas y errores inyectados).",
        "cta_header": "💼 ¿Lo necesitas para tu empresa?",
        "cta_body": "Adaptamos esta herramienta a tus formatos exactos de **facturas, inventario, contabilidad o PDFs** en **48 horas**.",
        "wa_btn": "📲 Cotizar por WhatsApp",
        "mail_btn": "📧 Cotizar por Correo",
        "wa_url": "https://wa.me/573166748083?text=Hola%20Camilo%2C%20vi%20tu%20Consolidador%20de%20Excel%20y%20quiero%20adaptarlo%20a%20mi%20negocio",
        "mail_url": "mailto:ccbv0127@gmail.com?subject=Cotizacion%20DataFlow%20Excel%20Pro",
        "mode_label": "Elige cómo procesar tus archivos:",
        "mode_universal": "🧹 Limpieza Universal (cualquier Excel o CSV)",
        "mode_sales": "📈 Reporte de Ventas (esquema Demo / Facturación)",
        "uploader": "Arrastra aquí tus archivos CSV o Excel (.xlsx, .xls)",
        "spinner": "Limpiando, deduplicando y generando reporte...",
        "success": "¡Listo! Se procesaron {n} archivo(s) correctamente.",
        "m_files": "Archivos",
        "m_raw": "Filas crudas",
        "m_clean": "Filas limpias",
        "m_dups": "Duplicados quitados",
        "m_empty": "Vacías quitadas",
        "m_alerts": "Alertas detectadas",
        "m_sales": "Ventas Totales",
        "download_btn": "⬇️ Descargar Reporte_Consolidado.xlsx",
        "tabs_sales": ["📈 Resumen y Gráficos", "🧹 Datos Limpios", "⚠️ Auditoría de Errores"],
        "tabs_univ": ["🧹 Datos Limpios", "📁 Detalle por Archivo", "⚠️ Auditoría de Limpieza"],
        "chart_title": "Ventas por Mes (USD)",
        "vendor_title": "Resumen por Cliente",
        "footer_cta": "💡 **¿Necesitas automatizar reportes específicos, extraer facturas PDF o conectar esto con tu correo/WhatsApp?** Usa los botones de contacto en el menú izquierdo para cotizar una solución a medida.",
        "empty_hint": "👆 Sube **cualquier archivo CSV o Excel** en *Limpieza Universal*, o haz clic en **🚀 Cargar 12 archivos demo** en el menú izquierdo.",
    },
}

lang_choice = st.radio(
    "Language / Idioma",
    ["🇺🇸 English", "🇪🇸 Español"],
    horizontal=True,
    label_visibility="collapsed",
)
lang = "EN" if lang_choice.startswith("🇺🇸") else "ES"
t = TEXTS[lang]

st.title(t["title"])
st.caption(t["caption"])

with st.sidebar:
    st.header(t["sidebar_demo_header"])
    use_demo = st.button(t["demo_btn"], use_container_width=True)
    st.markdown(t["demo_help"])

    st.divider()
    st.subheader(t["cta_header"])
    st.markdown(t["cta_body"])
    st.link_button(t["wa_btn"], t["wa_url"], use_container_width=True)
    st.link_button(t["mail_btn"], t["mail_url"], use_container_width=True)

mode = st.radio(
    t["mode_label"],
    [t["mode_universal"], t["mode_sales"]],
    horizontal=True,
)

uploaded_files = st.file_uploader(
    t["uploader"],
    type=["csv", "xlsx", "xls"],
    accept_multiple_files=True,
)

sources: list[tuple[str, bytes]] = []
is_sales_mode = mode == t["mode_sales"]

if uploaded_files:
    sources = [(f.name, f.getvalue()) for f in uploaded_files]
elif use_demo:
    demo_files = (
        sorted(
            p for p in INPUT_DIR.glob("*")
            if p.is_file() and p.suffix.lower() in (".csv", ".xlsx", ".xls")
        )
        if INPUT_DIR.exists()
        else []
    )
    if not demo_files:
        generate_demo_files()
        demo_files = sorted(
            p for p in INPUT_DIR.glob("*")
            if p.is_file() and p.suffix.lower() in (".csv", ".xlsx", ".xls")
        )
    sources = [(p.name, p.read_bytes()) for p in demo_files]
    is_sales_mode = True

if sources:
    with st.spinner(t["spinner"]):
        if is_sales_mode:
            excel_bytes, summary = consolidate_sources(sources)
        else:
            excel_bytes, summary = consolidate_universal(sources)

    st.success(t["success"].format(n=summary["files_count"]))

    if is_sales_mode:
        col1, col2, col3, col4, col5 = st.columns(5)
        col1.metric(t["m_raw"], f"{summary['raw_rows']:,}")
        col2.metric(t["m_clean"], f"{summary['clean_rows']:,}")
        col3.metric(t["m_dups"], f"{summary['duplicates']:,}")
        col4.metric(t["m_alerts"], f"{summary['alerts']:,}")
        col5.metric(t["m_sales"], f"${summary['total_sales']:,.2f}")
    else:
        col1, col2, col3, col4, col5 = st.columns(5)
        col1.metric(t["m_files"], f"{summary['files_count']:,}")
        col2.metric(t["m_raw"], f"{summary['raw_rows']:,}")
        col3.metric(t["m_empty"], f"{summary['empty_removed']:,}")
        col4.metric(t["m_dups"], f"{summary['duplicates']:,}")
        col5.metric(t["m_clean"], f"{summary['clean_rows']:,}")

    st.download_button(
        label=t["download_btn"],
        data=excel_bytes,
        file_name="Reporte_Consolidado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    if is_sales_mode:
        tab1, tab2, tab3 = st.tabs(t["tabs_sales"])
        with tab1:
            c_left, c_right = st.columns(2)
            with c_left:
                st.subheader(t["chart_title"])
                if not summary["by_month"].empty:
                    st.bar_chart(summary["by_month"].set_index("Mes")["Total_USD"])
            with c_right:
                st.subheader(t["vendor_title"])
                st.dataframe(summary["by_vendor"], use_container_width=True, hide_index=True)
        with tab2:
            st.dataframe(summary["clean_df"], use_container_width=True, hide_index=True)
        with tab3:
            st.dataframe(summary["audit_df"], use_container_width=True, hide_index=True)
    else:
        tab1, tab2, tab3 = st.tabs(t["tabs_univ"])
        with tab1:
            st.dataframe(summary["clean_df"], use_container_width=True, hide_index=True)
        with tab2:
            st.dataframe(summary["by_file"], use_container_width=True, hide_index=True)
        with tab3:
            st.dataframe(summary["audit_df"], use_container_width=True, hide_index=True)

    st.divider()
    st.info(t["footer_cta"])
else:
    st.info(t["empty_hint"])
