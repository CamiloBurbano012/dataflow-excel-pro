"""
Interfaz web visual (Streamlit) para DataFlow Excel Pro.
Soporta Limpieza Universal (cualquier Excel/CSV) y Reporte de Ventas (Demo).
"""

from __future__ import annotations

import streamlit as st

from consolidar_excel import INPUT_DIR, consolidate_sources, consolidate_universal
from generate_messy_data import main as generate_demo_files

CONTACT_WHATSAPP_URL = "https://wa.me/573166748083?text=Hola%20Camilo%2C%20vi%20tu%20Consolidador%20de%20Excel%20y%20quiero%20adaptarlo%20a%20mi%20negocio"
CONTACT_EMAIL_URL = "mailto:ccbv0127@gmail.com?subject=Cotizacion%20DataFlow%20Excel%20Pro"

st.set_page_config(
    page_title="DataFlow Excel Pro",
    page_icon="📊",
    layout="wide",
)

st.title("📊 DataFlow Excel Pro — Limpieza y Consolidación Automática")
st.caption(
    "Sube uno o varios archivos CSV/Excel desordenados y descarga en segundos un Excel limpio, "
    "sin duplicados y con auditoría de errores."
)

with st.sidebar:
    st.header("Modo de prueba rápida")
    use_demo = st.button("🚀 Cargar 12 archivos demo", use_container_width=True)
    st.markdown(
        "Prueba al instante el **Modo Reporte de Ventas** con 12 archivos CSV/Excel "
        "desordenados (fechas mezcladas, monedas distintas y errores inyectados)."
    )

    st.divider()
    st.subheader("💼 ¿Lo necesitas para tu empresa?")
    st.markdown(
        "Adaptamos esta herramienta a tus formatos exactos de **facturas, inventario, "
        "contabilidad o PDFs** en **48 horas**."
    )
    st.link_button("📲 Cotizar por WhatsApp", CONTACT_WHATSAPP_URL, use_container_width=True)
    st.link_button("📧 Cotizar por Correo", CONTACT_EMAIL_URL, use_container_width=True)

mode = st.radio(
    "Elige cómo procesar tus archivos:",
    [
        "🧹 Limpieza Universal (cualquier Excel o CSV)",
        "📈 Reporte de Ventas (esquema Demo / Facturación)",
    ],
    horizontal=True,
)

uploaded_files = st.file_uploader(
    "Arrastra aquí tus archivos CSV o Excel (.xlsx, .xls)",
    type=["csv", "xlsx", "xls"],
    accept_multiple_files=True,
)

sources: list[tuple[str, bytes]] = []
active_mode = mode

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
    active_mode = "📈 Reporte de Ventas (esquema Demo / Facturación)"

if sources:
    is_sales_mode = active_mode.startswith("📈")
    with st.spinner("Limpiando, deduplicando y generando reporte..."):
        if is_sales_mode:
            excel_bytes, summary = consolidate_sources(sources)
        else:
            excel_bytes, summary = consolidate_universal(sources)

    st.success(f"¡Listo! Se procesaron {summary['files_count']} archivo(s) correctamente.")

    if is_sales_mode:
        col1, col2, col3, col4, col5 = st.columns(5)
        col1.metric("Filas crudas", f"{summary['raw_rows']:,}")
        col2.metric("Filas limpias", f"{summary['clean_rows']:,}")
        col3.metric("Duplicados quitados", f"{summary['duplicates']:,}")
        col4.metric("Alertas detectadas", f"{summary['alerts']:,}")
        col5.metric("Ventas Totales", f"${summary['total_sales']:,.2f}")
    else:
        col1, col2, col3, col4, col5 = st.columns(5)
        col1.metric("Archivos", f"{summary['files_count']:,}")
        col2.metric("Filas crudas", f"{summary['raw_rows']:,}")
        col3.metric("Vacías quitadas", f"{summary['empty_removed']:,}")
        col4.metric("Duplicados quitados", f"{summary['duplicates']:,}")
        col5.metric("Filas limpias", f"{summary['clean_rows']:,}")

    st.download_button(
        label="⬇️ Descargar Reporte_Consolidado.xlsx",
        data=excel_bytes,
        file_name="Reporte_Consolidado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    if is_sales_mode:
        tab1, tab2, tab3 = st.tabs(
            ["📈 Resumen y Gráficos", "🧹 Datos Limpios", "⚠️ Auditoría de Errores"]
        )
        with tab1:
            c_left, c_right = st.columns(2)
            with c_left:
                st.subheader("Ventas por Mes (USD)")
                if not summary["by_month"].empty:
                    st.bar_chart(summary["by_month"].set_index("Mes")["Total_USD"])
            with c_right:
                st.subheader("Resumen por Cliente")
                st.dataframe(summary["by_vendor"], use_container_width=True, hide_index=True)
        with tab2:
            st.dataframe(summary["clean_df"], use_container_width=True, hide_index=True)
        with tab3:
            st.dataframe(summary["audit_df"], use_container_width=True, hide_index=True)
    else:
        tab1, tab2, tab3 = st.tabs(
            ["🧹 Datos Limpios", "📁 Detalle por Archivo", "⚠️ Auditoría de Limpieza"]
        )
        with tab1:
            st.dataframe(summary["clean_df"], use_container_width=True, hide_index=True)
        with tab2:
            st.dataframe(summary["by_file"], use_container_width=True, hide_index=True)
        with tab3:
            st.dataframe(summary["audit_df"], use_container_width=True, hide_index=True)

    st.divider()
    st.info(
        "💡 **¿Necesitas automatizar reportes específicos, extraer facturas PDF o conectar esto con tu correo/WhatsApp?** "
        "Usa los botones de contacto en el menú izquierdo para cotizar una solución a medida."
    )
else:
    st.info(
        "👆 Sube **cualquier archivo CSV o Excel** en *Limpieza Universal*, o haz clic en "
        "**🚀 Cargar 12 archivos demo** en el menú izquierdo."
    )
