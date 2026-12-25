"""
Interfaz web visual (Streamlit) para el Consolidador y Auditor de Excel/CSV.
Listo para desplegar gratis en Streamlit Community Cloud.
"""

from __future__ import annotations

import streamlit as st

from consolidar_excel import INPUT_DIR, consolidate_sources
from generate_messy_data import main as generate_demo_files

# Personaliza estos enlaces con tu WhatsApp, correo o perfil de Fiverr/Workana
CONTACT_WHATSAPP_URL = "https://wa.me/573166748083?text=Hola%20Camilo%2C%20vi%20tu%20Consolidador%20de%20Excel%20y%20quiero%20adaptarlo%20a%20mi%20negocio"
CONTACT_EMAIL_URL = "mailto:ccbv0127@gmail.com?subject=Cotizacion%20Consolidador%20Excel%20Pro"

st.set_page_config(
    page_title="Consolidador Excel Pro",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Consolidador y Auditor Automático de Excel / CSV")
st.caption(
    "Sube múltiples archivos desordenados (fechas mezcladas, monedas distintas, duplicados) "
    "y descarga un Reporte Ejecutivo limpio en segundos."
)

with st.sidebar:
    st.header("Modo de prueba rápida")
    use_demo = st.button("🚀 Cargar 12 archivos demo", use_container_width=True)
    st.markdown(
        "Prueba al instante con 12 archivos CSV/Excel desordenados "
        "(fechas mezcladas, monedas distintas y errores inyectados)."
    )

    st.divider()
    st.subheader("💼 ¿Lo necesitas para tu empresa?")
    st.markdown(
        "Adaptamos esta herramienta a tus formatos exactos de **facturas, inventario, "
        "contabilidad o PDFs** en **48 horas**."
    )
    st.link_button("📲 Cotizar por WhatsApp", CONTACT_WHATSAPP_URL, use_container_width=True)
    st.link_button("📧 Cotizar por Correo", CONTACT_EMAIL_URL, use_container_width=True)

uploaded_files = st.file_uploader(
    "Arrastra aquí tus archivos CSV o Excel (.xlsx, .xls)",
    type=["csv", "xlsx", "xls"],
    accept_multiple_files=True,
)

sources: list[tuple[str, bytes]] = []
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

if sources:
    with st.spinner("Limpiando, deduplicando y generando reporte ejecutivo..."):
        excel_bytes, summary = consolidate_sources(sources)

    st.success(f"¡Listo! Se procesaron {summary['files_count']} archivos correctamente.")

    col1, col2, col3, col4, col5 = st.columns(5)
    col1.metric("Filas crudas", f"{summary['raw_rows']:,}")
    col2.metric("Filas limpias", f"{summary['clean_rows']:,}")
    col3.metric("Duplicados quitados", f"{summary['duplicates']:,}")
    col4.metric("Alertas detectadas", f"{summary['alerts']:,}")
    col5.metric("Ventas Totales", f"${summary['total_sales']:,.2f}")

    st.download_button(
        label="⬇️ Descargar Reporte_Consolidado.xlsx",
        data=excel_bytes,
        file_name="Reporte_Consolidado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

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

    st.divider()
    st.info(
        "💡 **¿Tus archivos tienen otras columnas o vienen en PDF?** "
        "Podemos personalizar este flujo automático para tu negocio en 48 h. "
        "Usa los botones de contacto en el menú izquierdo."
    )
else:
    st.info("👆 Arrastra tus archivos arriba o haz clic en **Cargar 12 archivos demo** en el menú izquierdo.")
