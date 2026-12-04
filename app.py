# -*- coding: utf-8 -*-
"""Interfaz Streamlit del generador de informes para sexenios (Biblioteca UAM)."""
import streamlit as st

from generador_sexenios import generar_docx, plantilla_disponible

st.set_page_config(page_title="Informe de sexenios", page_icon="📄", layout="centered")

st.title("Generador de informe para evaluación de sexenios")
st.caption("Biblioteca de la Universidad Autónoma de Madrid")

st.markdown(
    "Sube el **informe 680** obtenido de iMarina, limpio y solo con las aportaciones "
    "seleccionadas para el informe de sexenios, y se generará el documento Word con las aportaciones."
)
with st.expander("Antes de subir el Excel"):
    st.markdown(
        "- Si quieres que aparezca el enlace al repositorio **Biblos-e Archivo**, copia el handle de la "
        "columna *Identificadores* y pégalo en la columna **Handle** del informe 680 "
        "(por ejemplo `10486/707340`).\n"
        "- Los campos en **verde** (*Añadir valor*) no se rellenan desde el Excel: hay que "
        "cumplimentarlos a mano en el Word.\n"
        "- Los datos que faltan en el Excel aparecen como **Sin información** en rojo."
    )

st.error(
    "**Protección de datos personales:** antes de subir el Excel, **elimina la columna "
    "`OfficialIDs` (columna F)** del informe 680. No subas datos personales a la aplicación.",
    icon="⚠️",
)

if not plantilla_disponible():
    st.warning("No se ha encontrado la plantilla Word; el documento se generará con estilos por defecto.")

archivo = st.file_uploader("Archivo Excel (informe 680)", type=["xlsx", "xls"])

if archivo is None:
    st.session_state.pop("resultado", None)
else:
    if st.button("Generar documento Word", type="primary"):
        try:
            with st.spinner("Generando documento…"):
                contenido, n = generar_docx(archivo)
            st.session_state["resultado"] = (contenido, n, archivo.name)
        except Exception as e:
            st.session_state.pop("resultado", None)
            st.error(f"No se ha podido generar el documento: {e}")

    resultado = st.session_state.get("resultado")
    if resultado and resultado[2] == archivo.name:
        contenido, n, nombre = resultado
        st.success(f"Documento generado con {n} aportación(es).")
        st.download_button(
            "Descargar Word",
            data=contenido,
            file_name=nombre.rsplit(".", 1)[0] + "_sexenios.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
