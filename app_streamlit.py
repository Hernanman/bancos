# streamlit run app_streamlit.py
# UI simple para subir PDFs y descargar el Excel

import tempfile
import pandas as pd
import streamlit as st

from pdf_resumen_a_excel import (
    read_pdf_text,
    detect_bank,
    extract_metadata_common,
    parse_galicia,
    parse_macro,
    parse_yy_month_dd_context,
    build_excel,
)

st.set_page_config(page_title="RESUMEN TC A EXCEL", layout="wide")
st.title("RESUMEN TC A EXCEL")
st.write(
    "Subí uno o más PDFs (de distintos bancos). El sistema detecta el banco y genera "
    "un Excel con solapas por banco + consolidado."
)

uploads = st.file_uploader("PDFs de resumen", type=["pdf"], accept_multiple_files=True)

def _detect_bank_safe(text: str, filename: str) -> str:
    try:
        return detect_bank(text, filename=filename)
    except TypeError:
        return detect_bank(text)

def _read_pdf_safe(path: str, filename: str) -> str:
    try:
        return read_pdf_text(path, filename=filename)
    except TypeError:
        return read_pdf_text(path)

if uploads:
    dfs = {}
    metas = {}

    with st.spinner("Procesando..."):
        for up in uploads:
            with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as f:
                f.write(up.getbuffer())
                tmp_path = f.name

            text = _read_pdf_safe(tmp_path, up.name)
            bank = _detect_bank_safe(text, up.name)
            meta = extract_metadata_common(text, bank)

            if bank == "Galicia":
                df = parse_galicia(text)
            elif bank == "Macro":
                df = parse_macro(text)
            else:
                df = parse_yy_month_dd_context(text)

            if bank in dfs:
                dfs[bank] = pd.concat([dfs[bank], df], ignore_index=True)
            else:
                dfs[bank] = df

            metas[bank] = meta

    # escribir excel a archivo temporal
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as out:
        out_path = out.name

    build_excel(dfs, metas, out_path)

    st.success("Listo. Descargá el Excel generado.")
    with open(out_path, "rb") as f:
        st.download_button(
            "Descargar Excel",
            data=f.read(),
            file_name="resumenes_bancos.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.divider()
    st.subheader("Preview (primeras filas por banco)")
    for bank, df in dfs.items():
        st.markdown(f"### {bank}")
        st.dataframe(df.head(30), use_container_width=True)
