
import json
import os
import tempfile
import streamlit as st
import pandas as pd
from procesador_t01 import cargar_datos, procesar_t01

st.set_page_config(page_title="T01 - Clasificación ABC XYZ", layout="wide")
st.title("T01 - Clasificación ABC XYZ")
st.caption("Herramienta estable para clasificación monetaria + XYZ + logística con recálculo total o por subconjunto filtrado.")

with st.expander("Campos estrictamente necesarios"):
    st.markdown("""
**CAT_SKU**
- `tipo_marca`
- `marca`
- `marca_bu`
- `sku_id`
- `sku_codigo`
- `sku_descripcion`

**INPUT_MONETARIO**
- `sku_id`
- `venta_u12`
- `costo_u12`
- `inventario_prom_u12`

**INPUT_VARIABILIDAD**
- `sku_id`
- `p01` a `p12`

**INPUT_LOGISTICO**
- `sku_id`
- `logistic_metric_u12`

**PARAMETROS**
- `grupo`
- `parametro`
- `valor`
""")

uploaded = st.file_uploader("Sube el archivo Excel input", type=["xlsx"])

if uploaded:
    tmp_dir = tempfile.mkdtemp()
    input_path = os.path.join(tmp_dir, "input.xlsx")
    output_path = os.path.join(tmp_dir, "output.xlsx")
    with open(input_path, "wb") as f:
        f.write(uploaded.read())

    try:
        cat, mon, var, log, params = cargar_datos(input_path)
        st.success(f"Archivo validado. SKUs detectados: {cat['sku_id'].nunique():,}")
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            tipo_marca = st.multiselect("Filtrar por tipo de marca", sorted([x for x in cat["tipo_marca"].dropna().astype(str).unique()]))
        with c2:
            marca_base = cat[cat["tipo_marca"].isin(tipo_marca)] if tipo_marca else cat
            marca = st.multiselect("Filtrar por marca", sorted([x for x in marca_base["marca"].dropna().astype(str).unique()]))
        with c3:
            mb_base = marca_base[marca_base["marca"].isin(marca)] if marca else marca_base
            marca_bu = st.multiselect("Filtrar por marca BU", sorted([x for x in mb_base["marca_bu"].dropna().astype(str).unique()]))
        with c4:
            sku_base = mb_base[mb_base["marca_bu"].isin(marca_bu)] if marca_bu else mb_base
            sku_opts = sku_base["sku_id"].dropna().astype(int).astype(str).tolist()
            sku_id = st.multiselect("Filtrar por SKU", sorted(sku_opts))

        st.info("Si no seleccionas filtros, la herramienta recalcula el ABC XYZ sobre todo el portafolio. Si seleccionas filtros, recalcula solo sobre el subconjunto filtrado.")
        if st.button("Ejecutar T01", type="primary"):
            filtros = {
                "tipo_marca": tipo_marca,
                "marca": marca,
                "marca_bu": marca_bu,
                "sku_id": [int(x) for x in sku_id],
            }
            res = procesar_t01(input_path, output_path, filtros=filtros)
            st.success("Proceso completado correctamente.")
            st.write("KPIs de la corrida")
            st.dataframe(pd.DataFrame([res["kpis"]]), use_container_width=True)
            st.write("Vista SKU")
            st.dataframe(res["sku"].head(200), use_container_width=True)

            with open(output_path, "rb") as f:
                st.download_button(
                    "Descargar output Excel",
                    data=f.read(),
                    file_name="T01_Clasificacion_ABC_XYZ_Output.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
    except Exception as e:
        st.error(str(e))
        st.exception(e)
