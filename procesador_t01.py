
import io
import os
import math
import json
import uuid
from datetime import datetime

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

HOJAS_REQUERIDAS = ["CAT_SKU", "INPUT_MONETARIO", "INPUT_VARIABILIDAD", "INPUT_LOGISTICO", "PARAMETROS"]

ALIAS = {
    "CAT_SKU": {
        "tipo_marca": ["tipo_marca", "tipomarca", "tipo de marca"],
        "marca": ["marca"],
        "marca_bu": ["marca_bu", "marca bu", "bu", "marca-bu"],
        "sku_id": ["sku_id", "sku id", "jde", "codigo sku", "código sku"],
        "sku_codigo": ["sku_codigo", "sku code", "sku_code", "codigo", "código"],
        "sku_descripcion": ["sku_descripcion", "sku descripcion", "sku_description", "descripcion", "descripción", "sku_name"],
    },
    "INPUT_MONETARIO": {
        "sku_id": ["sku_id", "jde", "sku id"],
        "venta_u12": ["venta_u12", "ventas_u12", "venta acum. en usd$ u12.", "venta acum. en usd$ u12", "venta u12", "sales_u12"],
        "costo_u12": ["costo_u12", "cost_u12", "costo acum de la venta u12.", "costo acum de la venta u12", "costo u12"],
        "inventario_prom_u12": ["inventario_prom_u12", "avg_inventory_u12", "$ inv cierre prom u12.", "$ inv cierre prom u12", "inventario prom u12"],
        "ir_12u": ["ir_12u", "ir 12u", "rotacion_u12", "rotación_u12"],
    },
    "INPUT_VARIABILIDAD": {
        "sku_id": ["sku_id", "jde", "sku id"],
        **{f"p{i:02d}": [f"p{i:02d}", f"p{i}", f"m{i:02d}", f"m{i}"] for i in range(1,13)}
    },
    "INPUT_LOGISTICO": {
        "sku_id": ["sku_id", "jde", "sku id"],
        "logistic_metric_u12": ["logistic_metric_u12", "pallet_eq_u12", "pallets_eq_u12", "metrica_logistica_u12", "métrica_logística_u12", "total", "logistica_u12"],
    },
    "PARAMETROS": {
        "grupo": ["grupo", "parameter_group"],
        "parametro": ["parametro", "parámetro", "parameter_name"],
        "valor": ["valor", "parameter_value"],
    }
}


def _canon(s):
    if s is None:
        return ""
    s = str(s).strip().lower()
    s = s.replace("\n", " ")
    s = s.replace(".", "")
    s = s.replace("$", "")
    s = s.replace("%", "")
    s = " ".join(s.split())
    return s


def _find_header_row(xls, sheet_name, aliases):
    raw = pd.read_excel(xls, sheet_name=sheet_name, header=None, dtype=object)
    needed = set(aliases.keys())
    best_idx = None
    best_score = -1
    max_rows = min(len(raw), 15)
    for i in range(max_rows):
        vals = [_canon(v) for v in raw.iloc[i].tolist()]
        present = set()
        for target, poss in aliases.items():
            if any(_canon(p) in vals for p in poss):
                present.add(target)
        score = len(present)
        if score > best_score:
            best_score = score
            best_idx = i
    return 0 if best_idx is None else best_idx


def _read_sheet(xls, sheet_name):
    header_row = _find_header_row(xls, sheet_name, ALIAS[sheet_name])
    df = pd.read_excel(xls, sheet_name=sheet_name, header=header_row)
    df.columns = [_canon(c) for c in df.columns]
    rename = {}
    for target, poss in ALIAS[sheet_name].items():
        for p in poss:
            cp = _canon(p)
            if cp in df.columns:
                rename[cp] = target
                break
    df = df.rename(columns=rename)
    return df


def _validate_columns(df, required, sheet_name):
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"La hoja {sheet_name} no tiene las columnas requeridas: {', '.join(missing)}")


def _safe_num(series):
    return pd.to_numeric(series, errors="coerce").fillna(0.0)


def _classify_extended(cum, sa=0.50, a=0.80, b=0.90, c=0.97, d=0.99):
    if pd.isna(cum):
        return ""
    if cum <= sa:
        return "SA"
    if cum <= a:
        return "A"
    if cum <= b:
        return "B"
    if cum < c:
        return "C"
    if cum < d:
        return "D"
    return "E"


def _classify_visual(cum, a=0.80, b=0.90, c=0.97, d=0.99):
    if pd.isna(cum):
        return ""
    if cum <= a:
        return "A"
    if cum <= b:
        return "B"
    if cum < c:
        return "C"
    if cum < d:
        return "D"
    return "E"


def _classify_logistic(cum, a=0.80, b=0.90):
    if pd.isna(cum):
        return ""
    if cum <= a:
        return "A"
    if cum <= b:
        return "B"
    return "C"


def _classify_xyz(cv, x=0.20, y=0.50):
    if pd.isna(cv):
        return ""
    if cv <= x:
        return "X"
    if cv <= y:
        return "Y"
    return "Z"


def _classify_gmroi(v):
    if pd.isna(v) or v < 1:
        return "c"
    if v < 2:
        return "b"
    if v <= 3:
        return "a"
    return "a+"


def cargar_datos(ruta_input):
    xls = pd.ExcelFile(ruta_input)
    faltantes = [s for s in HOJAS_REQUERIDAS if s not in xls.sheet_names]
    if faltantes:
        raise ValueError("Faltan hojas requeridas: " + ", ".join(faltantes))
    cat = _read_sheet(xls, "CAT_SKU")
    mon = _read_sheet(xls, "INPUT_MONETARIO")
    var = _read_sheet(xls, "INPUT_VARIABILIDAD")
    log = _read_sheet(xls, "INPUT_LOGISTICO")
    par = _read_sheet(xls, "PARAMETROS")

    _validate_columns(cat, ["tipo_marca", "marca", "marca_bu", "sku_id", "sku_codigo", "sku_descripcion"], "CAT_SKU")
    _validate_columns(mon, ["sku_id", "venta_u12", "costo_u12", "inventario_prom_u12"], "INPUT_MONETARIO")
    _validate_columns(var, ["sku_id"] + [f"p{i:02d}" for i in range(1, 13)], "INPUT_VARIABILIDAD")
    _validate_columns(log, ["sku_id", "logistic_metric_u12"], "INPUT_LOGISTICO")
    _validate_columns(par, ["grupo", "parametro", "valor"], "PARAMETROS")

    cat = cat[["tipo_marca", "marca", "marca_bu", "sku_id", "sku_codigo", "sku_descripcion"]].copy()
    cat["sku_id"] = _safe_num(cat["sku_id"]).astype("Int64")
    cat["sku_codigo"] = cat["sku_codigo"].fillna(cat["sku_id"]).astype(str)

    for df in [mon, var, log]:
        df["sku_id"] = _safe_num(df["sku_id"]).astype("Int64")

    mon["venta_u12"] = _safe_num(mon["venta_u12"])
    mon["costo_u12"] = _safe_num(mon["costo_u12"])
    mon["inventario_prom_u12"] = _safe_num(mon["inventario_prom_u12"])
    mon["ir_12u"] = _safe_num(mon["ir_12u"]) if "ir_12u" in mon.columns else 0.0
    for c in [f"p{i:02d}" for i in range(1, 13)]:
        var[c] = _safe_num(var[c])
    log["logistic_metric_u12"] = _safe_num(log["logistic_metric_u12"])

    params = {(str(g).strip().upper(), str(p).strip().lower()): float(v) for g,p,v in par[["grupo","parametro","valor"]].itertuples(index=False, name=None)}
    return cat, mon, var, log, params


def _filtrar(cat, mon, var, log, filtros):
    base = cat.copy()
    if filtros.get("tipo_marca"):
        base = base[base["tipo_marca"].isin(filtros["tipo_marca"])]
    if filtros.get("marca"):
        base = base[base["marca"].isin(filtros["marca"])]
    if filtros.get("marca_bu"):
        base = base[base["marca_bu"].isin(filtros["marca_bu"])]
    if filtros.get("sku_id"):
        sku_vals = set(int(x) for x in filtros["sku_id"])
        base = base[base["sku_id"].astype(float).astype('Int64').isin(sku_vals)]
    sku_set = set(base["sku_id"].dropna().astype(int).tolist())
    return (
        base.copy(),
        mon[mon["sku_id"].astype('Int64').isin(sku_set)].copy(),
        var[var["sku_id"].astype('Int64').isin(sku_set)].copy(),
        log[log["sku_id"].astype('Int64').isin(sku_set)].copy()
    )


def procesar(cat, mon, var, log, params):
    validaciones = []

    base = cat.merge(mon, on="sku_id", how="left").merge(var, on="sku_id", how="left").merge(log, on="sku_id", how="left")

    base["venta_u12"] = _safe_num(base["venta_u12"])
    base["costo_u12"] = _safe_num(base["costo_u12"])
    base["inventario_prom_u12"] = _safe_num(base["inventario_prom_u12"])
    base["logistic_metric_u12"] = _safe_num(base["logistic_metric_u12"])
    for c in [f"p{i:02d}" for i in range(1, 13)]:
        base[c] = _safe_num(base[c])

    # Monetary SKU
    base["mb_u12"] = base["venta_u12"] - base["costo_u12"]
    base["gmroi_u12"] = np.where(base["inventario_prom_u12"] > 0, base["mb_u12"] / base["inventario_prom_u12"], 0)
    base["clasificacion_gmroi_u12"] = base["gmroi_u12"].apply(_classify_gmroi)

    max_gmroi = base.loc[base["gmroi_u12"] > 0, "gmroi_u12"].max()
    max_venta = base["venta_u12"].max()
    max_mb = base["mb_u12"].clip(lower=0).max()

    base["score_gmroi_raw"] = np.where((base["gmroi_u12"] > 0) & (max_gmroi > 0), base["gmroi_u12"] / max_gmroi, 0)
    base["score_ventas_raw"] = np.where(max_venta > 0, base["venta_u12"] / max_venta, 0)
    base["score_margen_raw"] = np.where(max_mb > 0, base["mb_u12"].clip(lower=0) / max_mb, 0)

    pg = params.get(("PESOS", "peso_gmroi"), 0.40)
    pv = params.get(("PESOS", "peso_ventas"), 0.30)
    pm = params.get(("PESOS", "peso_margen"), 0.30)

    base["score_gmroi_40"] = base["score_gmroi_raw"] * pg
    base["score_ventas_30"] = base["score_ventas_raw"] * pv
    base["score_margen_30"] = base["score_margen_raw"] * pm
    base["puntaje_total_score"] = base["score_gmroi_40"] + base["score_ventas_30"] + base["score_margen_30"]

    base = base.sort_values(["puntaje_total_score", "venta_u12", "mb_u12", "sku_id"], ascending=[False, False, False, True]).reset_index(drop=True)
    total_score = base["puntaje_total_score"].sum()
    base["partic_score"] = np.where(total_score > 0, base["puntaje_total_score"] / total_score, 0)
    base["acum_score"] = base["partic_score"].cumsum()
    base["clasific_abc_pond"] = base["acum_score"].apply(lambda x: _classify_extended(
        x,
        params.get(("MONETARIO_SKU", "sa_max"), 0.50),
        params.get(("MONETARIO_SKU", "a_max"), 0.80),
        params.get(("MONETARIO_SKU", "b_max"), 0.90),
        params.get(("MONETARIO_SKU", "c_max"), 0.97),
        params.get(("MONETARIO_SKU", "d_max"), 0.99),
    ))

    # Sales ABC SKU for display
    base = base.sort_values(["venta_u12", "sku_id"], ascending=[False, True]).reset_index(drop=True)
    total_sales = base["venta_u12"].sum()
    base["partic_ventas"] = np.where(total_sales > 0, base["venta_u12"] / total_sales, 0)
    base["acum_ventas"] = base["partic_ventas"].cumsum()
    base["abc_ventas"] = base["acum_ventas"].apply(lambda x: _classify_extended(
        x,
        params.get(("MONETARIO_SKU", "sa_max"), 0.50),
        params.get(("MONETARIO_SKU", "a_max"), 0.80),
        params.get(("MONETARIO_SKU", "b_max"), 0.90),
        params.get(("MONETARIO_SKU", "c_max"), 0.97),
        params.get(("MONETARIO_SKU", "d_max"), 0.99),
    ))

    # Variability / XYZ
    pcols = [f"p{i:02d}" for i in range(1, 13)]
    base["total_var"] = base[pcols].sum(axis=1)
    base["promedio"] = base[pcols].mean(axis=1)
    base["desv_std"] = base[pcols].std(axis=1, ddof=1).fillna(0)
    base["coef_variacion_cv"] = np.where(base["promedio"] > 0, base["desv_std"] / base["promedio"], np.nan)
    base["xyz"] = base["coef_variacion_cv"].apply(lambda x: _classify_xyz(
        x,
        params.get(("XYZ", "x_max"), 0.20),
        params.get(("XYZ", "y_max"), 0.50)
    ))

    # Logistic
    base = base.sort_values(["logistic_metric_u12", "sku_id"], ascending=[False, True]).reset_index(drop=True)
    total_log = base["logistic_metric_u12"].sum()
    base["partic_log"] = np.where(total_log > 0, base["logistic_metric_u12"] / total_log, 0)
    base["acum_log"] = base["partic_log"].cumsum()
    base["clasific_abc_pallets_eq"] = base["acum_log"].apply(lambda x: _classify_logistic(
        x,
        params.get(("ABC_LOGISTICO", "a_max"), 0.80),
        params.get(("ABC_LOGISTICO", "b_max"), 0.90),
    ))

    base["clasificacion_final_monetaria"] = base["clasific_abc_pond"].fillna("") + base["xyz"].fillna("")
    base["clasificacion_final_logistica"] = base["clasific_abc_pallets_eq"].fillna("") + base["xyz"].fillna("")

    # Visual 1 marca
    marca = base.groupby(["tipo_marca", "marca"], dropna=False).agg(
        cant_sku=("sku_id", "nunique"),
        venta_u12=("venta_u12", "sum"),
        mb_u12=("mb_u12", "sum"),
        inventario_prom_u12=("inventario_prom_u12", "sum")
    ).reset_index()
    marca["gmroi_u12"] = np.where(marca["inventario_prom_u12"] > 0, marca["mb_u12"] / marca["inventario_prom_u12"], 0)
    marca = marca.sort_values(["venta_u12", "marca"], ascending=[False, True]).reset_index(drop=True)
    total = marca["venta_u12"].sum()
    marca["partic"] = np.where(total > 0, marca["venta_u12"] / total, 0)
    marca["partic_acum"] = marca["partic"].cumsum()
    marca["abc_ventas"] = marca["partic_acum"].apply(lambda x: _classify_visual(
        x,
        params.get(("VISUAL_AGREGADO", "a_max"), 0.80),
        params.get(("VISUAL_AGREGADO", "b_max"), 0.90),
        params.get(("VISUAL_AGREGADO", "c_max"), 0.97),
        params.get(("VISUAL_AGREGADO", "d_max"), 0.99),
    ))

    # Visual 2 marca BU
    marca_bu = base.groupby(["tipo_marca", "marca", "marca_bu"], dropna=False).agg(
        cant_sku=("sku_id", "nunique"),
        venta_u12=("venta_u12", "sum"),
        mb_u12=("mb_u12", "sum"),
        inventario_prom_u12=("inventario_prom_u12", "sum")
    ).reset_index()
    marca_bu["gmroi_u12"] = np.where(marca_bu["inventario_prom_u12"] > 0, marca_bu["mb_u12"] / marca_bu["inventario_prom_u12"], 0)
    marca_bu = marca_bu.sort_values(["venta_u12", "marca_bu"], ascending=[False, True]).reset_index(drop=True)
    total = marca_bu["venta_u12"].sum()
    marca_bu["partic"] = np.where(total > 0, marca_bu["venta_u12"] / total, 0)
    marca_bu["partic_acum"] = marca_bu["partic"].cumsum()
    marca_bu["abc_ventas"] = marca_bu["partic_acum"].apply(lambda x: _classify_visual(
        x,
        params.get(("VISUAL_AGREGADO", "a_max"), 0.80),
        params.get(("VISUAL_AGREGADO", "b_max"), 0.90),
        params.get(("VISUAL_AGREGADO", "c_max"), 0.97),
        params.get(("VISUAL_AGREGADO", "d_max"), 0.99),
    ))

    # validations
    for _, r in base.iterrows():
        if pd.isna(r["sku_id"]):
            validaciones.append({"severidad":"ERROR","detalle":"sku_id vacío"})
        if r["inventario_prom_u12"] <= 0:
            validaciones.append({"severidad":"WARN","sku_id":r["sku_id"],"detalle":"Inventario promedio U12 <= 0"})
        if r["promedio"] <= 0:
            validaciones.append({"severidad":"WARN","sku_id":r["sku_id"],"detalle":"Promedio de variabilidad <= 0"})

    kpis = {
        "total_skus": int(base["sku_id"].nunique()),
        "total_ventas_u12": float(base["venta_u12"].sum()),
        "total_mb_u12": float(base["mb_u12"].sum()),
        "total_inventario_prom_u12": float(base["inventario_prom_u12"].sum()),
        "gmroi_portafolio": float(base["mb_u12"].sum() / base["inventario_prom_u12"].sum()) if base["inventario_prom_u12"].sum() > 0 else 0.0,
        "warnings": int(sum(1 for x in validaciones if x["severidad"]=="WARN")),
        "errors": int(sum(1 for x in validaciones if x["severidad"]=="ERROR")),
    }

    sku_out = base[[
        "tipo_marca","marca","marca_bu","sku_id","sku_codigo","sku_descripcion",
        "venta_u12","costo_u12","mb_u12","inventario_prom_u12","gmroi_u12","ir_12u",
        "partic_ventas","acum_ventas","abc_ventas","clasificacion_gmroi_u12",
        "score_gmroi_40","score_ventas_30","score_margen_30","puntaje_total_score",
        "clasific_abc_pond","clasific_abc_pallets_eq","coef_variacion_cv","xyz",
        "clasificacion_final_monetaria","clasificacion_final_logistica"
    ]].copy()
    return {"sku": sku_out, "marca": marca, "marca_bu": marca_bu, "base": base, "validaciones": pd.DataFrame(validaciones), "kpis": kpis}


def exportar_excel(resultados, ruta_output, filtros=None):
    wb = Workbook()
    wb.remove(wb.active)

    def add_df_sheet(name, df):
        ws = wb.create_sheet(title=name[:31])
        if df is None or df.empty:
            ws["A1"] = "Sin datos"
            return ws
        ws.append(list(df.columns))
        for row in df.itertuples(index=False):
            ws.append(list(row))
        # style header
        fill = PatternFill("solid", fgColor="0F5B78")
        font = Font(color="FFFFFF", bold=True)
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        # widths
        for col_idx, col in enumerate(df.columns, start=1):
            maxlen = max(len(str(col)), max((len(str(v)) for v in df.iloc[:, col_idx-1].head(200).fillna("").astype(str)), default=0))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(maxlen + 2, 12), 28)
        ws.freeze_panes = "A2"
        return ws

    # Visual sheets
    add_df_sheet("VISUAL_1_MARCA", resultados["marca"])
    add_df_sheet("VISUAL_2_MARCA_BU", resultados["marca_bu"])
    add_df_sheet("VISUAL_3_SKU", resultados["sku"])
    add_df_sheet("DETALLE_LOGISTICO", resultados["base"][["tipo_marca","marca","marca_bu","sku_id","sku_descripcion","logistic_metric_u12","partic_log","acum_log","clasific_abc_pallets_eq","xyz","clasificacion_final_logistica"]].copy())
    add_df_sheet("VALIDACIONES", resultados["validaciones"] if not resultados["validaciones"].empty else pd.DataFrame([{"estado":"Sin validaciones críticas"}]))
    add_df_sheet("MEMORIA_CALCULO", pd.DataFrame([
        {"Concepto":"MB U12","Regla":"Venta U12 - Costo U12"},
        {"Concepto":"GMROI U12","Regla":"MB U12 / Inventario promedio U12"},
        {"Concepto":"Score GMROI (40%)","Regla":"(GMROI SKU / GMROI máximo positivo del subconjunto) * 40%"},
        {"Concepto":"Score Ventas (30%)","Regla":"(Venta U12 SKU / Venta U12 máxima del subconjunto) * 30%"},
        {"Concepto":"Score Margen (30%)","Regla":"(MB U12 SKU / MB U12 máximo positivo del subconjunto) * 30%"},
        {"Concepto":"Puntaje total","Regla":"Score GMROI + Score Ventas + Score Margen"},
        {"Concepto":"ABC monetario SKU","Regla":"SA<=50%, A<=80%, B<=90%, C<97%, D<99%, E>=99% sobre acumulado del puntaje total"},
        {"Concepto":"XYZ","Regla":"CV = Desv.Std / Promedio; X<=0.20, Y<=0.50, Z>0.50"},
        {"Concepto":"ABC logístico","Regla":"A<=80%, B<=90%, C>90% sobre acumulado de la métrica logística"},
        {"Concepto":"Drill-down","Regla":"Si se filtra por tipo_marca, marca, marca_bu o SKU, todos los cálculos se recalculan solo sobre el subconjunto filtrado"},
    ]))
    # KPI
    add_df_sheet("KPIS", pd.DataFrame([resultados["kpis"]]))
    # LOG
    log_df = pd.DataFrame([{
        "fecha_ejecucion": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "filtros": json.dumps(filtros or {}, ensure_ascii=False),
        "total_registros_sku": len(resultados["sku"]),
    }])
    add_df_sheet("LOG", log_df)

    # number formats
    for ws in wb.worksheets:
        headers = [c.value for c in ws[1]] if ws.max_row >= 1 else []
        money_cols = {"venta_u12","costo_u12","mb_u12","inventario_prom_u12","total_ventas_u12","total_mb_u12","total_inventario_prom_u12"}
        pct_cols = {"partic_ventas","acum_ventas","partic","partic_acum","partic_log","acum_log","coef_variacion_cv"}
        for j,h in enumerate(headers, start=1):
            if h in money_cols:
                for i in range(2, ws.max_row+1):
                    ws.cell(i,j).number_format = '$#,##0.00;[Red]($#,##0.00)'
            elif h in pct_cols:
                for i in range(2, ws.max_row+1):
                    ws.cell(i,j).number_format = '0.0%'
            elif h == "gmroi_u12":
                for i in range(2, ws.max_row+1):
                    ws.cell(i,j).number_format = '0.00'
    wb.save(ruta_output)
    # verify reopen
    load_workbook(ruta_output)


def procesar_t01(ruta_input, ruta_output, filtros=None):
    cat, mon, var, log, params = cargar_datos(ruta_input)
    cat_f, mon_f, var_f, log_f = _filtrar(cat, mon, var, log, filtros or {})
    res = procesar(cat_f, mon_f, var_f, log_f, params)
    exportar_excel(res, ruta_output, filtros=filtros)
    return res


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 3:
        print("Uso: py procesador_t01.py input.xlsx output.xlsx")
        raise SystemExit(1)
    procesar_t01(sys.argv[1], sys.argv[2], filtros={})
    print(f"Archivo generado: {sys.argv[2]}")
