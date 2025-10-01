import re
import sys
import os
import tempfile
from io import BytesIO

import pandas as pd
import matplotlib.pyplot as plt
import streamlit as st

# ==============================
# Page config
# ==============================
st.set_page_config(page_title="Dashboard P&G 2025 vs 2024", layout="wide")

st.title("📊 Dashboard 2025 vs 2024 — Producción e Ingresos")
st.caption(
    "Sube **uno o dos** Excel. Si alguno es **.xls (antiguo)** lo convierto automáticamente a **.xlsx**. "
    "Detecto secciones, grafico 2025 vs 2024 y genero un **resumen ejecutivo**."
)

# ==============================
# Escala de dinero (B = billones o billions)
# ==============================
# "anglo": B = 1e9 (mil millones) | "latam": B = 1e12 (billones)
MONEY_SCALE = "latam"

# ==============================
# Helpers: formateo y utilidades varias
# ==============================
INVALID_EXCEL_CHARS = set(r'[]:*?/\\')

def safe_sheet_name(name: str) -> str:
    s = ''.join(ch for ch in str(name) if ch not in INVALID_EXCEL_CHARS).strip()
    return (s or "Sheet")[:31]

def unique_sheet_name(base: str, used: set) -> str:
    base = safe_sheet_name(base)
    name = base; i = 2
    while name in used:
        suffix = f"_{i}"
        name = safe_sheet_name(base[:31-len(suffix)] + suffix)
        i += 1
    used.add(name); return name

def _to_float(x):
    try:
        if x is None or (isinstance(x, float) and pd.isna(x)):
            return None
        s = str(x).replace(",", "").strip()
        return float(s)
    except Exception:
        return None

def human_money(v, scale=MONEY_SCALE):
    if v is None or pd.isna(v): return "—"
    n = float(v); absn = abs(n)
    if scale == "latam":   # B = 1e12 (billones)
        if absn >= 1e12:  return f"{n/1e12:.2f} B"
        if absn >= 1e6:   return f"{n/1e6:.2f} M"
        if absn >= 1e3:   return f"{n/1e3:.2f} K"
        return f"{n:,.0f}"
    else:                 # anglo: B = 1e9
        if absn >= 1e9:   return f"{n/1e9:.2f} B"
        if absn >= 1e6:   return f"{n/1e6:.2f} M"
        if absn >= 1e3:   return f"{n/1e3:.2f} K"
        return f"{n:,.0f}"

def pct(v):
    return "—" if v is None or pd.isna(v) else f"{v:+.2f}%"

# ==============================
# Verificación simple: .xlsx requerido (con guía si suben .xls)
# ==============================
def ensure_xlsx(uploaded_file):
    """Permite .xlsx. Si es .xls, muestra instrucciones para convertir y detiene la app."""
    name = uploaded_file.name
    low = name.lower()

    if low.endswith(".xlsx"):
        return uploaded_file  # OK

    if low.endswith(".xls"):
        st.error(f"'{name}' está en formato **.xls** (antiguo). Convierte a **.xlsx** y vuelve a cargarlo.")
        with st.expander("Cómo convertirlo en Microsoft Excel (paso a paso)", expanded=True):
            st.markdown("""
1. **Abre** el archivo `.xls` en **Microsoft Excel**.  
2. Ve a **Archivo → Guardar como**.  
3. En **Tipo** (o **Formato**), elige **Libro de Excel (*.xlsx)**.  
4. **Guarda** el archivo.  
5. Verifica que la hoja **GRÁFICAS** siga existiendo y conserve las filas de **PRODUCCION TN** e **INGRESOS**.  
6. **Vuelve aquí** y sube el `.xlsx`.
            """)
        with st.expander("¿No tienes Excel? Alternativas rápidas"):
            st.markdown("""
- **LibreOffice Calc**: *Archivo → Guardar como → Formato: .xlsx*.  
- **Google Sheets**: *Sube el .xls → Archivo → Descargar → Microsoft Excel (.xlsx)*.  
            """)
        st.stop()

    st.error("Formato no soportado. Sube archivos .xlsx o .xls.")
    st.stop()

# ==============================
# Detección de secciones y extracción de métricas
# ==============================
def looks_like_section(s: str) -> bool:
    blacklist_metrics = {
        "PERIODO", "DIFERENCIA", "%", "NAN", "NONE", "TOTAL",
        "INGRESOS", "PRODUCCION TN", "PRODUCCIÓN TN",
        "GASTOS", "GASTO", "COSTO", "COSTOS", "COSTOS PRODUCCION", "COSTOS PRODUCCIÓN",
        "COSTO + GASTOS $"
    }
    su = s.upper().strip()
    if not su or su in blacklist_metrics:
        return False
    if not re.search(r"[A-Za-zÁÉÍÓÚÜÑ]", s):
        return False
    if re.search(r"[\d$%]", s):
        return False
    return True

def find_group_title(df, row_idx, col_idx):
    for r in range(row_idx, -1, -1):
        val = df.iat[r, col_idx]
        if pd.isna(val): continue
        s = str(val).strip()
        if looks_like_section(s): return s
    for r in range(df.shape[0]):
        val = df.iat[r, col_idx]
        if pd.notna(val):
            s = str(val).strip()
            if looks_like_section(s): return s
    return f"Grupo_{col_idx}"

def extract_metric_wide(df: pd.DataFrame, keyword_variants):
    res = []
    nrows, ncols = df.shape
    kv = {k.upper() for k in keyword_variants}
    for r in range(nrows):
        for c in range(ncols):
            val = df.iat[r, c]
            if pd.isna(val): continue
            sval = str(val).strip().upper()
            if any(k in sval for k in kv):
                if c + 2 >= ncols: continue
                v2025 = _to_float(df.iat[r, c + 1])
                v2024 = _to_float(df.iat[r, c + 2])
                if v2025 is None or v2024 is None: continue
                label = find_group_title(df, r - 1, c)
                var_pct = ((v2025 - v2024) / v2024 * 100) if v2024 else None
                res.append({"Sección": label, "2025": v2025, "2024": v2024, "Variación %": var_pct})
    if not res:
        return pd.DataFrame(columns=["Sección", "2025", "2024", "Variación %"])
    out = pd.DataFrame(res)
    out["__sec"] = (
        out["Sección"].astype(str)
        .str.replace(r"\s+", " ", regex=True)
        .str.strip()
        .str.upper()
    )
    out = out.sort_values(["__sec", "2025"], ascending=[True, False]).drop_duplicates("__sec")
    out = out.drop(columns="__sec").reset_index(drop=True)
    return out

def read_graph_sheet(file):
    try:
        xls = pd.ExcelFile(file)
    except Exception as e:
        return None, None, f"No se pudo abrir el archivo: {e}"
    sheet_candidates = ["GRÁFICAS", "GRAFICAS", "Gráficas", "Graficas", "graficas", "gráficas"]
    sheet_name = None
    for s in xls.sheet_names:
        if s in sheet_candidates:
            sheet_name = s
            break
    if sheet_name is None:
        sheet_name = xls.sheet_names[0]
        warn = f"No se encontró hoja 'GRÁFICAS'. Se usará la hoja '{sheet_name}'."
    else:
        warn = None
    try:
        df_raw = pd.read_excel(file, sheet_name=sheet_name)
        df = df_raw.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
        return df, sheet_name, warn
    except Exception as e:
        return None, sheet_name, f"No se pudo leer la hoja '{sheet_name}': {e}"

def analyze_file(file, label):
    df, sheet, warn = read_graph_sheet(file)
    if warn: st.warning(f"{label}: {warn}")
    if df is None:
        st.error(f"{label}: no se pudo procesar.")
        return {"label": label, "prod_df": pd.DataFrame(), "ing_df": pd.DataFrame()}
    prod_df = extract_metric_wide(df, {"PRODUCCION TN", "PRODUCCIÓN TN"})
    ing_df  = extract_metric_wide(df, {"INGRESOS"})
    return {"label": label, "prod_df": prod_df, "ing_df": ing_df}

def append_consolidado(df: pd.DataFrame, nombre="Consolidado"):
    if df is None or df.empty: return df
    if (df["Sección"].str.strip().str.upper() == nombre.upper()).any(): return df
    row = {"Sección": nombre, "2025": df["2025"].sum(), "2024": df["2024"].sum()}
    row["Variación %"] = ((row["2025"] - row["2024"]) / row["2024"] * 100) if row["2024"] else None
    return pd.concat([df, pd.DataFrame([row])], ignore_index=True)

def format_numeric(df, exclude=("Sección",)):
    if df is None or df.empty: return {}
    num_cols = [c for c in df.columns if c not in exclude]
    fmts = {c: "{:,.0f}" for c in num_cols}
    if "Variación %" in df.columns:
        fmts["Variación %"] = "{:+.2f}"
    return fmts

def barplot(df_indexed, title, ylabel):
    df_plot = df_indexed.copy().fillna(0)
    fig, ax = plt.subplots(figsize=(9, 4))
    df_plot.plot(kind="bar", ax=ax)
    ax.set_title(title); ax.set_ylabel(ylabel)
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    ax.tick_params(axis="x", rotation=0)
    st.pyplot(fig, use_container_width=True)
    plt.close(fig)

def executive_summary(prod_df, ing_df):
    lines = []
    if prod_df is not None and not prod_df.empty:
        t25, t24 = prod_df["2025"].sum(), prod_df["2024"].sum()
        v = ((t25 - t24)/t24*100) if t24 else None
        lines.append("### 🏭 Producción (Toneladas)")
        st.dataframe(prod_df.style.format({"2025":"{:,.0f}","2024":"{:,.0f}","Variación %":"{:+.2f}"}), use_container_width=True)
        lines.append(f"- **Consolidado**: {t25:,.0f} vs {t24:,.0f} (**{pct(v)}**).")
        tmp = prod_df.copy(); tmp["Δ"] = tmp["2025"] - tmp["2024"]
        lines.append(f"- Mayor **subida**: **{tmp.sort_values('Δ', ascending=False).iloc[0]['Sección']}** "
                     f"(+{tmp['Δ'].max():,.0f} t).")
        lines.append(f"- Mayor **caída**: **{tmp.sort_values('Δ', ascending=True).iloc[0]['Sección']}** "
                     f"({tmp['Δ'].min():,.0f} t).")
    if ing_df is not None and not ing_df.empty:
        i25, i24 = ing_df["2025"].sum(), ing_df["2024"].sum()
        v = ((i25 - i24)/i24*100) if i24 else None
        lines.append("\n### 💵 Ingresos ($ COP)")
        st.dataframe(ing_df.style.format({"2025":"{:,.0f}","2024":"{:,.0f}","Variación %":"{:+.2f}"}), use_container_width=True)
        lines.append(f"- **Consolidado**: {human_money(i25)} vs {human_money(i24)} (**{pct(v)}**).")
    if lines: st.markdown("\n".join(lines))

# ==============================
# Upload (card) — acepta .xlsx y .xls
# ==============================
# Upload (card)
with st.container(border=True):
    st.subheader("📥 Cargar archivos")
    raw_files = st.file_uploader(
        "Arrastra o selecciona **1 o 2** archivos (.xlsx recomendado; si subes .xls te mostraré cómo convertirlo).",
        type=["xlsx", "xls"], accept_multiple_files=True, key="uploader"
    )
    st.caption("Se espera una hoja **GRÁFICAS** con filas que contengan 'PRODUCCION TN' e 'INGRESOS'.")

if not raw_files:
    st.info("Sube al menos un archivo para comenzar.")
    st.stop()

if len(raw_files) > 2:
    st.warning("Solo se procesarán los primeros **2** archivos.")
    raw_files = raw_files[:2]

# ✅ Validación (sin conversión automática)
processed_files = [ensure_xlsx(f) for f in raw_files]

# ==============================
# Procesar y renderizar dashboard
# ==============================
results = []
for i, f in enumerate(processed_files, start=1):
    results.append(analyze_file(f, f"Archivo {i}: {getattr(f, 'name', f'File {i}') }"))

# Tabs: uno por archivo + comparativo
tab_labels = [f"📁 {r['label']}" for r in results]
if len(results) == 2:
    tab_labels.append("🆚 Comparativo")
tabs = st.tabs(tab_labels)

# ---- Por archivo (cards + resumen) ----
for idx, r in enumerate(results):
    with tabs[idx]:
        st.markdown(f"### {r['label']}")
        prod_df = append_consolidado(r["prod_df"])
        ing_df  = append_consolidado(r["ing_df"])

        # KPIs
        with st.container(border=True):
            st.subheader("🔎 KPIs")
            col1, col2, col3 = st.columns(3)
            if prod_df is not None and not prod_df.empty:
                t25, t24 = prod_df["2025"].sum(), prod_df["2024"].sum()
                varp = ((t25 - t24)/t24*100) if t24 else None
                col1.metric("Producción total 2025 (t)", f"{t25:,.0f}", None if varp is None else f"{varp:.2f}% vs 2024")
            else:
                col1.metric("Producción total 2025 (t)", "—")
            if ing_df is not None and not ing_df.empty:
                i25, i24 = ing_df["2025"].sum(), ing_df["2024"].sum()
                vari = ((i25 - i24)/i24*100) if i24 else None
                col2.metric("Ingresos 2025 (COP)", human_money(i25), None if vari is None else f"{vari:.2f}% vs 2024")
            else:
                col2.metric("Ingresos 2025 (COP)", "—")
            col3.metric("Año base", "2024")

        # Producción — gráfica primero, luego tabla
        if prod_df is not None and not prod_df.empty:
            with st.container(border=True):
                st.subheader("🏭 Producción — 2025 vs 2024")
                barplot(prod_df.set_index("Sección")[["2025","2024"]], "Producción (Toneladas) 2025 vs 2024", "Toneladas")
                st.dataframe(prod_df.style.format({"2025":"{:,.0f}","2024":"{:,.0f}","Variación %":"{:+.2f}"}), use_container_width=True)

        # Ingresos — gráfica primero, luego tabla
        if ing_df is not None and not ing_df.empty:
            with st.container(border=True):
                st.subheader("💵 Ingresos — 2025 vs 2024")
                barplot(ing_df.set_index("Sección")[["2025","2024"]], "Ingresos ($) 2025 vs 2024", "Pesos COP")
                st.dataframe(ing_df.style.format({"2025":"{:,.0f}","2024":"{:,.0f}","Variación %":"{:+.2f}"}), use_container_width=True)

        # Resumen
        with st.container(border=True):
            st.subheader("🧾 Resumen Ejecutivo")
            executive_summary(prod_df, ing_df)

# ---- Tab comparativo (si hay 2 archivos) ----
if len(results) == 2:
    with tabs[-1]:
        left, right = results[0], results[1]
        label_left, label_right = left["label"], right["label"]
        prod_left = append_consolidado(left["prod_df"])
        prod_right = append_consolidado(right["prod_df"])
        ing_left  = append_consolidado(left["ing_df"])
        ing_right = append_consolidado(right["ing_df"])

        with st.container(border=True):
            st.subheader("📌 KPIs comparativos (totales)")
            colA, colB = st.columns(2)
            if prod_left is not None and not prod_left.empty and prod_right is not None and not prod_right.empty:
                A25, A24 = prod_left["2025"].sum(), prod_left["2024"].sum()
                B25, B24 = prod_right["2025"].sum(), prod_right["2024"].sum()
                colA.metric(f"Producción 2025 — {label_left}", f"{A25:,.0f}", f"{((A25-A24)/A24*100):.2f}% vs 2024" if A24 else None)
                colB.metric(f"Producción 2025 — {label_right}", f"{B25:,.0f}", f"{((B25-B24)/B24*100):.2f}% vs 2024" if B24 else None)
            if ing_left is not None and not ing_left.empty and ing_right is not None and not ing_right.empty:
                A25, A24 = ing_left["2025"].sum(), ing_left["2024"].sum()
                B25, B24 = ing_right["2025"].sum(), ing_right["2024"].sum()
                colA.metric(f"Ingresos 2025 — {label_left}", human_money(A25), f"{((A25-A24)/A24*100):.2f}% vs 2024" if A24 else None)
                colB.metric(f"Ingresos 2025 — {label_right}", human_money(B25), f"{((B25-B24)/B24*100):.2f}% vs 2024" if B24 else None)

        if prod_left is not None and not prod_left.empty and prod_right is not None and not prod_right.empty:
            with st.container(border=True):
                st.subheader("🏭 Producción — comparativo por sección")
                comp_prod = prod_left.rename(columns={"2025":f"2025_{label_left}","2024":f"2024_{label_left}"})[
                    ["Sección", f"2025_{label_left}", f"2024_{label_left}"]
                ].merge(
                    prod_right.rename(columns={"2025":f"2025_{label_right}","2024":f"2024_{label_right}"})[
                        ["Sección", f"2025_{label_right}", f"2024_{label_right}"]
                    ],
                    on="Sección", how="outer"
                )
                st.dataframe(comp_prod.style.format({c:"{:,.0f}" for c in comp_prod.columns if c!="Sección"}), use_container_width=True)

        if ing_left is not None and not ing_left.empty and ing_right is not None and not ing_right.empty:
            with st.container(border=True):
                st.subheader("💵 Ingresos — comparativo por sección")
                comp_ing = ing_left.rename(columns={"2025":f"2025_{label_left}","2024":f"2024_{label_left}"})[
                    ["Sección", f"2025_{label_left}", f"2024_{label_left}"]
                ].merge(
                    ing_right.rename(columns={"2025":f"2025_{label_right}","2024":f"2024_{label_right}"})[
                        ["Sección", f"2025_{label_right}", f"2024_{label_right}"]
                    ],
                    on="Sección", how="outer"
                )
                st.dataframe(comp_ing.style.format({c:"{:,.0f}" for c in comp_ing.columns if c!="Sección"}), use_container_width=True)

        # Export comparativos (con fallback de engine y sheet names seguros)
        with st.container(border=True):
            st.subheader("⬇️ Descargar comparativos")
            try:
                try:
                    import xlsxwriter  # noqa: F401
                    excel_engine = "xlsxwriter"
                except Exception:
                    excel_engine = "openpyxl"

                buffer = BytesIO()
                used = set()

                def write_df(writer, df, base):
                    if df is None or df.empty: return
                    sheet = unique_sheet_name(base, used)
                    df.to_excel(writer, sheet_name=sheet, index=False)

                with pd.ExcelWriter(buffer, engine=excel_engine) as writer:
                    write_df(writer, prod_left,  f"Prod_{label_left}")
                    write_df(writer, ing_left,   f"Ing_{label_left}")
                    write_df(writer, prod_right, f"Prod_{label_right}")
                    write_df(writer, ing_right,  f"Ing_{label_right}")
                    try: write_df(writer, comp_prod, "Comp_Produccion")
                    except Exception: pass
                    try: write_df(writer, comp_ing,  "Comp_Ingresos")
                    except Exception: pass

                st.download_button(
                    "📥 Descargar Excel de comparativos",
                    data=buffer.getvalue(),
                    file_name="comparativos_pg.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            except Exception as e:
                st.error(f"No se pudo generar el Excel de comparativos: {e}")

# ==============================