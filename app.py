import io
import os
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="Dashboard de Incidencias (Corte 6:00 AM)",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Control y Seguimiento de Incidencias — Corte 6:00 AM")

ARCHIVO_EXCEL = "resultado_unificado.xlsx"
COLOR_PA_INICIO = "#D9E2F3"
COLOR_RECIBIDOS = "#e9f056"
COLOR_EE_CIERRE = "#93c5fd"
COLOR_FINALIZADOS = "#1d4ed8"

meses_es = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}
meses_upper = {k: v.upper() for k, v in meses_es.items()}
meses_inv_upper = {v.upper(): k for k, v in meses_es.items()}


# ==========================================
# 1. FUNCIONES DE LIMPIEZA Y CARGA DE HOJAS
# ==========================================
def _limpiar_consolidado(df, col_entidad):
    if df.empty:
        return df
    for col in df.columns:
        df[col] = df[col].fillna("").astype(str).str.strip()
        df[col] = df[col].replace(["NAN", "NONE", "NAT"], "", regex=False)
    if "ESTADO" in df.columns:
        df["ESTADO"] = df["ESTADO"].str.upper()
    if col_entidad in df.columns:
        df[col_entidad] = df[col_entidad].str.upper()
    if "RECEPCIÓN" in df.columns:
        df["RECEPCION_DT"] = pd.to_datetime(
            df["RECEPCIÓN"], format="%d-%m-%y %I:%M %p", errors="coerce"
        )
    if "FINALIZACIÓN" in df.columns:
        df["FINALIZACION_DT"] = pd.to_datetime(
            df["FINALIZACIÓN"], format="%d-%m-%y %I:%M %p", errors="coerce"
        )
    return df


def _limpiar_resumen(df, col_entidad=None):
    if df.empty:
        return df
    df.columns = [str(c).strip().upper() for c in df.columns]
    if col_entidad and col_entidad in df.columns:
        df[col_entidad] = df[col_entidad].fillna("").astype(str).str.strip().str.upper()
    if "FECHA OPERATIVA" in df.columns:
        df["FECHA_DT"] = pd.to_datetime(
            df["FECHA OPERATIVA"].astype(str).str.strip(),
            format="%d-%m-%Y",
            errors="coerce",
        )
        mask_nat = df["FECHA_DT"].isna()
        if mask_nat.any():
            df.loc[mask_nat, "FECHA_DT"] = pd.to_datetime(
                df.loc[mask_nat, "FECHA OPERATIVA"], errors="coerce"
            )
        df = df.dropna(subset=["FECHA_DT"]).sort_values("FECHA_DT").reset_index(drop=True)
        df["ANIO"] = df["FECHA_DT"].dt.year
        df["MES"] = df["FECHA_DT"].dt.month

    cols_num = [
        "PENDIENTES INICIO (6 AM)",
        "RECIBIDOS",
        "FINALIZADOS",
        "EN EJECUCIÓN CIERRE (6 AM)",
        "PENDIENTES CIERRE (6 AM)",
    ]
    for c in cols_num:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0).astype(int)

    if "PENDIENTES INICIO (6 AM)" in df.columns and "RECIBIDOS" in df.columns:
        df["TOTAL"] = df["PENDIENTES INICIO (6 AM)"] + df["RECIBIDOS"]

    return df


def _limpiar_matriz(df, col_entidad):
    if df.empty:
        return df
    df.columns = [str(c).strip() for c in df.columns]
    if col_entidad in df.columns:
        df[col_entidad] = df[col_entidad].fillna("").astype(str).str.strip().str.upper()
    return df


def _limpiar_resumen_mensual_lara(df):
    """Limpia la hoja 'Resumen Mensual Lara' (AÑO, MES, RECIBIDOS, FINALIZADOS (FO))."""
    if df.empty:
        return df
    df.columns = [str(c).strip().upper() for c in df.columns]
    if "AÑO" not in df.columns or "MES" not in df.columns:
        return pd.DataFrame()

    df["AÑO_STR"] = df["AÑO"].fillna("").astype(str).str.strip().str.upper()
    df = df[df["AÑO_STR"].str.isdigit()].copy()
    if df.empty:
        return pd.DataFrame()

    df["ANIO"] = df["AÑO_STR"].astype(int)
    df["MES_STR"] = df["MES"].fillna("").astype(str).str.strip().str.upper()
    df["MES_NUM"] = df["MES_STR"].map(meses_inv_upper)
    df = df.dropna(subset=["MES_NUM"]).copy()
    df["MES_NUM"] = df["MES_NUM"].astype(int)

    df["RECIBIDOS"] = pd.to_numeric(df.get("RECIBIDOS", 0), errors="coerce").fillna(0).astype(int)
    col_fin = "FINALIZADOS (FO)" if "FINALIZADOS (FO)" in df.columns else "FINALIZADOS"
    df["ATENDIDOS"] = pd.to_numeric(df.get(col_fin, 0), errors="coerce").fillna(0).astype(int)

    return df[["ANIO", "MES_NUM", "MES_STR", "RECIBIDOS", "ATENDIDOS"]].sort_values(["ANIO", "MES_NUM"]).reset_index(drop=True)


def _render_bloque_anual(
    df_anual_anio,
    titulo_ambito,
    sufijo_key,
    anio_anual,
    etiqueta_eje_y="Cantidad de Incidencias",
):
    """Renderiza los 4 KPIs, gráfico (barra Recibidos, curva Atendidos y promedios), tabla y descargas."""
    tot_rec_anual = int(df_anual_anio["RECIBIDOS"].sum())
    tot_atend_anual = int(df_anual_anio["ATENDIDOS"].sum())
    prom_rec_anual = float(df_anual_anio["RECIBIDOS"].mean())
    prom_atend_anual = float(df_anual_anio["ATENDIDOS"].mean())

    ym1, ym2, ym3, ym4 = st.columns(4)
    ym1.metric(f"📥 Total Recibidos ({anio_anual})", f"{tot_rec_anual:,}")
    ym2.metric(f"✅ Total Atendidos ({anio_anual})", f"{tot_atend_anual:,}")
    ym3.metric("📈 Prom. Mensual Recibidos", f"{prom_rec_anual:,.1f}")
    ym4.metric("📉 Prom. Mensual Atendidos", f"{prom_atend_anual:,.1f}")
    st.divider()

    textos_recibidos = [f"{v:,}" for v in df_anual_anio["RECIBIDOS"]]
    textos_atendidos = [f"<b>{v:,}</b>" for v in df_anual_anio["ATENDIDOS"]]

    fig_anual = go.Figure()
    fig_anual.add_trace(go.Bar(
        x=df_anual_anio["MES"],
        y=df_anual_anio["RECIBIDOS"],
        name="Recibidos",
        marker_color=COLOR_RECIBIDOS,
        text=textos_recibidos,
        textposition="inside",
        insidetextanchor="middle",
        textfont=dict(color="black", size=14, weight="normal"),
    ))
    fig_anual.add_trace(go.Scatter(
        x=df_anual_anio["MES"],
        y=df_anual_anio["ATENDIDOS"],
        name="Atendidos",
        mode="lines+markers+text",
        text=textos_atendidos,
        textposition="top center",
        textfont=dict(color=COLOR_FINALIZADOS, size=14, weight="bold"),
        marker=dict(size=8, color=COLOR_FINALIZADOS),
        line=dict(color=COLOR_FINALIZADOS, width=3, shape="spline"),
        cliponaxis=False,
    ))
    fig_anual.add_trace(go.Scatter(
        x=df_anual_anio["MES"],
        y=[round(prom_rec_anual, 1)] * len(df_anual_anio),
        name=f"Prom. Recibidos ({prom_rec_anual:,.1f}/mes)",
        mode="lines",
        line=dict(color="#d97706", width=2.5, dash="dash"),
    ))
    fig_anual.add_trace(go.Scatter(
        x=df_anual_anio["MES"],
        y=[round(prom_atend_anual, 1)] * len(df_anual_anio),
        name=f"Prom. Atendidos ({prom_atend_anual:,.1f}/mes)",
        mode="lines",
        line=dict(color="#16a34a", width=2.5, dash="dot"),
    ))
    fig_anual.update_layout(
        title=f"<b>Recibidos vs. Atendidos por Mes ({titulo_ambito}) — {anio_anual}</b>",
        bargap=0.28,
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="bottom", y=1.05, xanchor="right", x=1),
        xaxis=dict(
            title=dict(text="<b>Mes</b>", font=dict(color="#000000", size=14)),
            tickfont=dict(color="#000000", size=14),
        ),
        yaxis=dict(
            title=dict(text=f"<b>{etiqueta_eje_y}</b>", font=dict(color="#000000", size=14)),
            tickfont=dict(color="#000000", size=14),
        ),
    )

    config_descarga = {
        "toImageButtonOptions": {
            "format": "png",
            "filename": f"grafica_anual_{sufijo_key}_{anio_anual}",
            "height": 700,
            "width": 1400,
            "scale": 2,
        },
        "displaylogo": False,
    }
    st.plotly_chart(
        fig_anual,
        use_container_width=True,
        config=config_descarga,
        key=f"fig_anual_{sufijo_key}_{anio_anual}",
    )

    df_tabla = df_anual_anio[["MES", "RECIBIDOS", "ATENDIDOS", "DIFERENCIA (ATEND - REC)"]].copy()
    st.dataframe(df_tabla, use_container_width=True, hide_index=True)

    col_dl1, col_dl2, _ = st.columns([1.3, 1.3, 2])
    with col_dl1:
        buf_y = io.BytesIO()
        with pd.ExcelWriter(buf_y, engine="openpyxl") as writer:
            df_tabla.to_excel(writer, index=False, sheet_name="Seguimiento_Anual")
        st.download_button(
            f"⬇️ Descargar Tabla Excel (.xlsx)",
            buf_y.getvalue(),
            file_name=f"seguimiento_anual_{sufijo_key}_{anio_anual}.xlsx",
            key=f"dl_anual_{sufijo_key}_{anio_anual}",
        )

    with col_dl2:
        try:
            img_bytes = fig_anual.to_image(format="png", width=1400, height=700, scale=2)
            st.download_button(
                "🖼️ Descargar Gráfica (.png)",
                data=img_bytes,
                file_name=f"grafica_anual_{sufijo_key}_{anio_anual}.png",
                mime="image/png",
                key=f"dl_img_anual_{sufijo_key}_{anio_anual}",
            )
        except Exception:
            st.caption("💡 Usa el ícono de cámara 📷 en la esquina superior derecha del gráfico para guardar la imagen en HD.")


@st.cache_data
def cargar_excel_completo():
    if not os.path.exists(ARCHIVO_EXCEL):
        return None

    xl = pd.ExcelFile(ARCHIVO_EXCEL)
    hojas = {h.strip().lower(): h for h in xl.sheet_names}

    datos = {
        "iribarren": {
            "consolidado": pd.DataFrame(),
            "resumen": pd.DataFrame(),
            "matriz": pd.DataFrame(),
        },
        "foraneos": {
            "consolidado": pd.DataFrame(),
            "resumen": pd.DataFrame(),
            "matriz": pd.DataFrame(),
        },
        "lara_mensual": pd.DataFrame(),
    }

    if "consolidado zonas" in hojas:
        datos["iribarren"]["consolidado"] = _limpiar_consolidado(
            pd.read_excel(xl, sheet_name=hojas["consolidado zonas"], dtype=str), "ZONA"
        )
    if "resumen diario 6am" in hojas:
        datos["iribarren"]["resumen"] = _limpiar_resumen(
            pd.read_excel(xl, sheet_name=hojas["resumen diario 6am"])
        )
    if "matriz zonas 6am" in hojas:
        datos["iribarren"]["matriz"] = _limpiar_matriz(
            pd.read_excel(xl, sheet_name=hojas["matriz zonas 6am"]), "ZONA"
        )

    for posible_cons in ["consolidado municipios", "consolidado municipio"]:
        if posible_cons in hojas:
            datos["foraneos"]["consolidado"] = _limpiar_consolidado(
                pd.read_excel(xl, sheet_name=hojas[posible_cons], dtype=str), "MUNICIPIO"
            )
            break

    for posible_res in ["resumen municipios 6am", "resumen municipio 6am"]:
        if posible_res in hojas:
            datos["foraneos"]["resumen"] = _limpiar_resumen(
                pd.read_excel(xl, sheet_name=hojas[posible_res]), col_entidad="MUNICIPIO"
            )
            break

    for posible_mat in ["matriz municipios 6am", "matriz municipio 6am"]:
        if posible_mat in hojas:
            datos["foraneos"]["matriz"] = _limpiar_matriz(
                pd.read_excel(xl, sheet_name=hojas[posible_mat]), "MUNICIPIO"
            )
            break

    if "resumen mensual lara" in hojas:
        datos["lara_mensual"] = _limpiar_resumen_mensual_lara(
            pd.read_excel(xl, sheet_name=hojas["resumen mensual lara"], dtype=str)
        )

    return datos


datos = cargar_excel_completo()

if datos is None:
    st.warning(f"⚠️ No se encontró el archivo `{ARCHIVO_EXCEL}`. Genera el archivo desde tu procesador de TXT y recarga.")
    st.stop()


# ==========================================
# 2. SELECTOR PRINCIPAL DE ÁMBITO
# ==========================================
with st.sidebar:
    st.header("🧭 Ámbito de Análisis")
    ambito = st.radio(
        "Seleccione el conjunto de datos:",
        options=["Iribarren", "Foráneos", "Lara"],
        index=0,
        key="selector_ambito",
    )
    st.caption("Los datos se analizan por separado o consolidados en Lara.")


# ==========================================
# 3. VISTA EXCLUSIVA PARA LARA
# ==========================================
if ambito == "Lara":
    st.subheader("📈 Seguimiento Anual — Estado Lara")
    df_lara_m = datos["lara_mensual"]

    if df_lara_m.empty:
        st.info("No se encontraron registros válidos en la hoja 'Resumen Mensual Lara'.")
    else:
        col_l1, _ = st.columns([1, 3])
        anios_lara = sorted(df_lara_m["ANIO"].unique().tolist())
        idx_al = anios_lara.index(2026) if 2026 in anios_lara else len(anios_lara) - 1
        with col_l1:
            anio_lara_sel = st.selectbox("Seleccione el Año:", anios_lara, index=idx_al, key="t2_anio_lara")

        df_la = df_lara_m[df_lara_m["ANIO"] == anio_lara_sel].sort_values("MES_NUM").copy()
        df_la["MES"] = df_la["MES_STR"]
        df_la["DIFERENCIA (ATEND - REC)"] = df_la["ATENDIDOS"] - df_la["RECIBIDOS"]

        if not df_la.empty:
            _render_bloque_anual(
                df_la,
                "Estado Lara",
                "lara",
                anio_lara_sel,
                etiqueta_eje_y="Cantidad de Reclamos Técnicos",
            )

    st.stop()


# ==========================================
# 4. VISTAS PARA IRIBARREN Y FORÁNEOS
# ==========================================
if ambito == "Iribarren":
    df_consolidado = datos["iribarren"]["consolidado"]
    df_resumen = datos["iribarren"]["resumen"]
    df_matriz = datos["iribarren"]["matriz"]
    col_entidad = "ZONA"
    etiqueta_entidad = "Zona"
    etiqueta_listado = "Zonas"
    sufijo_key = "iribarren"
else:
    df_consolidado = datos["foraneos"]["consolidado"]
    df_resumen = datos["foraneos"]["resumen"]
    df_matriz = datos["foraneos"]["matriz"]
    col_entidad = "MUNICIPIO"
    etiqueta_entidad = "Municipio"
    etiqueta_listado = "Municipios"
    sufijo_key = "foraneos"

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📅 Seguimiento Diario",
    "📈 Seguimiento Anual",
    "⏳ PA por Motivo",
    f"🗺️ Matriz {etiqueta_listado} (6 AM)",
    "🔍 Buscador",
])


# ------------------------------------------
# TAB 1: SEGUIMIENTO DIARIO
# ------------------------------------------
with tab1:
    st.subheader(f"📅 Comportamiento Diario ({ambito}) — Corte 6:00 AM")
    if df_resumen.empty:
        st.info(f"No hay registros cargados en el resumen diario de {ambito}.")
    else:
        tiene_col_entidad = col_entidad in df_resumen.columns

        if tiene_col_entidad:
            col_f0, col_f1, col_f2, col_f3 = st.columns([1.2, 0.9, 1.0, 1.6])
            entidades_res = ["TODOS"] + sorted([e for e in df_resumen[col_entidad].unique() if e])
            with col_f0:
                entidad_sel = st.selectbox(f"{etiqueta_entidad}:", entidades_res, key=f"t1_ent_{sufijo_key}")
            if entidad_sel != "TODOS":
                df_res_base = df_resumen[df_resumen[col_entidad] == entidad_sel].copy()
            else:
                df_res_base = (
                    df_resumen.groupby(["FECHA_DT", "ANIO", "MES"], as_index=False)
                    .agg({
                        "FECHA OPERATIVA": "first",
                        "VENTANA TURNO": "first",
                        "PENDIENTES INICIO (6 AM)": "sum",
                        "RECIBIDOS": "sum",
                        "FINALIZADOS": "sum",
                        "EN EJECUCIÓN CIERRE (6 AM)": "sum",
                        "PENDIENTES CIERRE (6 AM)": "sum",
                        "TOTAL": "sum",
                    })
                    .sort_values("FECHA_DT")
                )
        else:
            col_f1, col_f2, col_f3 = st.columns([1, 1, 2])
            entidad_sel = "TODOS"
            df_res_base = df_resumen.copy()

        anios_disp = sorted(df_res_base["ANIO"].dropna().unique().astype(int).tolist())
        idx_anio = anios_disp.index(2026) if 2026 in anios_disp else len(anios_disp) - 1
        with col_f1:
            anio_sel = st.selectbox("Año:", anios_disp, index=idx_anio, key=f"t1_anio_{sufijo_key}")

        meses_disp = sorted(
            df_res_base[df_res_base["ANIO"] == anio_sel]["MES"].dropna().unique().astype(int).tolist()
        )
        nombres_meses_disp = [meses_es[m] for m in meses_disp]
        idx_mes = nombres_meses_disp.index("Noviembre") if "Noviembre" in nombres_meses_disp else len(nombres_meses_disp) - 1
        with col_f2:
            mes_nombre_sel = st.selectbox("Mes:", nombres_meses_disp, index=idx_mes, key=f"t1_mes_{sufijo_key}")
            mes_sel = [k for k, v in meses_es.items() if v == mes_nombre_sel][0]

        df_mes = df_res_base[
            (df_res_base["ANIO"] == anio_sel) & (df_res_base["MES"] == mes_sel)
        ].copy()

        rango_activo = None
        if not df_mes.empty:
            min_f = df_mes["FECHA_DT"].min().date()
            max_f = df_mes["FECHA_DT"].max().date()
            with col_f3:
                rango_fechas = st.date_input(
                    "Rango de fechas:",
                    value=(min_f, max_f),
                    min_value=min_f,
                    max_value=max_f,
                    key=f"t1_rango_{sufijo_key}",
                )
            if isinstance(rango_fechas, tuple) and len(rango_fechas) == 2:
                rango_activo = rango_fechas
                df_mes = df_mes[
                    (df_mes["FECHA_DT"].dt.date >= rango_fechas[0])
                    & (df_mes["FECHA_DT"].dt.date <= rango_fechas[1])
                ].copy()

        if not df_mes.empty:
            pend_inicio_mes = int(df_mes["PENDIENTES INICIO (6 AM)"].iloc[0])
            recibidos_mes = int(df_mes["RECIBIDOS"].sum())
            finalizados_mes = int(df_mes["FINALIZADOS"].sum())
            ee_cierre_ultimo = int(df_mes["EN EJECUCIÓN CIERRE (6 AM)"].iloc[-1])
            pend_cierre_ultimo = int(df_mes["PENDIENTES CIERRE (6 AM)"].iloc[-1])
            total_mes = pend_inicio_mes + recibidos_mes

            prom_rec = float(df_mes["RECIBIDOS"].mean())
            prom_fin = float(df_mes["FINALIZADOS"].mean())

            c1, c2, c3, c4, c5, c6, c7 = st.columns(7)
            c1.metric("📦 Pend. Inicio (6 AM)", f"{pend_inicio_mes:,}")
            c2.metric("📥 Recibidos", f"{recibidos_mes:,}")
            c3.metric("📊 Total (Ini+Rec)", f"{total_mes:,}")
            c4.metric("✅ Finalizados", f"{finalizados_mes:,}")
            c5.metric("⏳ Pend. Cierre (6 AM)", f"{pend_cierre_ultimo:,}")
            c6.metric("⚙️ En Ejec. Cierre (6 AM)", f"{ee_cierre_ultimo:,}")
            c7.metric("📈 Prom. Rec / Atend", f"{prom_rec:.1f} / {prom_fin:.1f}")
            st.divider()

            df_mes["FECHA_STR"] = df_mes["FECHA_DT"].dt.strftime("%d/%m/%Y")
            tope_barra = (
                df_mes["PENDIENTES INICIO (6 AM)"]
                + df_mes["RECIBIDOS"]
                + df_mes["EN EJECUCIÓN CIERRE (6 AM)"]
            )

            subtitulo_ent = f" — {entidad_sel}" if tiene_col_entidad and entidad_sel != "TODOS" else ""
            fig1 = go.Figure()
            fig1.add_trace(go.Bar(
                x=df_mes["FECHA
