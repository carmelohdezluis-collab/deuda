from io import BytesIO
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Informe Mensual Deuda Crédito", layout="wide")
st.title("Informe Mensual de Deuda a Crédito")

REQUIRED_COLS = [
    "Código Cliente",
    "Nombre Cliente",
    "Nombre Comercial",
    "Condición de Pago",
    "Nº Factura",
    "Fecha Factura",
    "Fecha Vencimiento",
    "Saldo Pendiente",
]


@st.cache_data
def load_excel(file_bytes: bytes) -> pd.DataFrame:
    df = pd.read_excel(BytesIO(file_bytes), sheet_name=0)
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Faltan columnas: {missing}")

    df = df.copy()
    df["Fecha Factura"] = pd.to_datetime(df["Fecha Factura"], errors="coerce")
    df["Fecha Vencimiento"] = pd.to_datetime(df["Fecha Vencimiento"], errors="coerce")
    df["Saldo Pendiente"] = pd.to_numeric(df["Saldo Pendiente"], errors="coerce").fillna(0.0)
    df["Mes Factura"] = df["Fecha Factura"].dt.to_period("M").astype(str)
    df["Mes Vencimiento"] = df["Fecha Vencimiento"].dt.to_period("M").astype(str)
    return df


def build_excel_report(
    df_filtrado: pd.DataFrame,
    resumen_clientes: pd.DataFrame,
    resumen_mensual: pd.DataFrame,
    etiqueta_mes: str,
) -> bytes:
    output = BytesIO()
    hoja_detalle = f"Detalle_{etiqueta_mes[:7]}" if etiqueta_mes != "Todos los meses" else "Detalle_Todos"
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        resumen_mensual.to_excel(writer, sheet_name="Resumen_Mensual", index=False)
        resumen_clientes.to_excel(writer, sheet_name="Resumen_Clientes", index=False)
        df_filtrado.to_excel(writer, sheet_name=hoja_detalle[:31], index=False)
    return output.getvalue()


with st.sidebar:
    st.header("Filtros")
    uploaded = st.file_uploader("Sube tu Excel actualizado (.xlsx)", type=["xlsx"])

    if not uploaded:
        st.info("Sube `Deuda_credito.xlsx` para ver el informe.")
        st.stop()

    df = load_excel(uploaded.getvalue())

    campo_fecha = st.radio(
        "Agrupar meses por",
        ["Fecha Factura", "Fecha Vencimiento"],
        index=0,
    )
    col_mes = "Mes Factura" if campo_fecha == "Fecha Factura" else "Mes Vencimiento"

    meses = sorted(df[col_mes].dropna().unique())
    opciones_mes = ["Todos los meses"] + meses
    mes_sel = st.selectbox("Mes", opciones_mes, index=0)

    fecha_corte = st.date_input("Fecha de corte para vencimientos", value=pd.Timestamp("2026-12-24"))

    clientes = sorted(df["Nombre Cliente"].dropna().unique())
    clientes_sel = st.multiselect("Cliente", clientes)

    condiciones = sorted(df["Condición de Pago"].dropna().unique())
    cond_sel = st.multiselect("Condición de pago", condiciones)

df_base = df.copy()
if clientes_sel:
    df_base = df_base[df_base["Nombre Cliente"].isin(clientes_sel)]
if cond_sel:
    df_base = df_base[df_base["Condición de Pago"].isin(cond_sel)]

corte_ts = pd.to_datetime(fecha_corte)
df_base["Días Vencida"] = (corte_ts - df_base["Fecha Vencimiento"]).dt.days
df_base["Estado"] = np.where(
    df_base["Saldo Pendiente"] < 0,
    "Abono",
    np.where(df_base["Días Vencida"] > 0, "Vencida", "Por vencer"),
)

resumen_mensual = (
    df_base.groupby(col_mes, as_index=False)
    .agg(
        Facturas=("Nº Factura", "count"),
        Clientes=("Código Cliente", "nunique"),
        Saldo_Neto=("Saldo Pendiente", "sum"),
        Deuda_Bruta=("Saldo Pendiente", lambda s: s[s > 0].sum()),
        Abonos=("Saldo Pendiente", lambda s: s[s < 0].sum()),
        Vencida=("Saldo Pendiente", lambda s: s[(s > 0) & (df_base.loc[s.index, "Estado"] == "Vencida")].sum()),
    )
    .sort_values(col_mes)
)

df_vista = df_base.copy() if mes_sel == "Todos los meses" else df_base[df_base[col_mes] == mes_sel].copy()

neto = df_vista["Saldo Pendiente"].sum()
bruta = df_vista.loc[df_vista["Saldo Pendiente"] > 0, "Saldo Pendiente"].sum()
abonos = df_vista.loc[df_vista["Saldo Pendiente"] < 0, "Saldo Pendiente"].sum()
vencida = df_vista.loc[df_vista["Estado"] == "Vencida", "Saldo Pendiente"].sum()

st.subheader(f"Informe: {mes_sel}")
k1, k2, k3, k4 = st.columns(4)
k1.metric("Saldo neto (€)", f"{neto:,.2f}")
k2.metric("Deuda bruta (€)", f"{bruta:,.2f}")
k3.metric("Abonos (€)", f"{abonos:,.2f}")
k4.metric("Vencida (€)", f"{vencida:,.2f}")

resumen_clientes = (
    df_vista.groupby(["Código Cliente", "Nombre Cliente", "Nombre Comercial"], as_index=False)
    .agg(
        Facturas=("Nº Factura", "count"),
        Saldo_Neto=("Saldo Pendiente", "sum"),
        Prox_Vencimiento=("Fecha Vencimiento", "min"),
    )
    .sort_values("Saldo_Neto", ascending=False)
)

st.markdown("### Resumen por cliente")
st.dataframe(resumen_clientes, use_container_width=True, hide_index=True)

st.markdown("### Detalle de facturas y fechas")
cols_show = [
    col_mes,
    "Código Cliente",
    "Nombre Cliente",
    "Nombre Comercial",
    "Condición de Pago",
    "Nº Factura",
    "Fecha Factura",
    "Fecha Vencimiento",
    "Días Vencida",
    "Estado",
    "Saldo Pendiente",
]
st.dataframe(
    df_vista[cols_show].sort_values(["Fecha Vencimiento", "Saldo Pendiente"], ascending=[True, False]),
    use_container_width=True,
    hide_index=True,
)

excel_bytes = build_excel_report(df_vista[cols_show], resumen_clientes, resumen_mensual, mes_sel)
nombre_archivo = "Informe_Deuda_Todos_los_meses.xlsx" if mes_sel == "Todos los meses" else f"Informe_Deuda_{mes_sel}.xlsx"
st.download_button(
    label=f"Exportar informe ({mes_sel}) a Excel",
    data=excel_bytes,
    file_name=nombre_archivo,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

st.divider()
st.subheader(f"Comparativa mensual (por {campo_fecha})")
fig = go.Figure()
fig.add_bar(name="Saldo neto (€)", x=resumen_mensual[col_mes], y=resumen_mensual["Saldo_Neto"])
fig.add_bar(name="Deuda bruta (€)", x=resumen_mensual[col_mes], y=resumen_mensual["Deuda_Bruta"])
fig.add_bar(name="Vencida (€)", x=resumen_mensual[col_mes], y=resumen_mensual["Vencida"])
fig.update_layout(barmode="group", xaxis_title="Mes", yaxis_title="Euros (€)")
st.plotly_chart(fig, use_container_width=True)
