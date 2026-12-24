from datetime import datetime
from io import BytesIO
from zoneinfo import ZoneInfo
import numpy as np
import pandas as pd
import plotly.graph_objects as go
from openpyxl.utils import get_column_letter
import streamlit as st

TZ_CANARIAS = ZoneInfo("Atlantic/Canary")

st.set_page_config(page_title="Informe Deuda Crédito y Contado", layout="wide")
st.title("Informe de Deuda: Crédito y Contado")

CREDITO_COLS = [
    "Código Cliente",
    "Nombre Cliente",
    "Nombre Comercial",
    "Condición de Pago",
    "Nº Factura",
    "Fecha Factura",
    "Fecha Vencimiento",
    "Saldo Pendiente",
]

CONTADO_COLS = [
    "Código Cliente",
    "Nombre Cliente",
    "Nombre Comercial",
    "Condición de Pago",
    "Saldo / Deuda Total",
    "Fecha Último Movimiento / Factura",
]


def parse_euro_series(s: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce").fillna(0.0)
    limpio = (
        s.astype(str)
        .str.replace("€", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )
    return pd.to_numeric(limpio, errors="coerce").fillna(0.0)


def date_column_config(df: pd.DataFrame) -> dict:
    cfg = {}
    for col in df.columns:
        if "fecha" in col.lower() or pd.api.types.is_datetime64_any_dtype(df[col]):
            cfg[col] = st.column_config.DateColumn(col, format="DD/MM/YYYY")
    return cfg


@st.cache_data(ttl=300)
def load_drive_excel(file_id: str, cache_buster: int) -> tuple[bytes, str]:
    url = f"https://drive.google.com/uc?export=download&id={file_id}"
    with pd.io.common.urlopen(url) as resp:
        data = resp.read()

    if data.startswith(b"PK"):
        fetched_at = datetime.now(TZ_CANARIAS).strftime("%d/%m/%Y %H:%M")
        return data, fetched_at
    if data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise ValueError("El archivo en Drive es un .xls antiguo (no .xlsx); guárdalo como .xlsx.")
    raise ValueError(
        "Google Drive no devolvió un .xlsx válido (probablemente HTML de permisos o aviso de descarga). "
        "Revisa que el archivo esté compartido como lector y que el ID en Secrets sea correcto."
    )


@st.cache_data
def parse_credito(file_bytes: bytes) -> pd.DataFrame:
    if not file_bytes.startswith(b"PK"):
        raise ValueError("El archivo de Crédito no es un .xlsx válido.")
    df = pd.read_excel(BytesIO(file_bytes), sheet_name=0, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in CREDITO_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Crédito - faltan columnas: {missing}")
    df = df.copy()
    df["Fecha Factura"] = pd.to_datetime(df["Fecha Factura"], errors="coerce", dayfirst=True)
    df["Fecha Vencimiento"] = pd.to_datetime(df["Fecha Vencimiento"], errors="coerce", dayfirst=True)
    df["Saldo Pendiente"] = parse_euro_series(df["Saldo Pendiente"])
    df["Mes Factura"] = df["Fecha Factura"].dt.to_period("M").astype(str)
    df["Mes Vencimiento"] = df["Fecha Vencimiento"].dt.to_period("M").astype(str)
    return df


@st.cache_data
def parse_contado(file_bytes: bytes) -> pd.DataFrame:
    if not file_bytes.startswith(b"PK"):
        raise ValueError("El archivo de Contado no es un .xlsx válido.")
    df = pd.read_excel(BytesIO(file_bytes), sheet_name=0, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in CONTADO_COLS if c not in df.columns]
    if missing:
        raise ValueError(f"Contado - faltan columnas: {missing}")
    df = df.copy()
    df["Fecha Último Movimiento / Factura"] = pd.to_datetime(
        df["Fecha Último Movimiento / Factura"], errors="coerce", dayfirst=True
    )
    df["Saldo / Deuda Total"] = parse_euro_series(df["Saldo / Deuda Total"])
    df["Mes Movimiento"] = df["Fecha Último Movimiento / Factura"].dt.to_period("M").astype(str)
    return df


def build_excel_report(sheets: dict[str, pd.DataFrame]) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            sheet_name = name[:31]
            df_export = frame.copy()

            for col in df_export.columns:
                if pd.api.types.is_datetime64_any_dtype(df_export[col]):
                    series_dt = df_export[col]
                    if getattr(series_dt.dt, "tz", None) is not None:
                        series_dt = series_dt.dt.tz_localize(None)
                    df_export[col] = series_dt.dt.date

            df_export.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            if ws.max_row > 1 and ws.max_column > 0:
                ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)

            for col_idx, col_name in enumerate(df_export.columns, start=1):
                col_letter = get_column_letter(col_idx)
                col_lower = str(col_name).lower()
                is_money = any(k in col_lower for k in ("saldo", "deuda", "abono", "vencida", "€"))
                is_date = "fecha" in col_lower

                max_len = len(str(col_name))
                for row_idx in range(2, ws.max_row + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    val = cell.value
                    if val is not None:
                        max_len = max(max_len, len(str(val)))
                    if is_money and isinstance(val, (int, float, np.number)):
                        cell.number_format = "#,##0.00"
                    elif is_date and hasattr(val, "year"):
                        cell.number_format = "DD/MM/YYYY"

                ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 42)

    return output.getvalue()


if "drive_refresh" not in st.session_state:
    st.session_state.drive_refresh = 0

drive_cfg = st.secrets.get("drive", {})
credito_id = str(drive_cfg.get("credito_file_id", "")).strip()
contado_id = str(drive_cfg.get("contado_file_id", "")).strip()

with st.sidebar:
    st.header("Origen de datos")
    modo = st.radio(
        "Fuente",
        ["Google Drive (automático)", "Subir Excel manual"],
        index=0 if (credito_id or contado_id) else 1,
    )
    fecha_corte = st.date_input("Fecha de corte", value=pd.Timestamp("2026-12-24"))

    credito_bytes = None
    contado_bytes = None
    credito_fetched_at = None
    contado_fetched_at = None

    if modo == "Google Drive (automático)":
        if st.button("Actualizar desde Drive ahora"):
            st.cache_data.clear()
            st.session_state.drive_refresh += 1
            st.rerun()

        if credito_id:
            try:
                credito_bytes, credito_fetched_at = load_drive_excel(credito_id, st.session_state.drive_refresh)
            except Exception as e:
                st.error(f"Error cargando Crédito desde Drive: {e}")
        if contado_id:
            try:
                contado_bytes, contado_fetched_at = load_drive_excel(contado_id, st.session_state.drive_refresh)
            except Exception as e:
                st.error(f"Error cargando Contado desde Drive: {e}")
    else:
        up_cred = st.file_uploader("Excel Crédito (.xlsx)", type=["xlsx"], key="up_cred")
        up_cont = st.file_uploader("Excel Contado (.xlsx)", type=["xlsx"], key="up_cont")
        now_manual = datetime.now(TZ_CANARIAS).strftime("%d/%m/%Y %H:%M")
        if up_cred:
            credito_bytes = up_cred.getvalue()
            credito_fetched_at = now_manual
        if up_cont:
            contado_bytes = up_cont.getvalue()
            contado_fetched_at = now_manual

    ultima_sync = max([t for t in (credito_fetched_at, contado_fetched_at) if t], default=None)
    if ultima_sync:
        st.caption(f"Última actualización (Canarias): {ultima_sync}")

    export_sidebar_slot = st.container()

corte_ts = pd.to_datetime(fecha_corte)
export_global: dict[str, pd.DataFrame] = {}

tab_credito, tab_contado = st.tabs(["Crédito", "Contado"])

with tab_credito:
    if not credito_bytes:
        st.info("Configura `credito_file_id` en Secrets o sube el Excel de crédito.")
    else:
        try:
            df_c = parse_credito(credito_bytes)
        except Exception as e:
            st.error(f"Error al procesar Crédito: {e}")
            st.stop()

        max_f_cred = df_c["Fecha Factura"].max()
        max_f_txt = max_f_cred.strftime("%d/%m/%Y") if pd.notna(max_f_cred) else "—"
        st.caption(
            f"Última fecha de factura en archivo: **{max_f_txt}** · "
            f"Lectura: **{credito_fetched_at or '—'}** (Canarias)"
        )

        with st.expander("Filtros Crédito", expanded=True):
            c1, c2, c3, c4, c5 = st.columns(5)
            campo_fecha = c1.radio("Agrupar meses por", ["Fecha Factura", "Fecha Vencimiento"], key="c_campo")
            col_mes = "Mes Factura" if campo_fecha == "Fecha Factura" else "Mes Vencimiento"
            meses = ["Todos los meses"] + sorted(df_c[col_mes].dropna().unique())
            mes_sel = c2.selectbox("Mes", meses, key="c_mes")
            clientes_sel = c3.multiselect(
                "Nombre Cliente",
                sorted(df_c["Nombre Cliente"].dropna().unique()),
                key="c_cli",
            )
            comercial_sel = c4.multiselect(
                "Nombre Comercial",
                sorted(df_c["Nombre Comercial"].dropna().unique()),
                key="c_com",
            )
            cond_sel = c5.multiselect(
                "Condición de pago",
                sorted(df_c["Condición de Pago"].dropna().unique()),
                key="c_cond",
            )
            buscar_c = st.text_input(
                "Buscar en Nombre Cliente o Nombre Comercial",
                key="c_buscar",
            ).strip().lower()

        df_base = df_c.copy()
        if clientes_sel:
            df_base = df_base[df_base["Nombre Cliente"].isin(clientes_sel)]
        if comercial_sel:
            df_base = df_base[df_base["Nombre Comercial"].isin(comercial_sel)]
        if cond_sel:
            df_base = df_base[df_base["Condición de Pago"].isin(cond_sel)]
        if buscar_c:
            mask_c = (
                df_base["Nombre Cliente"].astype(str).str.lower().str.contains(buscar_c, na=False)
                | df_base["Nombre Comercial"].astype(str).str.lower().str.contains(buscar_c, na=False)
            )
            df_base = df_base[mask_c]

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
                Vencida=("Saldo Pendiente", lambda s: s[(s > 0) & (df_base.loc[s.index, "Estado"] == "Vencida")].sum()),
            )
            .sort_values(col_mes)
        )

        df_vista = df_base.copy() if mes_sel == "Todos los meses" else df_base[df_base[col_mes] == mes_sel].copy()

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Saldo neto (€)", f"{df_vista['Saldo Pendiente'].sum():,.2f}")
        k2.metric("Deuda bruta (€)", f"{df_vista.loc[df_vista['Saldo Pendiente'] > 0, 'Saldo Pendiente'].sum():,.2f}")
        k3.metric("Abonos (€)", f"{df_vista.loc[df_vista['Saldo Pendiente'] < 0, 'Saldo Pendiente'].sum():,.2f}")
        k4.metric("Vencida (€)", f"{df_vista.loc[df_vista['Estado'] == 'Vencida', 'Saldo Pendiente'].sum():,.2f}")

        resumen_clientes = (
            df_vista.groupby(["Código Cliente", "Nombre Cliente", "Nombre Comercial"], as_index=False)
            .agg(
                Facturas=("Nº Factura", "count"),
                Saldo_Neto=("Saldo Pendiente", "sum"),
                Prox_Vencimiento=("Fecha Vencimiento", "min"),
            )
            .sort_values("Saldo_Neto", ascending=False)
        )
        resumen_clientes["Prox_Vencimiento"] = resumen_clientes["Prox_Vencimiento"].dt.date
        st.markdown("### Resumen por cliente")
        st.dataframe(
            resumen_clientes,
            use_container_width=True,
            hide_index=True,
            column_config=date_column_config(resumen_clientes),
        )

        cols_show = [col_mes] + CREDITO_COLS + ["Días Vencida", "Estado"]
        df_vista_show = df_vista[cols_show].copy()
        df_vista_show["Fecha Factura"] = df_vista_show["Fecha Factura"].dt.date
        df_vista_show["Fecha Vencimiento"] = df_vista_show["Fecha Vencimiento"].dt.date

        st.markdown("### Detalle")
        st.dataframe(
            df_vista_show,
            use_container_width=True,
            hide_index=True,
            column_config=date_column_config(df_vista_show),
        )

        credito_sheets = {
            "Resumen_Mensual": resumen_mensual,
            "Clientes": resumen_clientes,
            "Detalle": df_vista_show,
        }
        export_global["Credito_Mensual"] = resumen_mensual
        export_global["Credito_Clientes"] = resumen_clientes
        export_global["Credito_Detalle"] = df_vista_show

        st.download_button(
            "Exportar Crédito a Excel",
            data=build_excel_report(credito_sheets),
            file_name=f"Informe_Credito_{mes_sel}_{fecha_corte}.xlsx",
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

with tab_contado:
    if not contado_bytes:
        st.info("Configura `contado_file_id` en Secrets o sube el Excel de contado.")
    else:
        try:
            df_ct = parse_contado(contado_bytes)
        except Exception as e:
            st.error(f"Error al procesar Contado: {e}")
            st.stop()

        max_f_ct = df_ct["Fecha Último Movimiento / Factura"].max()
        max_ct_txt = max_f_ct.strftime("%d/%m/%Y") if pd.notna(max_f_ct) else "—"
        st.caption(
            f"Último movimiento en archivo: **{max_ct_txt}** · "
            f"Lectura: **{contado_fetched_at or '—'}** (Canarias)"
        )

        with st.expander("Filtros Contado", expanded=True):
            f1, f2, f3, f4 = st.columns(4)
            meses_ct = ["Todos los meses"] + sorted(df_ct["Mes Movimiento"].dropna().unique())
            mes_ct_sel = f1.selectbox("Mes último movimiento", meses_ct, key="ct_mes")
            cli_ct_sel = f2.multiselect(
                "Nombre Cliente",
                sorted(df_ct["Nombre Cliente"].dropna().unique()),
                key="ct_cli",
            )
            com_ct_sel = f3.multiselect(
                "Nombre Comercial",
                sorted(df_ct["Nombre Comercial"].dropna().unique()),
                key="ct_com",
            )
            solo_pend = f4.checkbox("Solo saldo > 0", value=False, key="ct_pend")
            buscar_ct = st.text_input(
                "Buscar en Nombre Cliente o Nombre Comercial",
                key="ct_buscar",
            ).strip().lower()

        df_ct_v = df_ct.copy()
        if mes_ct_sel != "Todos los meses":
            df_ct_v = df_ct_v[df_ct_v["Mes Movimiento"] == mes_ct_sel]
        if cli_ct_sel:
            df_ct_v = df_ct_v[df_ct_v["Nombre Cliente"].isin(cli_ct_sel)]
        if com_ct_sel:
            df_ct_v = df_ct_v[df_ct_v["Nombre Comercial"].isin(com_ct_sel)]
        if solo_pend:
            df_ct_v = df_ct_v[df_ct_v["Saldo / Deuda Total"] > 0]
        if buscar_ct:
            mask_ct = (
                df_ct_v["Nombre Cliente"].astype(str).str.lower().str.contains(buscar_ct, na=False)
                | df_ct_v["Nombre Comercial"].astype(str).str.lower().str.contains(buscar_ct, na=False)
            )
            df_ct_v = df_ct_v[mask_ct]

        df_ct_v = df_ct_v.copy()
        df_ct_v["Días desde último mov."] = (corte_ts - df_ct_v["Fecha Último Movimiento / Factura"]).dt.days
        df_ct_sorted = df_ct_v.sort_values("Saldo / Deuda Total", ascending=False).copy()
        df_ct_sorted["Fecha Último Movimiento / Factura"] = df_ct_sorted["Fecha Último Movimiento / Factura"].dt.date

        m1, m2, m3 = st.columns(3)
        m1.metric("Deuda total contado (€)", f"{df_ct_v['Saldo / Deuda Total'].sum():,.2f}")
        m2.metric("Clientes", f"{df_ct_v['Código Cliente'].nunique()}")
        m3.metric("Saldo máximo (€)", f"{df_ct_v['Saldo / Deuda Total'].max() if len(df_ct_v) else 0:,.2f}")

        st.dataframe(
            df_ct_sorted,
            use_container_width=True,
            hide_index=True,
            column_config=date_column_config(df_ct_sorted),
        )

        contado_sheets = {"Contado": df_ct_sorted}
        export_global["Contado_Detalle"] = df_ct_sorted

        st.download_button(
            "Exportar Contado a Excel",
            data=build_excel_report(contado_sheets),
            file_name=f"Informe_Contado_{mes_ct_sel}_{fecha_corte}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

if export_global:
    with export_sidebar_slot:
        st.divider()
        st.download_button(
            "Exportar todo (Crédito + Contado)",
            data=build_excel_report(export_global),
            file_name=f"Informe_Deuda_Completo_{fecha_corte}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
