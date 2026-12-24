# Informe Mensual de Deuda a Crédito (Streamlit)

Aplicación en Python con **Streamlit** para consultar, filtrar y exportar a Excel el informe de deuda de clientes a crédito a partir de actualizaciones semanales/mensuales (sin depender de Power BI).

## Qué hace `app.py`

- **Carga de Excel en sesión:** Permite subir el archivo actualizado (`.xlsx`) desde la barra lateral sin guardar datos de clientes en el repositorio.
- **Comparativa mensual:** Gráfico de barras agrupadas por mes (`Saldo neto`, `Deuda bruta` y `Vencida`) según `Fecha Factura` o `Fecha Vencimiento`.
- **Filtro por mes a la izquierda:** Permite ver **Todos los meses** o un mes concreto, combinado con filtros de **Cliente**, **Condición de pago** y **Fecha de corte** para calcular días vencidos y estado (`Vencida`, `Por vencer`, `Abono`).
- **Resumen y detalle:** KPIs del periodo, tabla agregada por cliente y detalle de facturas y fechas.
- **Exportación a Excel:** Descarga un `.xlsx` con `Resumen_Mensual`, `Resumen_Clientes` y la pestaña de detalle del filtro activo.

## Columnas requeridas en el Excel

- `Código Cliente`
- `Nombre Cliente`
- `Nombre Comercial`
- `Condición de Pago`
- `Nº Factura`
- `Fecha Factura`
- `Fecha Vencimiento`
- `Saldo Pendiente`

## Instalación y ejecución local

```bash
python -m venv .venv
# Windows:
.venv\Scripts\activate
# macOS / Linux:
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py