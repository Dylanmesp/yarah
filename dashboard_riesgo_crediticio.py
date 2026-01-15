import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path
import datetime as dt
import io
import base64

# === CONFIGURACIÓN ===
EXCEL_FILE = "Indicadores de riesgo crediticio 13 DE ENERO DE 2026.xlsx"
OUTPUT_HTML = "dashboard_riesgo_crediticio.html"
LOGO_PATH = "yarah_logo.png"   # coloca aquí el nombre de tu logo


# === LECTURA DE DATOS ===

def read_reporte_atrasos(path: str) -> pd.DataFrame:
    """
    Lee la hoja 'Reporte de atrasos' detectando dinámicamente las columnas:
    Cosecha, Cliente, Cuota, Fecha programada, Monto, Dias de atraso.
    Funciona incluso si cambian de posición entre archivos.
    """
    sh = pd.read_excel(path, sheet_name="Reporte de atrasos", header=None)

    # 1) Encontrar la fila de cabecera (la que contiene 'Cosecha' y 'Cliente')
    header_idx = None
    for i, row in sh.iterrows():
        vals = list(row.astype(str).values)
        if "Cosecha" in vals and "Cliente" in vals:
            header_idx = i
            break
    if header_idx is None:
        raise ValueError("No se encontró una fila con 'Cosecha' y 'Cliente' en la hoja 'Reporte de atrasos'.")

    header_row = sh.iloc[header_idx]

    def col_index_exact(name: str):
        """Devuelve todas las posiciones de una cabecera con ese nombre exacto."""
        return [i for i, v in enumerate(header_row) if v == name]

    # 2) Cosecha
    cosecha_cols = col_index_exact("Cosecha")
    if not cosecha_cols:
        raise ValueError("No se encontró la columna 'Cosecha'.")
    col_cosecha = cosecha_cols[0]

    # 3) Cliente (preferimos el 'Cliente' que está inmediatamente después de 'Cosecha')
    cliente_cols = col_index_exact("Cliente")
    if not cliente_cols:
        raise ValueError("No se encontró la columna 'Cliente'.")
    if (col_cosecha + 1) in cliente_cols:
        col_cliente = col_cosecha + 1
    else:
        col_cliente = cliente_cols[0]

    # 4) Cuota
    cuota_cols = col_index_exact("Cuota")
    if not cuota_cols:
        raise ValueError("No se encontró la columna 'Cuota'.")
    col_cuota = cuota_cols[0]

    # 5) Fecha programada
    fecha_cols = col_index_exact("Fecha programada")
    if not fecha_cols:
        raise ValueError("No se encontró la columna 'Fecha programada'.")
    col_fecha = fecha_cols[0]

    # 6) Monto: usamos el 'Monto' que viene después de 'Cuota' (suele ser el de la cuota)
    monto_cols = col_index_exact("Monto")
    if not monto_cols:
        raise ValueError("No se encontró la columna 'Monto'.")
    candidates = [c for c in monto_cols if c > col_cuota]
    col_monto = min(candidates) if candidates else monto_cols[0]

    # 7) Días de atraso: primero "Dias de atraso", si no, "dias_de_atraso"
    dias_cols = col_index_exact("Dias de atraso")
    if not dias_cols:
        dias_cols = col_index_exact("dias_de_atraso")
        if not dias_cols:
            raise ValueError("No se encontró columna de días de atraso ('Dias de atraso' o 'dias_de_atraso').")
    col_dias = dias_cols[0]

    # 8) Construir el DataFrame limpio
    df = sh.iloc[header_idx + 1:, [col_cosecha, col_cliente, col_cuota, col_fecha, col_monto, col_dias]].copy()
    df = df.dropna(how="all")
    df.columns = ["Cosecha", "Cliente", "Cuota", "Fecha_programada", "Monto", "Dias_atraso"]
    df = df[df["Cliente"].notna()].copy()

    df["Fecha_programada"] = pd.to_datetime(df["Fecha_programada"], errors="coerce")
    df["Cuota"] = pd.to_numeric(df["Cuota"], errors="coerce").astype("Int64")
    df["Monto"] = pd.to_numeric(df["Monto"], errors="coerce")
    df["Dias_atraso"] = pd.to_numeric(df["Dias_atraso"], errors="coerce").astype("Int64")

    df = df.dropna(subset=["Monto"])
    return df.reset_index(drop=True)

def read_serie_morosidad(path: str) -> pd.DataFrame:
    """
    Lee la hoja 'Serie morosidad' de forma robusta, compatible con:
    - 'Monto_en_mora_al_corte'  o  'Monto de la mora en corte'
    - 'Cartera_facturada_al_corte'  o  'Cartera facturada'
    Y además extrae:
    - Early Warning, Riesgo medio, Moroso 1, Moroso 2
    - Días de atraso promedio (por fecha).
    """
    sh = pd.read_excel(path, sheet_name="Serie morosidad", header=None)

    def row_idx_any(labels):
        col0 = sh.iloc[:, 0]
        if isinstance(labels, str):
            labels_list = [labels]
        else:
            labels_list = list(labels)

        # 1) Búsqueda exacta
        for lab in labels_list:
            idx_list = col0.index[col0 == lab].tolist()
            if idx_list:
                return idx_list[0]

        # 2) Búsqueda "normalizada": minúsculas, sin espacios extra ni guiones bajos
        def norm(s):
            return "".join(str(s).strip().lower().replace("_", " ").split())

        targets = [norm(l) for l in labels_list]
        for i, val in col0.items():
            if pd.isna(val):
                continue
            if norm(val) in targets:
                return i

        raise ValueError(
            f"No se encontró ninguna de las etiquetas {labels_list!r} en 'Serie morosidad'."
        )

    # Filas clave (según tu Excel)
    idx_fecha = row_idx_any("Fecha_corte")
    idx_mora = row_idx_any(["Monto_en_mora_al_corte", "Monto de la mora en corte"])
    idx_cartera = row_idx_any(["Cartera_facturada_al_corte", "Cartera facturada"])
    idx_pct = row_idx_any("%_morosidad total")
    idx_mora_1_3 = row_idx_any("Monto_mora_1_a_3_dias")
    idx_mora_3_7 = row_idx_any("Monto_mora_3_a_7_dias")
    idx_mora_mas_7 = row_idx_any("Monto_mora_mas_7_dias")
    idx_ew = row_idx_any(["Early Warning ( de 1 a 7)", "Early Warning (1 a 7)"])
    idx_riesgo = row_idx_any(["Riesgo medio (de 8 a 14 dias)", "Riesgo medio ( de 8 a 14 dias)"])
    idx_mor1 = row_idx_any(["Moroso 1 (15 a 29 dias)"])
    idx_mor2 = row_idx_any(["Moroso 2 (30 a mas dias)", "Moroso 2 (30 a más dias)"])
    idx_dias_prom = row_idx_any("Dias de atraso promedio")

    def as_float(r, col):
        val = sh.loc[r, col]
        try:
            return float(val)
        except Exception:
            return float("nan")

    registros = []
    for col in sh.columns[1:]:
        fecha = sh.loc[idx_fecha, col]
        if isinstance(fecha, (dt.datetime, dt.date, pd.Timestamp)):
            registros.append({
                "Fecha_corte": pd.to_datetime(fecha),
                "Monto_en_mora_al_corte": as_float(idx_mora, col),
                "Cartera_facturada_al_corte": as_float(idx_cartera, col),
                "pct_morosidad_total": as_float(idx_pct, col),
                "Monto_mora_1_a_3_dias": as_float(idx_mora_1_3, col),
                "Monto_mora_3_a_7_dias": as_float(idx_mora_3_7, col),
                "Monto_mora_mas_7_dias": as_float(idx_mora_mas_7, col),
                "Early_warning_1_a_7_dias": as_float(idx_ew, col),
                "Riesgo_medio_8_a_14_dias": as_float(idx_riesgo, col),
                "Moroso_1_15_a_29_dias": as_float(idx_mor1, col),
                "Moroso_2_30_a_mas_dias": as_float(idx_mor2, col),
                "Dias_de_atraso_promedio": as_float(idx_dias_prom, col),
            })

    df = pd.DataFrame(registros)
    if not df.empty:
        df = df.sort_values("Fecha_corte").reset_index(drop=True)
    return df


def read_flujos_promedio(path: str) -> pd.DataFrame:
    sh = pd.read_excel(path, sheet_name="Flujos diarios", header=None)

    mask = (sh.iloc[:, 10] == "Programado") & (sh.iloc[:, 11] == "Recaudado")
    header_idx_list = sh.index[mask].tolist()
    if not header_idx_list:
        raise ValueError("No se encontró la cabecera 'Programado / Recaudado' en la hoja 'Flujos diarios'.")
    header_idx = header_idx_list[0]

    df = sh.iloc[header_idx + 1:, [9, 10, 11]].copy()
    df = df.dropna(how="all")
    df.columns = ["Fecha_pago", "Programado", "Recaudado"]
    df = df[df["Fecha_pago"].notna()].copy()

    df["Fecha_pago"] = pd.to_datetime(df["Fecha_pago"])
    df["Programado"] = pd.to_numeric(df["Programado"], errors="coerce")
    df["Recaudado"] = pd.to_numeric(df["Recaudado"], errors="coerce")

    df = df.dropna(subset=["Programado", "Recaudado"])
    return df.reset_index(drop=True)


# === CÁLCULOS ===

def resumen_bandas_riesgo(detalle: pd.DataFrame) -> pd.DataFrame:
    df = detalle.copy()
    df = df[df["Dias_atraso"].notna()]

    early_warning = df.loc[(df["Dias_atraso"] >= 1) & (df["Dias_atraso"] <= 7), "Monto"].sum()
    riesgo_medio = df.loc[(df["Dias_atraso"] >= 8) & (df["Dias_atraso"] <= 14), "Monto"].sum()
    moroso_1 = df.loc[(df["Dias_atraso"] >= 15) & (df["Dias_atraso"] <= 29), "Monto"].sum()
    moroso_2 = df.loc[df["Dias_atraso"] >= 30, "Monto"].sum()

    total = early_warning + riesgo_medio + moroso_1 + moroso_2

    resumen = pd.DataFrame({
        "Monto": [early_warning, riesgo_medio, moroso_1, moroso_2, total]
    }, index=[
        "Early Warning (1 a 7 días)",
        "Riesgo medio (8 a 14 días)",
        "Moroso 1 (15 a 29 días)",
        "Moroso 2 (30+ días)",
        "TOTAL"
    ])
    return resumen

def build_tabla_morosidad(serie: pd.DataFrame) -> pd.DataFrame:
    """
    Arma la tabla 'Reporte detallado de morosidad' con filas similares al Excel
    y todos los valores formateados a 1 decimal.
    """
    if serie.empty:
        return pd.DataFrame()

    tmp = serie.copy()
    tmp["Fecha_corte"] = pd.to_datetime(tmp["Fecha_corte"])
    tmp = tmp.set_index("Fecha_corte")

    # De columnas (métricas) a filas
    tabla = tmp.T

    # Nombres de fila legibles
    rename_index = {
        "Monto_en_mora_al_corte": "Monto de la mora en corte",
        "Cartera_facturada_al_corte": "Cartera facturada",
        "pct_morosidad_total": "%_morosidad total",
        "Monto_mora_1_a_3_dias": "Monto mora 1 a 3 días",
        "Monto_mora_3_a_7_dias": "Monto mora 3 a 7 días",
        "Monto_mora_mas_7_dias": "Monto mora más 7 días",
        "Early_warning_1_a_7_dias": "Early Warning (1 a 7 días)",
        "Riesgo_medio_8_a_14_dias": "Riesgo medio (8 a 14 días)",
        "Moroso_1_15_a_29_dias": "Moroso 1 (15 a 29 días)",
        "Moroso_2_30_a_mas_dias": "Moroso 2 (30 a más días)",
        "Dias_de_atraso_promedio": "Días de atraso promedio",
    }
    tabla.index = [rename_index.get(i, i) for i in tabla.index]

    # Orden de filas parecido al reporte de Excel
    desired_order = [
        "Monto de la mora en corte",
        "Cartera facturada",
        "%_morosidad total",
        "Monto mora 1 a 3 días",
        "Monto mora 3 a 7 días",
        "Monto mora más 7 días",
        "Early Warning (1 a 7 días)",
        "Riesgo medio (8 a 14 días)",
        "Moroso 1 (15 a 29 días)",
        "Moroso 2 (30 a más días)",
        "Días de atraso promedio",
    ]
    order_map = {name: i for i, name in enumerate(desired_order)}
    tabla["__order__"] = tabla.index.to_series().map(lambda x: order_map.get(x, 999))
    tabla = tabla.sort_values("__order__").drop(columns="__order__")

    # Índice → columna "Métrica"
    tabla.reset_index(inplace=True)
    tabla.rename(columns={"index": "Métrica"}, inplace=True)

    # Cabeceras de fecha (formato YYYY-MM-DD)
    new_cols = ["Métrica"]
    for c in tabla.columns[1:]:
        try:
            new_cols.append(pd.to_datetime(c).strftime("%Y-%m-%d"))
        except Exception:
            new_cols.append(str(c))
    tabla.columns = new_cols

    # Pasar a object para poder guardar strings formateados
    date_cols = tabla.columns[1:]
    tabla[date_cols] = tabla[date_cols].astype(object)

    # Formato: 1 decimal en todo, y % con 1 decimal y símbolo
    for col in date_cols:
        for idx, metric in enumerate(tabla["Métrica"]):
            val = tabla.at[idx, col]
            if pd.isna(val):
                tabla.at[idx, col] = ""
                continue
            if metric == "%_morosidad total":
                tabla.at[idx, col] = f"{float(val) * 100:.1f}%"
            else:
                tabla.at[idx, col] = f"{float(val):,.1f}"

    return tabla



# === GRÁFICOS ===

def fig_to_base64(fig) -> str:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", dpi=130)
    buf.seek(0)
    b64 = base64.b64encode(buf.read()).decode("utf-8")
    plt.close(fig)
    return b64


def create_fig_distribucion_porcentaje(detalle: pd.DataFrame):
    """Barra de distribución de mora por tramo en % (no en soles)."""
    resumen = resumen_bandas_riesgo(detalle)
    categorias = resumen.index[:-1]
    montos = resumen.loc[categorias, "Monto"].values
    total = montos.sum()

    if total > 0:
        porcentajes = montos / total * 100
    else:
        porcentajes = [0] * len(montos)

    fig, ax = plt.subplots(figsize=(7, 3.2))
    plt.style.use("ggplot")

    x = range(len(categorias))
    bars = ax.bar(x, porcentajes)

    ax.set_xticks(list(x))
    ax.set_xticklabels(categorias, rotation=20, ha="right", fontsize=9)
    ax.set_ylabel("Porcentaje de mora (%)")
    ax.set_ylim(0, max(porcentajes) * 1.25 if max(porcentajes) > 0 else 1)

    for bar, pct in zip(bars, porcentajes):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + (max(porcentajes) * 0.03 if max(porcentajes) > 0 else 0.1),
            f"{pct:.1f}%",
            ha="center",
            va="bottom",
            fontsize=9,
        )

    fig.tight_layout()
    return fig


def create_fig_recaudacion(flujos: pd.DataFrame):
    fig, ax = plt.subplots(figsize=(7, 3.2))
    plt.style.use("ggplot")

    ax.plot(flujos["Fecha_pago"], flujos["Programado"], marker="o", label="Programado")
    ax.plot(flujos["Fecha_pago"], flujos["Recaudado"], marker="o", label="Recaudado")

    ax.set_xlabel("Fecha de pago")
    ax.set_ylabel("Recaudación promedio diaria (S/)")
    ax.tick_params(axis="x", rotation=35)
    ax.legend()
    fig.tight_layout()
    return fig


def create_fig_evolucion_pct_morosidad(serie: pd.DataFrame):
    fig, ax = plt.subplots(figsize=(10, 3.4))
    plt.style.use("ggplot")

    ax.plot(
        serie["Fecha_corte"],
        serie["pct_morosidad_total"] * 100,
        marker="o",
        linewidth=2,
    )
    ax.set_xlabel("Fecha de corte")
    ax.set_ylabel("% de cartera en mora")
    ax.tick_params(axis="x", rotation=35)

    for x, y in zip(serie["Fecha_corte"], serie["pct_morosidad_total"] * 100):
        ax.text(x, y + 0.2, f"{y:.2f}%", ha="center", va="bottom", fontsize=8)

    fig.tight_layout()
    return fig


# === LOGO ===

def cargar_logo_b64(path: Path) -> str:
    if not path.exists():
        return ""
    with path.open("rb") as f:
        return base64.b64encode(f.read()).decode("utf-8")


# === GENERACIÓN HTML ===

def generar_html(detalle: pd.DataFrame, serie: pd.DataFrame, flujos: pd.DataFrame, output_path: Path):
    tabla_morosidad = build_tabla_morosidad(serie)

    # Tablas
    detalle_view = detalle[["Cosecha", "Cliente", "Cuota", "Fecha_programada", "Monto", "Dias_atraso"]].copy()
    detalle_view["Fecha_programada"] = detalle_view["Fecha_programada"].dt.strftime("%Y-%m-%d")

    tabla_atrasos_html = detalle_view.to_html(index=False, classes="styled-table atrasos-table", border=0)
    tabla_morosidad_html = tabla_morosidad.to_html(index=False, classes="styled-table morosidad-table", border=0)

    # Gráficos (ya con los cambios)
    fig_dist = create_fig_distribucion_porcentaje(detalle)
    fig_rec = create_fig_recaudacion(flujos)
    fig_pct = create_fig_evolucion_pct_morosidad(serie)

    dist_b64 = fig_to_base64(fig_dist)
    rec_b64 = fig_to_base64(fig_rec)
    pct_b64 = fig_to_base64(fig_pct)

    ultima_fecha = serie["Fecha_corte"].max() if not serie.empty else None
    fecha_str = ultima_fecha.strftime("%d/%m/%Y") if ultima_fecha is not None else "-"

    # Logo de Yarah como fondo y en la esquina
    logo_b64 = cargar_logo_b64(Path(LOGO_PATH))
    watermark_div = ""
    watermark_css = ""
    corner_logo_html = ""

    if logo_b64:
        watermark_div = '<div class="watermark"></div>'
        watermark_css = f"""
.watermark {{
    position: fixed;
    top: 50%;
    left: 50%;
    transform: translate(-50%, -50%);
    width: 60vw;
    height: 60vh;
    background-image: url('data:image/png;base64,{logo_b64}');
    background-repeat: no-repeat;
    background-position: center;
    background-size: contain;
    opacity: 0.07;
    z-index: 0;
    pointer-events: none;
}}
"""
        corner_logo_html = f'<img src="data:image/png;base64,{logo_b64}" class="corner-logo" alt="Yarah">'

    css = f"""
body {{
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Arial, sans-serif;
    background: linear-gradient(135deg, #e5f1ff 0%, #f7fbff 40%, #eef6ff 100%);
}}

{watermark_css}

.dashboard-wrapper {{
    position: relative;
    z-index: 1;
    max-width: 1400px;
    margin: 24px auto 32px auto;
    padding: 24px 28px 32px 28px;
    background-color: rgba(255, 255, 255, 0.94);
    border-radius: 18px;
    box-shadow: 0 20px 50px rgba(15, 35, 95, 0.18);
}}

.header {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 18px;
}}

.title-block h1 {{
    margin: 0;
    font-size: 24px;
    color: #14375b;
}}

.title-block .subtitle {{
    margin: 4px 0 0 0;
    font-size: 13px;
    color: #6b7a90;
}}

.corner-logo {{
    height: 56px;
    opacity: 0.95;
}}

.section {{
    margin-top: 18px;
}}

.section h2 {{
    margin: 0 0 10px 0;
    font-size: 17px;
    color: #18446b;
    border-left: 4px solid #2d7dd2;
    padding-left: 8px;
}}

.section .note {{
    margin: 2px 0 10px 0;
    font-size: 12px;
    color: #7a8699;
}}

.grid-2 {{
    display: grid;
    grid-template-columns: minmax(0, 1.2fr) minmax(0, 1.1fr);
    gap: 24px;
    margin-top: 18px;
}}

.chart-img {{
    width: 100%;
    max-height: 360px;
    display: block;
    border-radius: 12px;
    background-color: #f5f8ff;
    padding: 10px;
    box-shadow: 0 8px 20px rgba(15, 35, 95, 0.08);
}}

.table-container {{
    max-height: 260px;
    overflow: auto;
    border-radius: 12px;
    box-shadow: inset 0 0 0 1px #dde6f5;
}}

/* Tablas */
table.styled-table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 12px;
}}

table.styled-table thead {{
    background: linear-gradient(90deg, #2563eb, #1d4ed8);
    color: #ffffff;
}}

table.styled-table thead th {{
    padding: 8px 10px;
    position: sticky;
    top: 0;
    z-index: 1;
}}

table.styled-table tbody td {{
    padding: 6px 9px;
    border-top: 1px solid #e2e8f0;
    white-space: nowrap;
}}

table.styled-table tbody tr:nth-child(even) {{
    background-color: #f8fafc;
}}

table.styled-table tbody tr:nth-child(odd) {{
    background-color: #ffffff;
}}

/* Colores especiales para el reporte de morosidad */
.morosidad-table tbody tr:nth-child(-n+3) {{
    background-color: #e6f6ec;
}}

.morosidad-table tbody tr:nth-child(4) {{
    background-color: #f0f7ff;
}}

.morosidad-table tbody tr:nth-child(n+5) {{
    background-color: #fff7ec;
}}
"""

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<title>Dashboard de indicadores de riesgo crediticio</title>
<style>
{css}
</style>
</head>
<body>
{watermark_div}
<div class="dashboard-wrapper">
  <div class="header">
    <div class="title-block">
      <h1>Dashboard de indicadores de riesgo crediticio</h1>
      <p class="subtitle">Actualizado al {fecha_str}</p>
    </div>
    {corner_logo_html}
  </div>

  <div class="section">
    <h2>Reporte detallado de atrasos</h2>
    <div class="table-container">
      {tabla_atrasos_html}
    </div>
  </div>

  <div class="grid-2">
    <div class="section">
      <h2>Distribución de mora por tramo (último corte)</h2>
      <p class="note">Valores expresados como porcentaje de la mora total del último corte.</p>
      <img src="data:image/png;base64,{dist_b64}" class="chart-img" alt="Distribución de mora por tramo" />
    </div>
    <div class="section">
      <h2>Evolución recaudación promedio diaria</h2>
      <img src="data:image/png;base64,{rec_b64}" class="chart-img" alt="Evolución recaudación promedio diaria" />
    </div>
  </div>

  <div class="section">
    <h2>Evolución % de morosidad</h2>
    <img src="data:image/png;base64,{pct_b64}" class="chart-img" alt="Evolución porcentaje de morosidad" />
  </div>

  <div class="section">
    <h2>Reporte detallado de morosidad</h2>
    <div class="table-container">
      {tabla_morosidad_html}
    </div>
  </div>
</div>
</body>
</html>
"""
    output_path.write_text(html, encoding="utf-8")


# === MAIN ===

def main():
    excel_path = Path(EXCEL_FILE)
    if not excel_path.exists():
        raise SystemExit(f"No se encontró el archivo de Excel: {excel_path}")

    detalle = read_reporte_atrasos(str(excel_path))
    serie = read_serie_morosidad(str(excel_path))
    flujos = read_flujos_promedio(str(excel_path))

    output_path = Path(OUTPUT_HTML)
    generar_html(detalle, serie, flujos, output_path)
    print(f"Dashboard generado en: {output_path.resolve()}")


if __name__ == "__main__":
    main()
