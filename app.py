"""
Simulador de Materiales por Obra - PERI
Web app para calcular materiales necesarios según tipo de proyecto y M2.
"""

import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import math
import traceback

from proyectos import PROYECTOS

# ===== CONFIGURACION =====
st.set_page_config(
    page_title="Simulador Materiales - PERI",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ===== CONSTANTES DE COLOR (mismos del Excel) =====
COLOR_BAJO = "#F1999B"   # rojo (peor)
COLOR_ALTO = "#72CCAA"   # verde (mejor)


def hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))


def rgb_to_hex(rgb):
    return "#{:02X}{:02X}{:02X}".format(*[int(round(c)) for c in rgb])


def fmt_miles(v):
    """Entero con punto como separador de miles (estilo Chile)."""
    try:
        n = int(round(float(v)))
        return f"{n:,}".replace(",", ".")
    except (TypeError, ValueError):
        return v


def fmt_pct(v):
    """Porcentaje con 1 decimal y coma decimal."""
    try:
        return f"{float(v) * 100:.1f}".replace(".", ",") + "%"
    except (TypeError, ValueError):
        return v


def fmt_decimal2(v):
    """2 decimales con coma decimal."""
    try:
        return f"{float(v):.2f}".replace(".", ",")
    except (TypeError, ValueError):
        return v


def interpolar_color(valor, vmin, vmax, color_min_hex, color_max_hex):
    """
    Gradiente de 3 paradas (igual que el formato condicional de Excel):
    min -> color_min, intermedio (50%) -> blanco, max -> color_max.
    """
    if vmax == vmin:
        return "#FFFFFF"
    t = (valor - vmin) / (vmax - vmin)
    t = max(0.0, min(1.0, t))
    blanco = (255, 255, 255)
    if t <= 0.5:
        # interpolar entre color_min y blanco
        rgb_a = hex_to_rgb(color_min_hex)
        rgb_b = blanco
        f = t / 0.5
    else:
        # interpolar entre blanco y color_max
        rgb_a = blanco
        rgb_b = hex_to_rgb(color_max_hex)
        f = (t - 0.5) / 0.5
    rgb = tuple(rgb_a[i] + f * (rgb_b[i] - rgb_a[i]) for i in range(3))
    return rgb_to_hex(rgb)


# ===== CSS PERSONALIZADO =====
st.markdown("""
<style>
    .stApp {
        background-color: #f5f5f5;
    }
    .main-header {
        background: linear-gradient(90deg, #FFCB05 0%, #FFE066 100%);
        padding: 1.2rem 2rem;
        border-radius: 8px;
        margin-bottom: 1.5rem;
        border-left: 6px solid #E30613;
    }
    .main-header h1 {
        color: #E30613;
        margin: 0;
        font-size: 1.8rem;
        font-weight: 800;
    }
    .main-header p {
        color: #333;
        margin: 0;
        font-size: 0.95rem;
    }
    div[data-testid="stMetric"] {
        background: white;
        padding: 1rem;
        border-radius: 8px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
        border-left: 4px solid #E30613;
        text-align: center;
    }
    div[data-testid="stMetric"] > div {
        justify-content: center;
    }
    div[data-testid="stMetric"] label {
        display: flex;
        justify-content: center;
    }
    .stButton button {
        background-color: #E30613;
        color: white;
        font-weight: 600;
        border: none;
        padding: 0.5rem 1.5rem;
    }
    .stButton button:hover {
        background-color: #B30510;
        color: white;
    }
    .stDownloadButton button {
        background-color: #2C7A2C;
        color: white;
        font-weight: 600;
    }
    .stDownloadButton button:hover {
        background-color: #1F5A1F;
    }
    h2, h3 {
        color: #333;
    }
    /* Centrar contenido de las tablas */
    div[data-testid="stDataFrame"] table {
        text-align: center;
        width: 100% !important;
        table-layout: auto;
    }
    div[data-testid="stDataFrame"] th, div[data-testid="stDataFrame"] td {
        text-align: center !important;
    }
    /* Headers de tabla: ajustar texto a varias lineas */
    div[data-testid="stDataFrame"] th {
        white-space: normal !important;
        word-wrap: break-word !important;
        word-break: break-word !important;
        line-height: 1.15 !important;
        vertical-align: middle !important;
        font-size: 0.78rem !important;
        padding: 6px 4px !important;
    }
    div[data-testid="stDataFrame"] td {
        font-size: 0.82rem !important;
        padding: 4px 6px !important;
    }
    /* Tabla resumen bloque superior */
    .resumen-bloque {
        background: white;
        border-radius: 8px;
        padding: 1rem;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
        border-left: 4px solid #E30613;
        margin-bottom: 1rem;
    }
    .resumen-bloque table {
        width: 100%;
        border-collapse: collapse;
        text-align: center;
    }
    .resumen-bloque th, .resumen-bloque td {
        padding: 0.6rem;
        border: 1px solid #ddd;
        text-align: center;
    }
    .resumen-bloque th {
        background-color: #FFCB05;
        font-weight: 700;
        color: #333;
    }
    .resumen-bloque td.row-label {
        background-color: #f5f5f5;
        font-weight: 600;
        text-align: center;
    }
</style>
""", unsafe_allow_html=True)


# ===== CARGA DE STOCK DESDE GOOGLE SHEETS =====
@st.cache_data(ttl=300)
def cargar_stock():
    """Carga la hoja Stock desde Google Sheets. Retorna (df, fecha_mod)."""
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    gc = gspread.authorize(creds)
    sh = gc.open_by_key(st.secrets["SHEET_ID"])
    ws = sh.worksheet("Stock")
    records = ws.get_all_values()
    df = pd.DataFrame(records[1:], columns=records[0])
    for col in df.columns:
        try:
            df[col] = pd.to_numeric(df[col])
        except (ValueError, TypeError):
            pass
    # Leer fecha de modificacion guardada por el sincronizador (rango BR1:BS1)
    fecha_mod = "Desconocida"
    try:
        meta = ws.get("BR1:BS1")
        if meta and len(meta) > 0 and len(meta[0]) >= 2:
            if meta[0][0] == "FECHA_MOD_EXCEL" and meta[0][1]:
                fecha_mod = meta[0][1]
    except Exception:
        pass
    return df, fecha_mod


# ===== FUNCIONES DE BUSQUEDA EN STOCK =====
def lookup_stock_zona1(df_stock, codigo, columna):
    try:
        col_c = pd.to_numeric(df_stock["Codigo Usado"], errors="coerce")
        cod = int(codigo)
        match = df_stock[col_c == cod]
        if match.empty:
            return 0
        val = match.iloc[0][columna]
        try:
            return float(val)
        except (ValueError, TypeError):
            return 0
    except Exception:
        return 0


def lookup_stock_zona2(df_stock, codigo, columna):
    try:
        col_t = pd.to_numeric(df_stock["Codigo Usado Princ."], errors="coerce")
        cod = int(codigo)
        match = df_stock[col_t == cod]
        if match.empty:
            return None
        val = match.iloc[0][columna]
        try:
            return float(val)
        except (ValueError, TypeError):
            return 0
    except Exception:
        return None


def lookup_stock_por_A(df_stock, codigo, columna):
    try:
        col_a = pd.to_numeric(df_stock.iloc[:, 0], errors="coerce")
        cod = int(codigo)
        match = df_stock[col_a == cod]
        if match.empty:
            return 0
        val = match.iloc[0][columna]
        try:
            return float(val)
        except (ValueError, TypeError):
            return 0
    except Exception:
        return 0


# ===== NOMBRES DE COLUMNAS (igual que en el Excel) =====
def nombres_columnas(tipo, m2_base):
    """Devuelve los nombres de columna tal como aparecen en el Excel (fila 9)."""
    codigo_label = "Codigo Artículo Principal" if tipo == "VT_GT" else "Codigo"
    return {
        "codigo": codigo_label,
        "articulo": "Articulo",
        "qty_ref": f"Qty Referencial ({m2_base} m2)",
        "qty_prop": "Qty Proporcional",
        "stock_disp": "Stock Disponible (1000)",
        "stock_total": "Stock Total (1000+5000)",
        "stock_post": "Stock Post Pendientes (1000+5000)",
        "estr_disp": "Estructuras Equivalentes Disponibles",
        "estr_total": "Estructuras Equivalentes Totales (1000+5000)",
        "util_actual": "Utilización Actual (1000+5000)",
        "estr_post": "Estructuras Equivalentes Post Pendientes",
        "util_post": "Utilización Post Pendientes",
        "compra_util": "Compra Según Utilización",
        "compra_estr": "Compra Según Estructuras Objetivo",
    }


# ===== CALCULO DE MATERIALES =====
def calcular_proyecto(tipo, m2_disenar, util_objetivo, estr_objetivo, df_stock):
    proyecto = PROYECTOS[tipo]
    m2_base = proyecto["m2_base"]
    materiales = proyecto["materiales"]
    col = nombres_columnas(tipo, m2_base)

    filas = []
    for mat in materiales:
        codigo = mat["codigo"]
        articulo = mat["articulo"]
        qty_ref = mat["qty_referencial"]
        participa = mat.get("participa_min_max", True)

        qty_prop = math.ceil(qty_ref * m2_disenar / m2_base)

        if tipo == "VT_GT":
            stock_disp_z2 = lookup_stock_zona2(df_stock, codigo, "TOTAL Stock Disponible")
            if stock_disp_z2 is not None:
                stock_disp = stock_disp_z2
                stock_total = lookup_stock_zona2(df_stock, codigo, "TOTAL Stock Total (1X00+5X00)") or 0
                stock_post_pend = lookup_stock_zona2(df_stock, codigo, "TOTAL Stock Post Pendientes (1X00+5X00)") or 0
                util_actual = lookup_stock_zona2(df_stock, codigo, "TOTAL Utilización Actual Principal") or 0
                util_post_pend = lookup_stock_zona2(df_stock, codigo, "TOTAL Utilización Post Pendientes Principal") or 0
            else:
                stock_disp = lookup_stock_zona1(df_stock, codigo, "Stock Disponible")
                stock_total = lookup_stock_zona1(df_stock, codigo, "Stock Total (1X00+5X00)")
                stock_post_pend = lookup_stock_zona1(df_stock, codigo, "Stock Post Pendientes (1X00+5X00)")
                util_actual = lookup_stock_zona1(df_stock, codigo, "Utilización Sin Pendientes (1X00+5X00)")
                util_post_pend = lookup_stock_zona1(df_stock, codigo, "Utilización Post Pendientes (1X00+5X00)")
        else:
            stock_disp = lookup_stock_zona1(df_stock, codigo, "Stock Disponible")
            stock_total = lookup_stock_zona1(df_stock, codigo, "Stock Total (1X00+5X00)")
            stock_post_pend = lookup_stock_zona1(df_stock, codigo, "Stock Post Pendientes (1X00+5X00)")
            util_actual = lookup_stock_zona1(df_stock, codigo, "Utilización Sin Pendientes (1X00+5X00)")
            util_post_pend = lookup_stock_zona1(df_stock, codigo, "Utilización Post Pendientes (1X00+5X00)")

        estr_eq_disp = stock_disp / qty_prop if qty_prop > 0 else 0
        estr_eq_total = stock_total / qty_prop if qty_prop > 0 else 0
        estr_eq_post_pend = 0 if stock_post_pend < 0 else (stock_post_pend / qty_prop if qty_prop > 0 else 0)

        material_obra = lookup_stock_por_A(df_stock, codigo, "Material en Obra")
        stock_nacional = lookup_stock_por_A(df_stock, codigo, "Stock Nacional")
        if util_objetivo > 0:
            compra_util = max(0, (material_obra / util_objetivo) - stock_nacional)
        else:
            compra_util = 0

        if estr_eq_total > estr_objetivo:
            compra_estr = 0
        else:
            compra_estr = (estr_objetivo - estr_eq_total) * qty_prop

        filas.append({
            col["codigo"]: codigo,
            col["articulo"]: articulo,
            col["qty_ref"]: qty_ref,
            col["qty_prop"]: qty_prop,
            col["stock_disp"]: int(round(stock_disp)),
            col["stock_total"]: stock_total,
            col["stock_post"]: stock_post_pend,
            col["estr_disp"]: round(estr_eq_disp, 2),
            col["estr_total"]: round(estr_eq_total, 2),
            col["util_actual"]: round(util_actual, 4),
            col["estr_post"]: round(estr_eq_post_pend, 2),
            col["util_post"]: round(util_post_pend, 4),
            col["compra_util"]: round(compra_util, 1),
            col["compra_estr"]: round(compra_estr, 1),
            "_participa_min_max": participa,
        })

    return pd.DataFrame(filas)


def calcular_resumen_bloque(df_resultado, m2_disenar, col):
    """
    Calcula el bloque resumen: Total Edificio (Bodegas y Post Pendientes)
    y M2 Totales (Bodegas y Post Pendientes).
    Solo considera items con participa_min_max=True.
    En Excel:
      M6 = L6 * C7, M7 = L7 * C7  (ambos multiplican por M2 a Diseñar)
    """
    df_p = df_resultado[df_resultado["_participa_min_max"] == True]
    if df_p.empty:
        return {"total_bodegas": 0, "m2_bodegas": 0, "total_post": 0, "m2_post": 0}

    min_total = df_p[col["estr_total"]].min()
    if (min_total - int(min_total)) <= 0.85:
        k39 = int(min_total)
    else:
        k39 = int(min_total) + 1

    min_post = df_p[col["estr_post"]].min()
    if (min_post - int(min_post)) <= 0.85:
        m39 = int(min_post)
    else:
        m39 = int(min_post) + 1

    return {
        "total_bodegas": k39,
        "m2_bodegas": k39 * m2_disenar,
        "total_post": m39,
        "m2_post": m39 * m2_disenar,
    }


# ===== GENERAR EXCEL DESCARGABLE =====
def generar_excel(df, tipo, m2_disenar, util_objetivo, estr_objetivo, resumen):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = PROYECTOS[tipo]["nombre_display"][:31]

    header_fill = PatternFill(start_color="FFCB05", end_color="FFCB05", fill_type="solid")
    header_font = Font(bold=True, color="000000")
    title_font = Font(bold=True, size=14, color="E30613")
    label_fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Titulo
    ws.cell(row=1, column=1, value=f"Simulador Materiales - {PROYECTOS[tipo]['nombre_display']}")
    ws.cell(row=1, column=1).font = title_font
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=min(len(df.columns), 10))

    # Parametros
    ws.cell(row=3, column=1, value="M² a Diseñar:").font = Font(bold=True)
    ws.cell(row=3, column=2, value=m2_disenar)
    ws.cell(row=4, column=1, value="Utilización Objetivo:").font = Font(bold=True)
    ws.cell(row=4, column=2, value=util_objetivo)
    ws.cell(row=5, column=1, value="Estructuras Objetivo:").font = Font(bold=True)
    ws.cell(row=5, column=2, value=estr_objetivo)
    ws.cell(row=6, column=1, value="Generado:").font = Font(bold=True)
    ws.cell(row=6, column=2, value=datetime.now().strftime("%Y-%m-%d %H:%M"))

    # Bloque resumen Total Edificio / M2 Totales
    ws.cell(row=3, column=5, value=f"Total Edificio {tipo.replace('_', '-')}").fill = header_fill
    ws.cell(row=3, column=5).font = header_font
    ws.cell(row=3, column=5).alignment = center
    ws.cell(row=3, column=5).border = border
    ws.cell(row=3, column=6, value="M2 Totales").fill = header_fill
    ws.cell(row=3, column=6).font = header_font
    ws.cell(row=3, column=6).alignment = center
    ws.cell(row=3, column=6).border = border

    ws.cell(row=4, column=4, value="Bodegas 1000+5000").fill = label_fill
    ws.cell(row=4, column=4).font = Font(bold=True)
    ws.cell(row=4, column=4).border = border
    ws.cell(row=4, column=4).alignment = center
    ws.cell(row=4, column=5, value=resumen["total_bodegas"]).border = border
    ws.cell(row=4, column=5).alignment = center
    ws.cell(row=4, column=6, value=resumen["m2_bodegas"]).border = border
    ws.cell(row=4, column=6).alignment = center

    ws.cell(row=5, column=4, value="Post Pendientes").fill = label_fill
    ws.cell(row=5, column=4).font = Font(bold=True)
    ws.cell(row=5, column=4).border = border
    ws.cell(row=5, column=4).alignment = center
    ws.cell(row=5, column=5, value=resumen["total_post"]).border = border
    ws.cell(row=5, column=5).alignment = center
    ws.cell(row=5, column=6, value=resumen["m2_post"]).border = border
    ws.cell(row=5, column=6).alignment = center

    # Tabla principal (sin columna interna _participa_min_max)
    df_export = df.drop(columns=["_participa_min_max"], errors="ignore")
    header_row = 8
    for col_idx, col_name in enumerate(df_export.columns, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border

    for row_idx, row in enumerate(df_export.itertuples(index=False), start=header_row + 1):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = border
            cell.alignment = center
            if isinstance(value, float):
                cell.number_format = "0.00"

    for col_idx in range(1, len(df_export.columns) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 18
    ws.column_dimensions["B"].width = 35
    ws.row_dimensions[header_row].height = 40

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# ===== UI =====

col_logo, col_titulo = st.columns([1, 5])
with col_logo:
    st.image("logo_peri.png", width=120)
with col_titulo:
    st.markdown(
        '<div class="main-header"><h1>Simulador de Materiales por Obra</h1>'
        '<p>Cálculo de cantidades y stock según tipo de proyecto y metros cuadrados.</p></div>',
        unsafe_allow_html=True,
    )

with st.sidebar:
    st.header("Parámetros del proyecto")

    tipo_label_map = {
        "DOMINO": "🧱 Edificación Muro DOMINO",
        "TRIO": "🧱 Edificación Muro TRIO",
        "VT_GT": "🏗️ Edificación Losa VT-GT",
    }

    tipo = st.radio(
        "Tipo de proyecto",
        options=list(PROYECTOS.keys()),
        format_func=lambda x: tipo_label_map[x],
    )

    proyecto = PROYECTOS[tipo]

    st.divider()

    m2_disenar = st.number_input(
        "M² a diseñar",
        min_value=1,
        value=int(proyecto["m2_base"]),
        step=10,
        help=f"M² base de referencia del proyecto: {proyecto['m2_base']} m²"
    )

    util_objetivo = st.slider(
        "Utilización objetivo",
        min_value=0.50,
        max_value=1.00,
        value=float(proyecto["utilizacion_objetivo_default"]),
        step=0.05,
    )

    estr_objetivo = st.number_input(
        "Estructuras objetivo",
        min_value=1,
        value=int(proyecto["estructuras_objetivo_default"]),
        step=1,
    )

    st.divider()

    if st.button("🔄 Refrescar stock"):
        st.cache_data.clear()
        st.rerun()


# Cargar stock
try:
    with st.spinner("Cargando stock..."):
        df_stock, fecha_mod = cargar_stock()
    st.success("✅ Stock Cargado")
    st.info(f"📅 Stock Actualizado al: {fecha_mod}")
except Exception:
    st.error("Error cargando stock")
    st.code(traceback.format_exc())
    st.stop()


# Calcular
m2_base = proyecto["m2_base"]
col = nombres_columnas(tipo, m2_base)
df_resultado = calcular_proyecto(tipo, m2_disenar, util_objetivo, estr_objetivo, df_stock)
resumen = calcular_resumen_bloque(df_resultado, m2_disenar, col)


# ===== TITULO DEL PROYECTO =====
st.subheader(f"📊 {proyecto['nombre_display']}")

# ===== BLOQUE RESUMEN (Total Edificio / M2 Totales) =====
nombre_corto = tipo.replace("_", "-")
bloque_html = f"""
<div class="resumen-bloque">
    <table>
        <thead>
            <tr>
                <th></th>
                <th>Total Edificio {nombre_corto}</th>
                <th>M2 Totales</th>
                <th>Utilización Objetivo</th>
                <th>Estructuras Objetivo</th>
            </tr>
        </thead>
        <tbody>
            <tr>
                <td class="row-label">Bodegas 1000+5000</td>
                <td>{resumen['total_bodegas']}</td>
                <td>{resumen['m2_bodegas']:,}</td>
                <td rowspan="2" style="vertical-align:middle;">{util_objetivo*100:.0f}%</td>
                <td rowspan="2" style="vertical-align:middle;">{estr_objetivo}</td>
            </tr>
            <tr>
                <td class="row-label">Post Pendientes</td>
                <td>{resumen['total_post']}</td>
                <td>{resumen['m2_post']:,}</td>
            </tr>
        </tbody>
    </table>
</div>
"""
st.markdown(bloque_html, unsafe_allow_html=True)


# ===== VISTA RESUMEN =====
# Columnas mostradas en vista resumen (Excel: C, D, F, G, H, I, J, K, L, P, Q)
st.subheader("📋 Vista resumen")

columnas_resumen = [
    col["codigo"],      # C
    col["articulo"],    # D
    col["qty_prop"],    # F
    col["stock_disp"],  # G
    col["stock_total"], # H
    col["stock_post"],  # I
    col["estr_disp"],   # J
    col["estr_total"],  # K
    col["util_actual"], # L
    col["estr_post"],   # M
    col["util_post"],   # N
    col["compra_util"], # P
    col["compra_estr"], # Q
]
df_resumen = df_resultado[columnas_resumen + ["_participa_min_max"]].copy()


# ===== FORMATO CONDICIONAL (gradiente entre #F1999B y #72CCAA) =====
# Calcular min/max SOLO entre items que participan (participa_min_max=True)
df_part = df_resultado[df_resultado["_participa_min_max"] == True]

# Columnas con gradiente: bajo=rojo, alto=verde (Estructuras Equivalentes)
cols_estructuras_gradiente = [col["estr_disp"], col["estr_total"], col["estr_post"]]

# Columnas con gradiente INVERTIDO: bajo=verde, alto=rojo (Utilizaciones)
cols_util_gradiente_inv = [col["util_actual"], col["util_post"]]

# Pre-calculamos min/max por columna para no recalcular en cada celda
rangos = {}
for c in cols_estructuras_gradiente + cols_util_gradiente_inv:
    if c in df_part.columns and not df_part.empty:
        rangos[c] = (df_part[c].min(), df_part[c].max())


def color_celda(valor, columna, participa):
    """Devuelve el estilo CSS para una celda segun la columna y si participa."""
    if not participa:
        return ""
    if columna not in rangos:
        return ""
    vmin, vmax = rangos[columna]
    try:
        v = float(valor)
    except (TypeError, ValueError):
        return ""
    if columna in cols_estructuras_gradiente:
        # bajo -> rojo, alto -> verde
        bg = interpolar_color(v, vmin, vmax, COLOR_BAJO, COLOR_ALTO)
    elif columna in cols_util_gradiente_inv:
        # bajo -> verde, alto -> rojo (invertido)
        bg = interpolar_color(v, vmin, vmax, COLOR_ALTO, COLOR_BAJO)
    else:
        return ""
    return f"background-color: {bg}; color: #333;"


def estilo_fila_resumen(row):
    participa = row["_participa_min_max"]
    estilos = []
    for c in row.index:
        if c in cols_estructuras_gradiente + cols_util_gradiente_inv:
            estilos.append(color_celda(row[c], c, participa))
        else:
            estilos.append("")
    return estilos


# Formato numerico de columnas para vista resumen
format_resumen = {}
for c in [col["stock_disp"], col["stock_total"], col["stock_post"],
          col["compra_util"], col["compra_estr"], col["qty_prop"]]:
    if c in df_resumen.columns:
        format_resumen[c] = fmt_miles
for c in [col["estr_disp"], col["estr_total"], col["estr_post"]]:
    if c in df_resumen.columns:
        format_resumen[c] = fmt_decimal2
for c in [col["util_actual"], col["util_post"]]:
    if c in df_resumen.columns:
        format_resumen[c] = fmt_pct

# Preparar dataframe sin la columna interna para el styler
df_resumen_show = df_resumen.drop(columns=["_participa_min_max"])
participa_map = df_resumen["_participa_min_max"].tolist()


def estilo_fila_resumen_show(row):
    idx = row.name
    try:
        participa = participa_map[df_resumen_show.index.get_loc(idx)]
    except Exception:
        participa = True
    estilos = []
    for c in row.index:
        if c in cols_estructuras_gradiente + cols_util_gradiente_inv:
            estilos.append(color_celda(row[c], c, participa))
        else:
            estilos.append("")
    return estilos


styled_resumen = (
    df_resumen_show.style
    .format(format_resumen)
    .apply(estilo_fila_resumen_show, axis=1)
    .set_properties(**{"text-align": "center"})
    .set_table_styles([
        {"selector": "th", "props": [
            ("text-align", "center"),
            ("white-space", "normal"),
            ("word-wrap", "break-word"),
            ("vertical-align", "middle"),
        ]},
        {"selector": "td", "props": [("white-space", "nowrap")]},
    ])
)

st.dataframe(
    styled_resumen,
    use_container_width=True,
    hide_index=True,
    height=min(35 * (len(df_resumen) + 1) + 10, 600),
)


# ===== DETALLE COMPLETO =====
# Detalle: todas las columnas C a Q excepto O "Ratio de Diseño"
with st.expander("🔍 Ver detalle técnico completo (todas las columnas)"):
    columnas_detalle = [
        col["codigo"],
        col["articulo"],
        col["qty_ref"],
        col["qty_prop"],
        col["stock_disp"],
        col["stock_total"],
        col["stock_post"],
        col["estr_disp"],
        col["estr_total"],
        col["util_actual"],
        col["estr_post"],
        col["util_post"],
        col["compra_util"],
        col["compra_estr"],
    ]
    df_detalle = df_resultado[columnas_detalle + ["_participa_min_max"]].copy()

    format_detalle = {}
    for c in [col["qty_ref"], col["qty_prop"], col["stock_disp"], col["stock_total"],
              col["stock_post"], col["compra_util"], col["compra_estr"]]:
        if c in df_detalle.columns:
            format_detalle[c] = fmt_miles
    for c in [col["estr_disp"], col["estr_total"], col["estr_post"]]:
        if c in df_detalle.columns:
            format_detalle[c] = fmt_decimal2
    for c in [col["util_actual"], col["util_post"]]:
        if c in df_detalle.columns:
            format_detalle[c] = fmt_pct

    df_detalle_show = df_detalle.drop(columns=["_participa_min_max"])
    participa_map_det = df_detalle["_participa_min_max"].tolist()

    def estilo_fila_detalle_show(row):
        idx = row.name
        try:
            participa = participa_map_det[df_detalle_show.index.get_loc(idx)]
        except Exception:
            participa = True
        estilos = []
        for c in row.index:
            if c in cols_estructuras_gradiente + cols_util_gradiente_inv:
                estilos.append(color_celda(row[c], c, participa))
            else:
                estilos.append("")
        return estilos

    styled_detalle = (
        df_detalle_show.style
        .format(format_detalle)
        .apply(estilo_fila_detalle_show, axis=1)
        .set_properties(**{"text-align": "center"})
        .set_table_styles([
            {"selector": "th", "props": [
                ("text-align", "center"),
                ("white-space", "normal"),
                ("word-wrap", "break-word"),
                ("vertical-align", "middle"),
            ]},
            {"selector": "td", "props": [("white-space", "nowrap")]},
        ])
    )

    st.dataframe(styled_detalle, use_container_width=True, hide_index=True)


# ===== DESCARGA =====
# El Excel descargado contiene las mismas columnas que el detalle tecnico
st.divider()
col_dl1, col_dl2 = st.columns([2, 5])
with col_dl1:
    df_descarga = df_resultado[columnas_detalle].copy()
    excel_bytes = generar_excel(df_descarga, tipo, m2_disenar, util_objetivo, estr_objetivo, resumen)
    fecha = datetime.now().strftime("%Y%m%d_%H%M")
    st.download_button(
        label="📥 Descargar Excel resumen",
        data=excel_bytes,
        file_name=f"materiales_{tipo}_{fecha}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
with col_dl2:
    st.caption("El Excel descargado contiene las mismas columnas del detalle técnico.")

st.divider()
st.caption("💡 Para refrescar el stock, usa el botón 'Refrescar stock' en el panel lateral.")
