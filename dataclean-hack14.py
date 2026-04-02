import streamlit as st
import pandas as pd
import numpy as np
import re
import io
import unicodedata
import chardet
from datetime import datetime

st.set_page_config(page_title="DataClean Pro v3", page_icon="🧹", layout="wide", initial_sidebar_state="expanded")

# ==============================================================================
# IDIOMAS (compacto)
# ==============================================================================
L = {
  "es": {
    "title":"🧹 DataClean Pro v3","subtitle":"Limpieza, validación y transformación profesional de datos",
    "lang":"🌐 Idioma","load":"📂 Cargar Archivo","load_label":"Archivo principal",
    "load_help":"Formatos: .xlsx .xls .csv .txt .json .parquet — Procesado localmente.",
    "log":"📋 Registro","log_empty":"Acciones aparecerán aquí...",
    "rows":"filas","cols":"columnas","no_file":"👈 Carga un archivo para comenzar",
    "tab_explore":"📊 Explorar","tab_stats":"📈 Estadísticas","tab_profile":"🔬 Perfilado",
    "tab_diag":"🔍 Diagnóstico","tab_clean":"🧹 Limpieza","tab_dup":"📋 Duplicados",
    "tab_struct":"🔧 Estructura","tab_rules":"🧪 Validación","tab_join":"🔀 Cruce","tab_export":"📤 Exportar",
    "guide":"📖 ¿Para qué sirve?",
    "explore_guide":"Filtra datos con <b>múltiples filtros simultáneos</b> incluyendo rangos numéricos y fechas. Descarga los resultados filtrados.",
    "stats_guide":"Resumen estadístico con métricas, distribución por columna, gráficas y <b>matriz de correlación</b>.",
    "profile_guide":"Perfilado inteligente por columna: tipo, top valores, distribución, nulos, outliers y notas.",
    "diag_guide":"Analiza el archivo completo. Cada error explicado con severidad, cantidad y ejemplos reales.",
    "clean_guide":"<b>⚡ Toda la tabla</b> o <b>🎯 Por columna</b>. Incluye vista previa de cambios, imputación de nulos y limpieza condicional.",
    "dup_guide":"Busca y elimina duplicados. Selecciona columnas clave y elige cuál conservar.",
    "struct_guide":"Agregar, eliminar, renombrar columnas. Ordenar, campos calculados y notas.",
    "rules_guide":"Reglas personalizadas: rango, email, regex, unicidad, validación cruzada entre columnas y más.",
    "join_guide":"Carga un segundo archivo y cruza por columna clave. Estadísticas del cruce incluidas.",
    "export_guide":"Descarga en Excel/CSV. Exporta solo columnas seleccionadas. Reporte de diagnóstico.",
    "btn_diag":"▶️ Ejecutar Diagnóstico","btn_clean_all":"🚀 Aplicar a toda la tabla",
    "btn_clean_col":"✅ Aplicar a esta columna","btn_del_dup":"🗑️ Eliminar Duplicados",
    "btn_undo":"↩️ Deshacer","btn_redo":"↪️ Rehacer","btn_restore":"⏪ Restaurar original",
    "all_table":"#### ⚡ Aplicar a TODA la tabla","one_col":"#### 🎯 Columna específica",
    "op_trim":"Limpiar espacios","op_lb":"Eliminar saltos de línea","op_form":"Limpiar fórmulas",
    "op_upper":"MAYÚSCULAS","op_lower":"minúsculas","op_title":"Título (Primera Letra Mayúscula)",
    "op_accent":"Quitar tildes","op_quotes":"Quitar comillas","op_special":"Quitar especiales",
    "op_bullets":"Quitar viñetas","op_numeric":"A numérico (convierte texto a número)",
    "op_date":"A fecha (convierte texto a fecha)","find":"Buscar:","replace":"Reemplazar con:",
    "filter_no":"(Sin filtro)","contains":"Contiene","exact":"Exacto","starts":"Empieza con",
    "ends":"Termina con","range":"Rango numérico","date_range":"Rango de fecha",
    "active_filters":"Filtros activos","results":"Resultados","of":"de","showing_all":"Mostrando todo",
    "keep_first":"Primero","keep_last":"Último","keep_none":"Ninguno",
    "add_col":"Agregar","del_col":"Eliminar","rename_col":"Renombrar",
    "sort_data":"Ordenar","calc_field":"Calculados","col_notes":"Notas",
    "asc":"Ascendente","desc":"Descendente",
    "quality":"Calidad","total_issues":"Problemas","critical":"🔴 Críticos","warning_l":"🟡 Advertencias","info_l":"🔵 Info",
    "sev_c":"🔴 CRÍTICO","sev_w":"🟡 ADVERTENCIA","sev_i":"🔵 INFORMATIVO",
    "dev":"Desarrollado por",
    "preview_before":"Vista previa ANTES:","preview_after":"Vista previa DESPUÉS:",
    "affected":"celdas afectadas","impute":"Imputar nulos","impute_mean":"Media","impute_median":"Mediana",
    "impute_mode":"Moda","impute_value":"Valor fijo:","impute_btn":"Imputar",
    "drop_nulls":"Eliminar filas con nulos en:","drop_nulls_btn":"Eliminar filas",
    "regex_find":"Buscar (regex):","regex_help":"Usa expresiones regulares para búsquedas avanzadas",
    "rule_range":"Rango numérico","rule_email":"Email válido","rule_regex":"Regex personalizada",
    "rule_unique":"Valores únicos","rule_cross":"Validación cruzada (col A ≤ col B)",
    "rule_not_empty":"No vacío","rule_no_future":"Fecha no futura","rule_len":"Largo texto",
    "rule_values":"Valores permitidos",
    "join_stats":"Estadísticas del cruce","join_matched":"Coincidencias","join_left_only":"Solo en principal",
    "join_right_only":"Solo en secundario","join_keep_cols":"Columnas a conservar del secundario:",
    "export_select_cols":"Seleccionar columnas a exportar:",
    "warn_low_encoding":"⚠️ Confianza de encoding baja ({:.0%}). Posible pérdida de datos.",
    "select_separator":"Seleccionar separador manualmente:",
    "auto":"Automático",
    "sampling":"⚡ Archivo grande ({:,} filas). Mostrando muestra de {:,} filas.",
    "correlation":"Matriz de correlación","outliers":"Outliers detectados (IQR)",
    "rule_coords":"Coordenadas válidas (lat/lon)","coords_lat":"Columna Latitud:","coords_lon":"Columna Longitud:",
    "coords_invalid":"Coordenadas inválidas","coords_out_range":"Fuera de rango",
    "coords_guide":"Valida que latitud esté entre -90 y 90, longitud entre -180 y 180, y que no sean 0,0.",
    # --- Claves faltantes agregadas ---
    "dl_filtered":"📥 Descargar filtrado",
    "dl_diag":"📥 Descargar diagnóstico",
    "compare":"Comparación original vs actual",
    "history":"Historial de cambios",
    "no_history":"Sin historial aún",
    "join_file":"Archivo secundario",
    "join_col_main":"Columna clave (principal):",
    "join_col_sec":"Columna clave (secundario):",
    "join_type":"Tipo de cruce:",
    "join_left":"Left (todo principal + coincidencias)",
    "join_inner":"Inner (solo coincidencias)",
    "join_outer":"Outer (todo de ambos)",
    "btn_join":"🔀 Ejecutar Cruce",
    "rule_type":"Tipo de regla:",
    # Nuevos textos para corrección de coordenadas
    "op_fix_coords":"📍 Corregir coordenadas",
    "coord_type_lat":"Latitud (-90 a 90)",
    "coord_type_lon":"Longitud (-180 a 180)",
  },
  "en": {
    "title":"🧹 DataClean Pro v3","subtitle":"Professional data cleaning, validation and transformation",
    "lang":"🌐 Language","load":"📂 Load File","load_label":"Main file",
    "load_help":"Formats: .xlsx .xls .csv .txt .json .parquet — Processed locally.",
    "log":"📋 Log","log_empty":"Actions will appear here...",
    "rows":"rows","cols":"columns","no_file":"👈 Load a file to get started",
    "tab_explore":"📊 Explore","tab_stats":"📈 Statistics","tab_profile":"🔬 Profiling",
    "tab_diag":"🔍 Diagnostics","tab_clean":"🧹 Cleaning","tab_dup":"📋 Duplicates",
    "tab_struct":"🔧 Structure","tab_rules":"🧪 Validation","tab_join":"🔀 Join","tab_export":"📤 Export",
    "guide":"📖 What is this for?",
    "explore_guide":"Filter data with <b>multiple simultaneous filters</b> including numeric ranges and dates. Download filtered results.",
    "stats_guide":"Statistical summary with metrics, column distribution, charts and <b>correlation matrix</b>.",
    "profile_guide":"Smart column profiling: type, top values, distribution, nulls, outliers and notes.",
    "diag_guide":"Full file analysis. Each error explained with severity, count and real examples.",
    "clean_guide":"<b>⚡ Entire table</b> or <b>🎯 By column</b>. Includes change preview, null imputation and conditional cleaning.",
    "dup_guide":"Find and remove duplicates. Select key columns and choose which to keep.",
    "struct_guide":"Add, delete, rename columns. Sort, calculated fields and notes.",
    "rules_guide":"Custom rules: range, email, regex, uniqueness, cross-column validation and more.",
    "join_guide":"Load a second file and join by key column. Join statistics included.",
    "export_guide":"Download Excel/CSV. Export selected columns only. Diagnostic report.",
    "btn_diag":"▶️ Run Diagnostics","btn_clean_all":"🚀 Apply to entire table",
    "btn_clean_col":"✅ Apply to this column","btn_del_dup":"🗑️ Delete Duplicates",
    "btn_undo":"↩️ Undo","btn_redo":"↪️ Redo","btn_restore":"⏪ Restore original",
    "all_table":"#### ⚡ Apply to ENTIRE table","one_col":"#### 🎯 Specific column",
    "op_trim":"Clean spaces","op_lb":"Remove line breaks","op_form":"Clean formulas",
    "op_upper":"UPPERCASE","op_lower":"lowercase","op_title":"Title Case (First Letter Capital)",
    "op_accent":"Remove accents","op_quotes":"Remove quotes","op_special":"Remove special chars",
    "op_bullets":"Remove bullets","op_numeric":"To numeric (convert text to number)",
    "op_date":"To date (convert text to date)","find":"Find:","replace":"Replace with:",
    "filter_no":"(No filter)","contains":"Contains","exact":"Exact","starts":"Starts with",
    "ends":"Ends with","range":"Numeric range","date_range":"Date range",
    "active_filters":"Active filters","results":"Results","of":"of","showing_all":"Showing all",
    "keep_first":"First","keep_last":"Last","keep_none":"None",
    "add_col":"Add","del_col":"Delete","rename_col":"Rename",
    "sort_data":"Sort","calc_field":"Calculated","col_notes":"Notes",
    "asc":"Ascending","desc":"Descending",
    "quality":"Quality","total_issues":"Issues","critical":"🔴 Critical","warning_l":"🟡 Warnings","info_l":"🔵 Info",
    "sev_c":"🔴 CRITICAL","sev_w":"🟡 WARNING","sev_i":"🔵 INFO",
    "dev":"Developed by",
    "preview_before":"Preview BEFORE:","preview_after":"Preview AFTER:",
    "affected":"cells affected","impute":"Impute nulls","impute_mean":"Mean","impute_median":"Median",
    "impute_mode":"Mode","impute_value":"Fixed value:","impute_btn":"Impute",
    "drop_nulls":"Drop rows with nulls in:","drop_nulls_btn":"Drop rows",
    "regex_find":"Find (regex):","regex_help":"Use regular expressions for advanced search",
    "rule_range":"Numeric range","rule_email":"Valid email","rule_regex":"Custom regex",
    "rule_unique":"Unique values","rule_cross":"Cross-column (col A ≤ col B)",
    "rule_not_empty":"Not empty","rule_no_future":"Date not future","rule_len":"Text length",
    "rule_values":"Allowed values",
    "join_stats":"Join statistics","join_matched":"Matched","join_left_only":"Main only",
    "join_right_only":"Secondary only","join_keep_cols":"Columns to keep from secondary:",
    "export_select_cols":"Select columns to export:",
    "warn_low_encoding":"⚠️ Low encoding confidence ({:.0%}). Possible data loss.",
    "select_separator":"Select separator manually:",
    "auto":"Auto",
    "sampling":"⚡ Large file ({:,} rows). Showing sample of {:,} rows.",
    "correlation":"Correlation matrix","outliers":"Outliers detected (IQR)",
    "rule_coords":"Valid coordinates (lat/lon)","coords_lat":"Latitude column:","coords_lon":"Longitude column:",
    "coords_invalid":"Invalid coordinates","coords_out_range":"Out of range",
    "coords_guide":"Validates latitude between -90 and 90, longitude between -180 and 180, and not 0,0.",
    # --- Missing keys added ---
    "dl_filtered":"📥 Download filtered",
    "dl_diag":"📥 Download diagnostics",
    "compare":"Original vs current comparison",
    "history":"Change history",
    "no_history":"No history yet",
    "join_file":"Secondary file",
    "join_col_main":"Key column (main):",
    "join_col_sec":"Key column (secondary):",
    "join_type":"Join type:",
    "join_left":"Left (all main + matches)",
    "join_inner":"Inner (matches only)",
    "join_outer":"Outer (all from both)",
    "btn_join":"🔀 Execute Join",
    "rule_type":"Rule type:",
    # New for coordinate correction
    "op_fix_coords":"📍 Fix coordinates",
    "coord_type_lat":"Latitude (-90 to 90)",
    "coord_type_lon":"Longitude (-180 to 180)",
  }
}

# ==============================================================================
# ESTADO
# ==============================================================================
defs = {"df":None,"df_original":None,"file_name":"","logs":[],"diagnostics":None,
        "history_stack":[],"redo_stack":[],"lang":"es","num_filters":1,"col_notes":{},"theme":"dark"}
for k, v in defs.items():
    if k not in st.session_state:
        st.session_state[k] = v

MAX_UNDO = 15
SAMPLE_THRESHOLD = 50000
SAMPLE_SIZE = 10000

def t(k):
    return L[st.session_state.lang].get(k, k)

def log(msg, tp="info"):
    ic = {"info":"ℹ️","success":"✅","warning":"⚠️","error":"❌"}
    st.session_state.logs.append({"time":datetime.now().strftime("%H:%M:%S"), "msg":msg, "type":tp, "icon":ic.get(tp,"ℹ️")})

def push_undo(label):
    if st.session_state.df is not None:
        st.session_state.history_stack.append({
            "label":label, "time":datetime.now().strftime("%H:%M:%S"),
            "df":st.session_state.df.copy(),
            "rows":len(st.session_state.df), "cols":len(st.session_state.df.columns)
        })
        if len(st.session_state.history_stack) > MAX_UNDO:
            st.session_state.history_stack.pop(0)
        st.session_state.redo_stack.clear()

def undo():
    if len(st.session_state.history_stack) > 1:
        st.session_state.redo_stack.append({"label":"redo","df":st.session_state.df.copy()})
        st.session_state.history_stack.pop()
        snap = st.session_state.history_stack[-1]
        st.session_state.df = snap["df"].copy()
        log("↩️ " + snap["label"], "warning")

def redo():
    if st.session_state.redo_stack:
        push_undo("redo")
        snap = st.session_state.redo_stack.pop()
        st.session_state.df = snap["df"].copy()
        log("↪️ Rehacer", "info")

# ==============================================================================
# TEMAS
# ==============================================================================
THEMES = {
    "dark": {
        "name_es": "🌙 Oscuro", "name_en": "🌙 Dark",
        "bg": "#0f172a", "bg2": "#1e293b", "bg3": "#334155", "border": "#475569",
        "text": "#f8fafc", "text2": "#94a3b8", "text3": "#64748b",
        "accent": "#3b82f6", "accent2": "#06b6d4",
        "guide_bg": "rgba(59,130,246,.08)", "guide_border": "rgba(59,130,246,.25)", "guide_text": "#93c5fd", "guide_title": "#60a5fa",
        "card_bg": "#1e293b", "card_border": "#334155",
        "error_bg": "#1e293b",
    },
    "midnight": {
        "name_es": "🔵 Azul Oscuro", "name_en": "🔵 Midnight Blue",
        "bg": "#0a1628", "bg2": "#111d35", "bg3": "#1a2744", "border": "#2a3f5f",
        "text": "#e2e8f0", "text2": "#8fa3c4", "text3": "#5a7399",
        "accent": "#4f8ff7", "accent2": "#38bdf8",
        "guide_bg": "rgba(79,143,247,.1)", "guide_border": "rgba(79,143,247,.3)", "guide_text": "#8fb8f7", "guide_title": "#4f8ff7",
        "card_bg": "#111d35", "card_border": "#2a3f5f",
        "error_bg": "#111d35",
    },
    "light": {
        "name_es": "☀️ Claro", "name_en": "☀️ Light",
        "bg": "#f8fafc", "bg2": "#ffffff", "bg3": "#f1f5f9", "border": "#e2e8f0",
        "text": "#0f172a", "text2": "#475569", "text3": "#94a3b8",
        "accent": "#2563eb", "accent2": "#0891b2",
        "guide_bg": "rgba(37,99,235,.06)", "guide_border": "rgba(37,99,235,.2)", "guide_text": "#1e40af", "guide_title": "#2563eb",
        "card_bg": "#ffffff", "card_border": "#e2e8f0",
        "error_bg": "#ffffff",
    },
    "green": {
        "name_es": "🌿 Verde Oscuro", "name_en": "🌿 Dark Green",
        "bg": "#0a1a14", "bg2": "#0f251c", "bg3": "#163328", "border": "#1e4a37",
        "text": "#e2f5ec", "text2": "#8abfa5", "text3": "#5a9478",
        "accent": "#22c55e", "accent2": "#10b981",
        "guide_bg": "rgba(34,197,94,.08)", "guide_border": "rgba(34,197,94,.25)", "guide_text": "#86efac", "guide_title": "#22c55e",
        "card_bg": "#0f251c", "card_border": "#1e4a37",
        "error_bg": "#0f251c",
    },
    "purple": {
        "name_es": "💜 Púrpura", "name_en": "💜 Purple",
        "bg": "#13091f", "bg2": "#1a1030", "bg3": "#251845", "border": "#3b2266",
        "text": "#ede9fe", "text2": "#a78bfa", "text3": "#7c5cbf",
        "accent": "#a855f7", "accent2": "#c084fc",
        "guide_bg": "rgba(168,85,247,.08)", "guide_border": "rgba(168,85,247,.25)", "guide_text": "#c4b5fd", "guide_title": "#a855f7",
        "card_bg": "#1a1030", "card_border": "#3b2266",
        "error_bg": "#1a1030",
    },
}

def get_theme():
    return THEMES.get(st.session_state.theme, THEMES["dark"])

# ==============================================================================
# ESTILOS
# ==============================================================================
th = get_theme()
css = """<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;800&display=swap');

/* ---- Base ---- */
.stApp {{
    font-family:'Inter',sans-serif;
    background-color: {bg};
    color: {text};
}}
#MainMenu {{visibility:hidden}}
header {{visibility:hidden}}

/* ---- Sidebar ---- */
.stApp [data-testid="stSidebar"] {{
    background-color: {bg2};
}}

/* ---- Guia info box ---- */
.gb {{
    background:{guide_bg};border:1px solid {guide_border};border-radius:10px;
    padding:12px;margin-bottom:12px;font-size:13px;color:{guide_text};line-height:1.5
}}
.gb h4 {{margin:0 0 4px;color:{guide_title};font-size:13px}}

/* ---- Main header ---- */
.mh {{
    background:linear-gradient(135deg,{bg2},{bg});padding:14px 20px;border-radius:12px;
    margin-bottom:14px;border:1px solid {border}
}}
.mh h1 {{
    background:linear-gradient(135deg,{accent},{accent2});
    -webkit-background-clip:text;-webkit-text-fill-color:transparent;font-size:24px;margin:0
}}
.mh p {{color:{text2};margin:0;font-size:12px}}

/* ---- Footer ---- */
.ft {{
    position:fixed;bottom:6px;right:14px;z-index:9999;font-size:10px;
    color:{text3};font-weight:600;letter-spacing:1px;opacity:.7
}}
.ft span {{
    background:linear-gradient(135deg,{accent},{accent2});
    -webkit-background-clip:text;-webkit-text-fill-color:transparent;font-weight:800
}}

/* ---- Error/diagnostic card ---- */
.ec {{
    background:{error_bg};border-radius:8px;padding:12px;margin-bottom:8px;
    border-left:4px solid {accent}
}}

/* ---- Profile/feature card ---- */
.pc {{
    background:{card_bg} !important;
    border:1px solid {card_border} !important;
    border-radius:10px;
    padding:14px;
    text-align:center;
    color:{text} !important;
}}
.pc .n {{font-size:24px;font-weight:800;color:{text} !important;}}
.pc .l {{font-size:11px;color:{text2} !important;margin-top:2px}}

/* ---- Preview block ---- */
.prev {{
    background:{bg};border:1px solid {border};border-radius:8px;
    padding:10px;font-size:12px;margin:6px 0
}}

/* ---- Metric cards ---- */
div[data-testid="stMetric"] {{
    background: {card_bg} !important;
    border: 1px solid {card_border} !important;
    border-radius: 10px !important;
    padding: 10px 14px !important;
}}
div[data-testid="stMetric"] label {{color: {text2} !important;}}
div[data-testid="stMetric"] [data-testid="stMetricValue"] {{color: {text} !important;}}
div[data-testid="stMetric"] [data-testid="stMetricDelta"] {{color: {text2} !important;}}

/* ---- Streamlit elements override ---- */
details[data-testid="stExpander"] {{
    background-color: {bg2} !important;
    border: 1px solid {border} !important;
    border-radius: 8px !important;
}}
details[data-testid="stExpander"] summary {{
    color: {text} !important;
}}

/* Tabs */
.stTabs [data-baseweb="tab-list"] {{
    background-color: {bg2};
    border-radius: 8px;
    gap: 2px;
    margin-bottom: 10px;
    position: relative;
    z-index: 5;
}}
.stTabs [data-baseweb="tab"] {{
    color: {text2} !important;
    background-color: transparent;
    border-radius: 6px;
}}
.stTabs [aria-selected="true"] {{
    color: {text} !important;
    background-color: {bg3} !important;
}}

/* Selectbox, text input, multiselect, number input */
div[data-baseweb="select"] > div {{
    background-color: {bg2} !important;
    border-color: {border} !important;
    color: {text} !important;
}}
div[data-baseweb="select"] > div:hover {{
    border-color: {accent} !important;
}}
div[data-baseweb="input"] > div {{
    background-color: {bg2} !important;
    border-color: {border} !important;
    color: {text} !important;
}}

/* Dataframes */
.stDataFrame {{
    border: 1px solid {border} !important;
    border-radius: 8px !important;
}}

/* Botones primarios */
.stButton > button[kind="primary"], .stButton > button[data-testid="stBaseButton-primary"] {{
    background: linear-gradient(135deg, {accent}, {accent2}) !important;
    color: #ffffff !important;
    border: none !important;
    font-weight: 600 !important;
}}

/* Botones secundarios */
.stButton > button {{
    background-color: {bg3} !important;
    color: {text} !important;
    border: 1px solid {border} !important;
}}
.stButton > button:hover {{
    border-color: {accent} !important;
}}

/* Download buttons */
.stDownloadButton > button {{
    background-color: {bg2} !important;
    color: {text} !important;
    border: 1px solid {border} !important;
}}
.stDownloadButton > button:hover {{
    border-color: {accent} !important;
    background-color: {bg3} !important;
}}

/* Checkboxes labels */
.stCheckbox label span {{
    color: {text} !important;
}}

/* Radio buttons */
.stRadio label span {{
    color: {text} !important;
}}

/* Alert/info/warning/success/error boxes */
div[data-testid="stAlert"] {{
    background-color: {bg2} !important;
    border: 1px solid {border} !important;
    color: {text} !important;
}}

/* File uploader */
div[data-testid="stFileUploader"] section {{
    background-color: {bg2} !important;
    border: 1px solid {border} !important;
    border-radius: 8px !important;
}}
div[data-testid="stFileUploader"] section div {{
    color: {text2} !important;
}}

/* Progress bar track */
div[data-testid="stProgressBar"] > div {{
    background-color: {bg3} !important;
}}

/* Sidebar caption/text */
.stApp [data-testid="stSidebar"] .stMarkdown {{
    color: {text} !important;
}}

/* Multiselect tags */
div[data-baseweb="tag"] {{
    background-color: {bg3} !important;
    color: {text} !important;
}}

/* Slider */
div[data-testid="stSlider"] label {{
    color: {text} !important;
}}

/* Column / container inner text */
.stMarkdown p, .stMarkdown li {{
    color: {text};
}}
.stMarkdown h1, .stMarkdown h2, .stMarkdown h3, .stMarkdown h4 {{
    color: {text};
}}
.stCaption, .stMarkdown .stCaption {{
    color: {text3} !important;
}}

/* Code blocks */
code {{
    background-color: {bg3} !important;
    color: {accent} !important;
    border: 1px solid {border} !important;
    border-radius: 4px;
    padding: 1px 4px;
}}

/* Dropdown menu items */
div[data-baseweb="popover"] {{
    background-color: {bg2} !important;
    border: 1px solid {border} !important;
}}
div[data-baseweb="popover"] li {{
    color: {text} !important;
}}
div[data-baseweb="popover"] li:hover {{
    background-color: {bg3} !important;
}}

/* Welcome feature cards */
div[data-testid="stColumn"] .pc {{
    background:{card_bg} !important;
    color:{text} !important;
}}

</style>""".format(
    bg=th["bg"], bg2=th["bg2"], bg3=th["bg3"], border=th["border"],
    text=th["text"], text2=th["text2"], text3=th["text3"],
    accent=th["accent"], accent2=th["accent2"],
    guide_bg=th["guide_bg"], guide_border=th["guide_border"],
    guide_text=th["guide_text"], guide_title=th["guide_title"],
    card_bg=th["card_bg"], card_border=th["card_border"],
    error_bg=th["error_bg"]
)
footer = '<div class="ft">' + t("dev") + ' <span>Hack14</span></div>'
st.markdown(css + footer, unsafe_allow_html=True)

# ==============================================================================
# FUNCIONES CORE
# ==============================================================================
FERR = ["#DIV/0!","#N/A","#VALUE!","#REF!","#NAME?","#NULL!","#NUM!","#ERROR!"]

def detect_enc(raw):
    r = chardet.detect(raw[:10000])
    return r.get("encoding","utf-8"), r.get("confidence",0)

def quitar_tildes(txt):
    if not isinstance(txt, str): return txt
    return "".join(c for c in unicodedata.normalize("NFKD", txt) if not unicodedata.combining(c))

def quitar_vinetas(txt):
    if not isinstance(txt, str): return txt
    txt = re.sub(r"^\s*\d+[.)]\s*", "", txt)
    txt = re.sub(r"^\s*[-\u2022\u25cf\u25aa\u25b8\u25ba]\s*", "", txt)
    return txt.strip()

def fix_coordinate_value(x, coord_type):
    """
    Intenta corregir un valor de coordenada que está fuera de rango.
    coord_type: 'lat' (rango -90 a 90) o 'lon' (rango -180 a 180).
    """
    if pd.isna(x):
        return np.nan
    try:
        num = float(x)
    except (ValueError, TypeError):
        return np.nan

    # Definir rango
    if coord_type == 'lat':
        min_val, max_val = -90, 90
    else:  # lon
        min_val, max_val = -180, 180

    # Si ya está dentro, devolver el número
    if min_val <= num <= max_val:
        return num

    # Intentar escalar dividiendo por potencias de 10
    # para valores muy grandes (ej: 98524874 -> 9.8524874)
    for k in range(1, 8):  # hasta 10^7
        divisor = 10**k
        candidate = num / divisor
        if min_val <= candidate <= max_val:
            return candidate

    # Si no se pudo corregir, devolver NaN
    return np.nan

def limpiar_col(df, col, ops):
    s = df[col].copy()
    done = []
    for op in ops:
        if op == "trim" and s.dtype == object:
            s = s.astype(str).str.strip().str.replace(r"\s{2,}", " ", regex=True)
            done.append(t("op_trim"))
        elif op == "lb" and s.dtype == object:
            s = s.astype(str).str.replace(r"[\r\n]+", " ", regex=True).str.strip()
            done.append(t("op_lb"))
        elif op == "upper" and s.dtype == object:
            s = s.astype(str).str.upper()
            done.append(t("op_upper"))
        elif op == "lower" and s.dtype == object:
            s = s.astype(str).str.lower()
            done.append(t("op_lower"))
        elif op == "title" and s.dtype == object:
            s = s.astype(str).str.title()
            done.append(t("op_title"))
        elif op == "accent" and s.dtype == object:
            s = s.apply(quitar_tildes)
            done.append(t("op_accent"))
        elif op == "quotes" and s.dtype == object:
            s = s.astype(str).str.replace(r"""['"\u2018\u2019\u201c\u201d\u00ab\u00bb]""", "", regex=True)
            done.append(t("op_quotes"))
        elif op == "special" and s.dtype == object:
            s = s.astype(str).str.replace(r"[^\w\s.,;:@#$%&()\-+=/?!]", "", regex=True)
            done.append(t("op_special"))
        elif op == "bullets" and s.dtype == object:
            s = s.apply(quitar_vinetas)
            done.append(t("op_bullets"))
        elif op == "formula" and s.dtype == object:
            for fe in FERR:
                s = s.replace(fe, "")
                s = s.replace(fe.lower(), "")
            done.append(t("op_form"))
        elif op == "to_num":
            original_count = s.notna().sum()
            s = pd.to_numeric(s.astype(str).str.replace(",", "").str.strip(), errors="coerce")
            lost = original_count - s.notna().sum()
            done.append(t("op_numeric") + " (-{})".format(lost) if lost > 0 else t("op_numeric"))
        elif op == "to_date":
            original_count = s.notna().sum()
            s = pd.to_datetime(s, errors="coerce", dayfirst=True)
            lost = original_count - s.notna().sum()
            done.append(t("op_date") + " (-{})".format(lost) if lost > 0 else t("op_date"))
        elif op == "fix_lat":
            # Convertir a numérico primero
            s = pd.to_numeric(s, errors="coerce")
            # Aplicar corrección para latitud
            s = s.apply(lambda x: fix_coordinate_value(x, 'lat'))
            done.append(t("op_fix_coords") + " (Latitud)")
        elif op == "fix_lon":
            s = pd.to_numeric(s, errors="coerce")
            s = s.apply(lambda x: fix_coordinate_value(x, 'lon'))
            done.append(t("op_fix_coords") + " (Longitud)")
    df[col] = s
    return df, done

def preview_operation(series, ops):
    """Muestra vista previa de como quedarian los datos."""
    temp = series.head(5).copy()
    temp_df = pd.DataFrame({"col": temp})
    temp_df, _ = limpiar_col(temp_df, "col", ops)
    return temp_df["col"]

def run_diag(df):
    diag = []
    cols = list(df.columns)
    n = len(df)
    for col in cols:
        if df[col].dtype != object: continue
        m = df[col].astype(str).str.contains(r"  +", regex=True, na=False)
        c = m.sum()
        if c > 0:
            ej = [str(x)[:60] for x in df.loc[m, col].head(3)]
            diag.append({"i":"🔤","s":"w","t":"Espacios excesivos: '{}'".format(col),
                "d":"**{} celdas** ({}%) con espacios dobles.".format(c, c*100//max(n,1)),
                "e":ej,"col":col,"n":c})
    for col in cols:
        if df[col].dtype != object: continue
        m = df[col].astype(str).str.contains(r"[\r\n]", regex=True, na=False)
        c = m.sum()
        if c > 0:
            ej = [str(x)[:60].replace("\n"," [↵] ") for x in df.loc[m, col].head(3)]
            diag.append({"i":"↵","s":"c","t":"Saltos de línea: '{}'".format(col),
                "d":"**{} celdas** con Enter. Rompe CSV y desalinea.".format(c),
                "e":ej,"col":col,"n":c})
    for col in cols:
        for fe in FERR:
            m = df[col].astype(str).str.strip().str.upper() == fe
            c = m.sum()
            if c > 0:
                diag.append({"i":"⚠️","s":"c","t":"Fórmula '{}': '{}'".format(fe, col),
                    "d":"**{} celdas** con error Excel **{}**.".format(c, fe),
                    "e":[fe],"col":col,"n":c})
    for col in cols:
        vals = df[col].dropna().astype(str).str.strip()
        vals = vals[vals != ""]
        if len(vals) < 5: continue
        is_num = vals.str.match(r"^-?\d+\.?\d*$", na=False)
        is_txt = vals.str.match(r"^[a-zA-ZáéíóúñÁÉÍÓÚÑ]", na=False)
        hn = is_num.sum()
        ht = is_txt.sum()
        if hn > 0 and ht > 0:
            diag.append({"i":"🔢","s":"w","t":"Tipos mezclados: '{}'".format(col),
                "d":"**{} numéricos** y **{} texto** mezclados.".format(hn, ht),
                "e":[],"col":col,"n":hn+ht})
    dc = df.duplicated().sum()
    if dc > 0:
        diag.append({"i":"📋","s":"i","t":"{} filas duplicadas".format(dc),
            "d":"**{} filas** son copias exactas.".format(dc),
            "e":[],"col":"-","n":dc})
    for col in cols:
        nl = df[col].isna().sum()
        if df[col].dtype == object:
            nl += (df[col].astype(str).str.strip() == "").sum()
        p = nl * 100 // max(n, 1)
        if nl > 0:
            sv = "c" if p > 50 else "w" if p > 10 else "i"
            diag.append({"i":"⬜","s":sv,"t":"Vacíos: '{}' ({}%)".format(col, p),
                "d":"**{} vacíos** de {} ({}%).".format(nl, n, p),
                "e":[],"col":col,"n":nl})
    for col in cols:
        if df[col].dtype != object: continue
        m = df[col].astype(str).str.contains(r"[áéíóúñÁÉÍÓÚÑ]", regex=True, na=False)
        c = m.sum()
        if c > 0:
            diag.append({"i":"🔡","s":"i","t":"Tildes: '{}'".format(col),
                "d":"**{} celdas** con acentos.".format(c),
                "e":[str(x)[:50] for x in df.loc[m, col].head(3)],"col":col,"n":c})

    # Deteccion de coordenadas
    coord_names_lat = ["latitud","latitude","lat","coordenada_y","cy","coord_y","y"]
    coord_names_lon = ["longitud","longitude","lon","lng","coordenada_x","cx","coord_x","x"]
    cols_lower = {col: col.lower().strip().replace(" ","_") for col in cols}

    for col in cols:
        cl = cols_lower[col]
        is_lat = any(cn in cl for cn in coord_names_lat)
        is_lon = any(cn in cl for cn in coord_names_lon)

        if is_lat or is_lon:
            nums = pd.to_numeric(df[col], errors="coerce")
            valid = nums.dropna()
            if len(valid) == 0:
                continue

            if is_lat:
                out_range = valid[(valid < -90) | (valid > 90)]
                zeros = valid[valid == 0]
                label = "Latitud"
                rng = "-90 a 90"
            else:
                out_range = valid[(valid < -180) | (valid > 180)]
                zeros = valid[valid == 0]
                label = "Longitud"
                rng = "-180 a 180"

            if len(out_range) > 0:
                ej = [str(round(x, 6)) for x in out_range.head(3).tolist()]
                diag.append({
                    "i": "📍", "s": "c",
                    "t": "{} fuera de rango: '{}'".format(label, col),
                    "d": "**{} valores** fuera del rango válido ({}). Estos no son coordenadas válidas.".format(len(out_range), rng),
                    "e": ej, "col": col, "n": len(out_range)
                })

            if len(zeros) > 0:
                diag.append({
                    "i": "📍", "s": "w",
                    "t": "{} en cero: '{}'".format(label, col),
                    "d": "**{} valores** son exactamente 0. Coordenadas en 0,0 suelen indicar datos faltantes o errores de GPS.".format(len(zeros)),
                    "e": ["0.0"], "col": col, "n": len(zeros)
                })

            # Detectar coordenadas con pocos decimales (baja precision)
            str_vals = df[col].dropna().astype(str)
            low_precision = str_vals[str_vals.str.match(r"^-?\d+\.?\d{0,2}$", na=False)]
            if len(low_precision) > len(valid) * 0.5 and len(valid) > 10:
                diag.append({
                    "i": "📍", "s": "i",
                    "t": "{} baja precisión: '{}'".format(label, col),
                    "d": "**{} valores** tienen 2 o menos decimales. Coordenadas precisas necesitan al menos 4-6 decimales.".format(len(low_precision)),
                    "e": [str(x)[:20] for x in low_precision.head(3).tolist()],
                    "col": col, "n": len(low_precision)
                })

    order = {"c":0,"w":1,"i":2}
    diag.sort(key=lambda x: order.get(x["s"], 3))
    return diag

def a_excel(df):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as w:
        df.to_excel(w, index=False, sheet_name="Datos")
        wb = w.book
        ws = w.sheets["Datos"]
        fmt = wb.add_format({"bold":True,"bg_color":"#1e293b","font_color":"#fff","border":1})
        for i, c in enumerate(df.columns):
            ws.write(0, i, c, fmt)
            ml = max(df[c].astype(str).map(len).max(), len(str(c))) + 2
            ws.set_column(i, i, min(ml, 50))
    return out.getvalue()

def diag_excel(diag):
    rows = [{"Severidad":d["s"],"Título":d["t"],"Descripción":d["d"].replace("**",""),
             "Columna":d.get("col",""),"Cantidad":d.get("n",0)} for d in diag]
    return a_excel(pd.DataFrame(rows))

def detect_outliers_iqr(series):
    """Detecta outliers usando IQR."""
    q1 = series.quantile(0.25)
    q3 = series.quantile(0.75)
    iqr = q3 - q1
    lower = q1 - 1.5 * iqr
    upper = q3 + 1.5 * iqr
    return series[(series < lower) | (series > upper)]

# ==============================================================================
# HEADER
# ==============================================================================
st.markdown('<div class="mh"><h1>' + t("title") + '</h1><p>' + t("subtitle") + '</p></div>', unsafe_allow_html=True)

# ==============================================================================
# SIDEBAR
# ==============================================================================
with st.sidebar:
    idioma = st.selectbox(t("lang"), ["Español","English"], index=0 if st.session_state.lang=="es" else 1)
    nl = "es" if idioma == "Español" else "en"
    if nl != st.session_state.lang:
        st.session_state.lang = nl
        st.rerun()

    # Selector de tema
    th_current = get_theme()
    theme_names = {k: v["name_es"] if st.session_state.lang == "es" else v["name_en"] for k, v in THEMES.items()}
    theme_keys = list(THEMES.keys())
    theme_labels = [theme_names[k] for k in theme_keys]
    current_idx = theme_keys.index(st.session_state.theme) if st.session_state.theme in theme_keys else 0

    lbl_theme = "🎨 Tema" if st.session_state.lang == "es" else "🎨 Theme"
    selected_theme = st.selectbox(lbl_theme, theme_labels, index=current_idx, key="theme_select")
    new_theme = theme_keys[theme_labels.index(selected_theme)]
    if new_theme != st.session_state.theme:
        st.session_state.theme = new_theme
        st.rerun()

    st.markdown("---")
    st.markdown("## " + t("load"))

    # Selector de separador manual
    sep_options = [t("auto"), "Coma (,)", "Punto y coma (;)", "Tabulador (\\t)", "Barra (|)"]
    sep_choice = st.selectbox(t("select_separator"), sep_options, key="sep_choice")
    sep_map = {sep_options[0]: None, sep_options[1]: ",", sep_options[2]: ";", sep_options[3]: "\t", sep_options[4]: "|"}
    manual_sep = sep_map.get(sep_choice)

    archivo = st.file_uploader(t("load_label"), type=["xlsx","xls","csv","txt","json","parquet"], help=t("load_help"))
    if archivo and (st.session_state.file_name != archivo.name or st.session_state.df is None):
        st.session_state.logs = []
        st.session_state.diagnostics = None
        st.session_state.history_stack = []
        st.session_state.redo_stack = []
        ext = archivo.name.rsplit(".", 1)[-1].lower()
        log("Cargando: " + archivo.name)
        try:
            if ext in ("csv", "txt"):
                raw = archivo.read()
                enc, conf = detect_enc(raw)
                log("Encoding: {} ({:.0%})".format(enc, conf))
                if conf < 0.6:
                    log(t("warn_low_encoding").format(conf), "warning")
                try:
                    txt_content = raw.decode(enc)
                except Exception:
                    txt_content = raw.decode("utf-8", errors="replace")
                    log("Fallback UTF-8", "warning")
                if manual_sep:
                    sep = manual_sep
                else:
                    dl = {",":0, ";":0, "\t":0, "|":0}
                    for ln in txt_content[:8000].split("\n")[:20]:
                        for d in dl:
                            dl[d] += ln.count(d)
                    sep = max(dl, key=dl.get) if max(dl.values()) > 0 else ","
                log("Separador: " + repr(sep))
                df = pd.read_csv(io.StringIO(txt_content), sep=sep, engine="python", on_bad_lines="skip")
            elif ext == "xlsx":
                df = pd.read_excel(archivo, engine="openpyxl")
            elif ext == "xls":
                df = pd.read_excel(archivo, engine="xlrd")
            elif ext == "json":
                df = pd.read_json(archivo)
            elif ext == "parquet":
                df = pd.read_parquet(archivo)
            else:
                df = None
            if df is not None:
                df.columns = [str(c).strip() for c in df.columns]
                st.session_state.df = df
                st.session_state.df_original = df.copy()
                st.session_state.file_name = archivo.name
                log("{} {} x {} {}".format(len(df), t("rows"), len(df.columns), t("cols")), "success")
                if len(df) > SAMPLE_THRESHOLD:
                    log(t("sampling").format(len(df), SAMPLE_SIZE), "warning")
                push_undo("Carga")
        except Exception as e:
            log(str(e), "error")

    if st.session_state.df is not None:
        st.markdown("---")
        u1, u2 = st.columns(2)
        with u1:
            if st.button(t("btn_undo"), disabled=len(st.session_state.history_stack) <= 1, use_container_width=True):
                undo()
                st.rerun()
        with u2:
            if st.button(t("btn_redo"), disabled=len(st.session_state.redo_stack) == 0, use_container_width=True):
                redo()
                st.rerun()
        st.caption("↩️ {}/{}".format(len(st.session_state.history_stack)-1, MAX_UNDO))
        # Indicador de cambios
        changes = len(st.session_state.history_stack) - 1
        if changes > 0:
            lbl_changes = "📝 {} cambios realizados".format(changes) if st.session_state.lang == "es" else "📝 {} changes made".format(changes)
            st.markdown("<span style='font-size:11px;color:#22c55e'>{}</span>".format(lbl_changes), unsafe_allow_html=True)
        else:
            lbl_no_changes = "Sin cambios" if st.session_state.lang == "es" else "No changes"
            st.caption(lbl_no_changes)

    st.markdown("---")
    st.markdown("### " + t("log"))
    with st.container(height=160):
        if st.session_state.logs:
            for lg in reversed(st.session_state.logs[-30:]):
                cl = {"error":"red","success":"green","warning":"orange","info":"gray"}
                st.markdown("<span style='color:{};font-size:11px'>`{}` {} {}</span>".format(
                    cl.get(lg["type"],"gray"), lg["time"], lg["icon"], lg["msg"]), unsafe_allow_html=True)
        else:
            st.caption(t("log_empty"))

# ==============================================================================
# PRINCIPAL
# ==============================================================================
if st.session_state.df is None:
    st.info(t("no_file"))
    # Pantalla de bienvenida con features
    st.markdown("---")
    f1, f2, f3, f4, f5 = st.columns(5)
    features_es = [
        ("📊", "Explorar", "Filtra con múltiples criterios"),
        ("🔍", "Diagnosticar", "Detecta errores automáticamente"),
        ("🧹", "Limpiar", "14+ operaciones de limpieza"),
        ("🔀", "Cruzar", "Une archivos por columna clave"),
        ("📤", "Exportar", "Excel, CSV y reportes"),
    ]
    features_en = [
        ("📊", "Explore", "Filter with multiple criteria"),
        ("🔍", "Diagnose", "Auto-detect errors"),
        ("🧹", "Clean", "14+ cleaning operations"),
        ("🔀", "Join", "Merge files by key column"),
        ("📤", "Export", "Excel, CSV and reports"),
    ]
    features = features_es if st.session_state.lang == "es" else features_en
    for col, (icon, title, desc) in zip([f1,f2,f3,f4,f5], features):
        col.markdown(
            '<div class="pc"><div class="n">{}</div>'
            '<div style="font-weight:700;margin:6px 0 2px;color:{};">{}</div>'
            '<div class="l">{}</div></div>'.format(icon, th["text"], title, desc),
            unsafe_allow_html=True
        )
else:
    df = st.session_state.df

    # Resumen rapido del archivo cargado
    qr1, qr2, qr3, qr4, qr5, qr6 = st.columns(6)
    qr1.metric("📄 " + ("Archivo" if st.session_state.lang == "es" else "File"), st.session_state.file_name[:20])
    qr2.metric(t("rows"), "{:,}".format(len(df)))
    qr3.metric(t("cols"), len(df.columns))
    lbl_empty_q = "Vacíos" if st.session_state.lang == "es" else "Empty"
    pct_empty = round(df.isna().sum().sum() / max(len(df) * len(df.columns), 1) * 100, 1)
    qr4.metric(lbl_empty_q, "{}%".format(pct_empty))
    lbl_dups_q = "Duplicados" if st.session_state.lang == "es" else "Duplicates"
    qr5.metric(lbl_dups_q, "{:,}".format(int(df.duplicated().sum())))
    lbl_types_q = "Tipos texto" if st.session_state.lang == "es" else "Text cols"
    qr6.metric(lbl_types_q, len(df.select_dtypes(include="object").columns))

    tabs = st.tabs([t("tab_explore"),t("tab_stats"),t("tab_profile"),t("tab_diag"),
                     t("tab_clean"),t("tab_dup"),t("tab_struct"),t("tab_rules"),t("tab_join"),t("tab_export")])

    # ===================== EXPLORAR =====================
    with tabs[0]:
        st.markdown("### " + t("tab_explore"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("explore_guide") + '</div>', unsafe_allow_html=True)
        st.markdown("`{} {} x {} {}`".format(len(df), t("rows"), len(df.columns), t("cols")))

        # Busqueda global
        lbl_global = "🔍 Búsqueda global (busca en todas las columnas):" if st.session_state.lang == "es" else "🔍 Global search (search all columns):"
        global_search = st.text_input(lbl_global, key="global_search", placeholder="Escribe para buscar en todo el archivo..." if st.session_state.lang == "es" else "Type to search entire file...")

        if "num_filters" not in st.session_state:
            st.session_state.num_filters = 1
        b1, b2, b3, b4 = st.columns([1,1,1,3])
        with b1:
            if st.button("➕", key="af", help="Agregar filtro" if st.session_state.lang=="es" else "Add filter"):
                st.session_state.num_filters = min(st.session_state.num_filters + 1, 10)
                st.rerun()
        with b2:
            if st.button("➖", key="rf", help="Quitar filtro" if st.session_state.lang=="es" else "Remove filter"):
                st.session_state.num_filters = max(1, st.session_state.num_filters - 1)
                st.rerun()
        with b3:
            lbl_reset = "🗑️ Limpiar" if st.session_state.lang == "es" else "🗑️ Clear"
            if st.button(lbl_reset, key="reset_filters", help="Elimina todos los filtros y vuelve a empezar" if st.session_state.lang=="es" else "Clear all filters and start over"):
                st.session_state.num_filters = 1
                st.rerun()
        with b4:
            st.markdown("**{}: {}**".format(t("active_filters"), st.session_state.num_filters))

        dff = df.copy()
        af = 0

        # Aplicar busqueda global primero
        if global_search:
            mask = pd.Series([False] * len(dff), index=dff.index)
            for col in dff.columns:
                mask = mask | dff[col].astype(str).str.contains(global_search, case=False, na=False)
            dff = dff[mask]
            af += 1

        for fi in range(st.session_state.num_filters):
            lbl = "Filtro" if st.session_state.lang == "es" else "Filter"
            with st.expander("🔎 {} {}".format(lbl, fi+1), expanded=(fi==0)):
                fc = st.selectbox(t("filter_no"), [t("filter_no")] + df.columns.tolist(), key="fc{}".format(fi))
                if fc != t("filter_no"):
                    col_dtype = dff[fc].dtype if fc in dff.columns else object
                    # Filtro numerico
                    if pd.api.types.is_numeric_dtype(col_dtype):
                        mode = st.radio("Modo:", [t("range"), t("contains")], key="fm{}".format(fi), horizontal=True)
                        if mode == t("range"):
                            vmin = float(dff[fc].min()) if dff[fc].notna().any() else 0.0
                            vmax = float(dff[fc].max()) if dff[fc].notna().any() else 100.0
                            if vmin >= vmax:
                                vmax = vmin + 1.0
                            rng = st.slider("Rango:", vmin, vmax, (vmin, vmax), key="rng{}".format(fi))
                            dff = dff[(dff[fc] >= rng[0]) & (dff[fc] <= rng[1])]
                            af += 1
                        else:
                            ts = st.text_input("", key="ts{}".format(fi), placeholder="...")
                            if ts:
                                dff = dff[dff[fc].astype(str).str.contains(ts, case=False, na=False)]
                                af += 1
                    # Filtro fecha
                    elif pd.api.types.is_datetime64_any_dtype(col_dtype):
                        dmin = dff[fc].min()
                        dmax = dff[fc].max()
                        if pd.notna(dmin) and pd.notna(dmax):
                            dr = st.date_input(t("date_range"), value=(dmin, dmax), key="dr{}".format(fi))
                            if len(dr) == 2:
                                dff = dff[(dff[fc] >= pd.Timestamp(dr[0])) & (dff[fc] <= pd.Timestamp(dr[1]))]
                                af += 1
                    else:
                        uv = dff[fc].dropna().unique()
                        if len(uv) <= 100:
                            sv = st.multiselect("", sorted([str(v) for v in uv]), key="sv{}".format(fi))
                            if sv:
                                dff = dff[dff[fc].astype(str).isin(sv)]
                                af += 1
                        else:
                            sm1, sm2 = st.columns([1,2])
                            with sm1:
                                md = st.selectbox("", [t("contains"),t("exact"),t("starts"),t("ends")], key="sm{}".format(fi))
                            with sm2:
                                ts = st.text_input("", key="ts{}".format(fi), placeholder="...")
                            if ts:
                                if md == t("contains"): dff = dff[dff[fc].astype(str).str.contains(ts, case=False, na=False)]
                                elif md == t("exact"): dff = dff[dff[fc].astype(str).str.lower() == ts.lower()]
                                elif md == t("starts"): dff = dff[dff[fc].astype(str).str.lower().str.startswith(ts.lower(), na=False)]
                                elif md == t("ends"): dff = dff[dff[fc].astype(str).str.lower().str.endswith(ts.lower(), na=False)]
                                af += 1

        if af > 0:
            st.success("📊 **{}: {} {} {} {} ({} {})**".format(t("results"), len(dff), t("rows"), t("of"), len(df), af, t("active_filters")))
        else:
            st.info("📊 **{}: {} {}**".format(t("showing_all"), len(df), t("rows")))

        display_df = dff.head(500) if len(dff) <= SAMPLE_THRESHOLD else dff.sample(min(SAMPLE_SIZE, len(dff)))
        st.dataframe(display_df, use_container_width=True, height=420)
        if af > 0:
            st.download_button(t("dl_filtered"),
                data=dff.to_csv(index=False).encode("utf-8-sig"),
                file_name="filtrado.csv", mime="text/csv")

    # ===================== ESTADISTICAS =====================
    with tabs[1]:
        st.markdown("### " + t("tab_stats"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("stats_guide") + '</div>', unsafe_allow_html=True)
        c1,c2,c3,c4 = st.columns(4)
        c1.metric(t("rows"), "{:,}".format(len(df)))
        c2.metric(t("cols"), len(df.columns))
        lbl_empty = "Vacíos" if st.session_state.lang == "es" else "Empty"
        lbl_dups = "Duplicados" if st.session_state.lang == "es" else "Duplicates"
        c3.metric(lbl_empty, "{:,}".format(int(df.isna().sum().sum())))
        c4.metric(lbl_dups, "{:,}".format(int(df.duplicated().sum())))
        st.markdown("---")

        rs = pd.DataFrame({
            "Columna":df.columns, "Tipo":df.dtypes.astype(str).values,
            "Con valor":df.notna().sum().values, "Vacíos":df.isna().sum().values,
            "% Completo":(df.notna().sum()/len(df)*100).round(1).values,
            "Únicos":df.nunique().values
        })
        st.dataframe(rs, use_container_width=True, hide_index=True)

        nc = df.select_dtypes(include=["number"]).columns.tolist()
        if nc:
            st.markdown("---")
            lbl_desc = ["Cantidad","Promedio","Desv.Estándar","Mínimo","P25","Mediana","P75","Máximo"] if st.session_state.lang=="es" else ["Count","Mean","Std","Min","P25","Median","P75","Max"]
            desc = df[nc].describe().round(2)
            desc.index = lbl_desc
            st.dataframe(desc, use_container_width=True)

            gc = st.selectbox("📊 " + ("Columna numérica" if st.session_state.lang=="es" else "Numeric column"), nc, key="gnc")
            if gc:
                g1, g2 = st.columns(2)
                hd = df[gc].dropna()
                with g1: st.bar_chart(hd.value_counts().sort_index().head(50))
                with g2: st.line_chart(hd.reset_index(drop=True))

            # Correlacion
            if len(nc) >= 2:
                st.markdown("#### " + t("correlation"))
                corr = df[nc].corr().round(2)
                st.dataframe(corr, use_container_width=True)

        tc = df.select_dtypes(include=["object"]).columns.tolist()
        if tc:
            st.markdown("---")
            gtc = st.selectbox("📝 " + ("Columna texto" if st.session_state.lang=="es" else "Text column"), tc, key="gtc")
            if gtc:
                st.bar_chart(df[gtc].value_counts().head(20))

    # ===================== PERFILADO =====================
    with tabs[2]:
        st.markdown("### " + t("tab_profile"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("profile_guide") + '</div>', unsafe_allow_html=True)
        pcol = st.selectbox("🔬", df.columns.tolist(), key="pcol", label_visibility="collapsed")
        if pcol:
            serie = df[pcol]
            total = len(serie)
            nulos = serie.isna().sum()
            pct = round((total - nulos) / max(total,1) * 100, 1)
            unicos = serie.nunique()

            if pd.api.types.is_numeric_dtype(serie): tipo = "Numérico" if st.session_state.lang=="es" else "Numeric"
            elif pd.api.types.is_datetime64_any_dtype(serie): tipo = "Fecha" if st.session_state.lang=="es" else "Date"
            else: tipo = "Texto" if st.session_state.lang=="es" else "Text"

            p1,p2,p3,p4 = st.columns(4)
            for col_m, val, lbl in [(p1,tipo,"Tipo"),(p2,unicos,"Únicos"),(p3,nulos,"Vacíos"),(p4,"{}%".format(pct),"Completo")]:
                col_m.markdown('<div class="pc"><div class="n">{}</div><div class="l">{}</div></div>'.format(val, lbl), unsafe_allow_html=True)

            if pd.api.types.is_numeric_dtype(serie):
                m1,m2,m3 = st.columns(3)
                m1.metric("Mín" if st.session_state.lang=="es" else "Min", "{:,.2f}".format(serie.min()) if pd.notna(serie.min()) else "-")
                m2.metric("Máx" if st.session_state.lang=="es" else "Max", "{:,.2f}".format(serie.max()) if pd.notna(serie.max()) else "-")
                m3.metric("Promedio" if st.session_state.lang=="es" else "Mean", "{:,.2f}".format(serie.mean()) if pd.notna(serie.mean()) else "-")

                # Outliers
                outliers = detect_outliers_iqr(serie.dropna())
                if len(outliers) > 0:
                    st.warning("🔴 **{}: {} valores**".format(t("outliers"), len(outliers)))
                    st.dataframe(outliers.head(20).reset_index(drop=True), use_container_width=True)

            nota = st.session_state.col_notes.get(pcol, "")
            if nota:
                st.info("📝 **Nota:** " + nota)

            st.markdown("#### Top 10")
            st.bar_chart(serie.value_counts().head(10))

            if pd.api.types.is_numeric_dtype(serie):
                st.line_chart(serie.dropna().reset_index(drop=True))

    # ===================== DIAGNOSTICO =====================
    with tabs[3]:
        st.markdown("### " + t("tab_diag"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("diag_guide") + '</div>', unsafe_allow_html=True)
        diag_btn1, diag_btn2 = st.columns([1,1])
        with diag_btn1:
            run_diag_btn = st.button(t("btn_diag"), type="primary", key="rd")
        with diag_btn2:
            lbl_clear_diag = "🗑️ Limpiar diagnóstico" if st.session_state.lang == "es" else "🗑️ Clear diagnostics"
            if st.button(lbl_clear_diag, key="clear_diag"):
                st.session_state.diagnostics = None
                st.rerun()
        if run_diag_btn:
            prog = st.progress(0, text="Analizando..." if st.session_state.lang=="es" else "Analyzing...")
            st.session_state.diagnostics = run_diag(df)
            prog.progress(100)
            log("{} problemas".format(len(st.session_state.diagnostics)), "success")
        if st.session_state.diagnostics is not None:
            dg = st.session_state.diagnostics
            cr = sum(1 for d in dg if d["s"]=="c")
            wa = sum(1 for d in dg if d["s"]=="w")
            inf = sum(1 for d in dg if d["s"]=="i")
            cal = max(0, 100-(cr*10+wa*3+inf))

            c1,c2,c3,c4,c5 = st.columns(5)
            c1.metric(t("quality"), "{}%".format(cal))
            c2.metric(t("total_issues"), len(dg))
            c3.metric(t("critical"), cr)
            c4.metric(t("warning_l"), wa)
            c5.metric(t("info_l"), inf)

            if cr > 0: st.progress(cr/max(len(dg),1), text="🔴 {} ({})".format(t("critical"), cr))
            if wa > 0: st.progress(wa/max(len(dg),1), text="🟡 {} ({})".format(t("warning_l"), wa))
            if inf > 0: st.progress(inf/max(len(dg),1), text="🔵 {} ({})".format(t("info_l"), inf))
            st.markdown("---")

            if not dg:
                st.success("🎉 " + ("Sin problemas" if st.session_state.lang=="es" else "No issues"))
            else:
                sc = {"c":"#ef4444","w":"#eab308","i":"#3b82f6"}
                sl = {"c":t("sev_c"),"w":t("sev_w"),"i":t("sev_i")}

                # Filtro de severidad
                lbl_filter_sev = "Filtrar por severidad:" if st.session_state.lang == "es" else "Filter by severity:"
                sev_options = []
                sev_labels = {}
                if cr > 0:
                    sev_options.append("c")
                    sev_labels["c"] = t("sev_c") + " ({})".format(cr)
                if wa > 0:
                    sev_options.append("w")
                    sev_labels["w"] = t("sev_w") + " ({})".format(wa)
                if inf > 0:
                    sev_options.append("i")
                    sev_labels["i"] = t("sev_i") + " ({})".format(inf)

                selected_sev = st.multiselect(
                    lbl_filter_sev,
                    sev_options,
                    default=sev_options,
                    format_func=lambda x: sev_labels.get(x, x),
                    key="diag_sev_filter"
                )

                filtered_dg = [d for d in dg if d["s"] in selected_sev]
                st.markdown("**{}: {} / {}**".format(
                    "Mostrando" if st.session_state.lang == "es" else "Showing",
                    len(filtered_dg), len(dg)
                ))

                # Vista: Tarjetas o Tabla
                lbl_view = "Vista:" if st.session_state.lang == "es" else "View:"
                lbl_cards = "📋 Tarjetas" if st.session_state.lang == "es" else "📋 Cards"
                lbl_table = "📊 Tabla" if st.session_state.lang == "es" else "📊 Table"
                view_mode = st.radio(lbl_view, [lbl_cards, lbl_table], key="diag_view", horizontal=True)

                if view_mode == lbl_table:
                    # Vista tabla
                    sev_display = {"c": "🔴 Crítico" if st.session_state.lang == "es" else "🔴 Critical",
                                   "w": "🟡 Advertencia" if st.session_state.lang == "es" else "🟡 Warning",
                                   "i": "🔵 Informativo" if st.session_state.lang == "es" else "🔵 Info"}
                    table_data = []
                    for d in filtered_dg:
                        table_data.append({
                            "Severidad" if st.session_state.lang == "es" else "Severity": sev_display.get(d["s"], d["s"]),
                            "Problema" if st.session_state.lang == "es" else "Issue": d["t"],
                            "Descripción" if st.session_state.lang == "es" else "Description": d["d"].replace("**", ""),
                            "Columna" if st.session_state.lang == "es" else "Column": d.get("col", ""),
                            "Cantidad" if st.session_state.lang == "es" else "Count": d.get("n", 0),
                        })
                    df_diag_table = pd.DataFrame(table_data)
                    st.dataframe(df_diag_table, use_container_width=True, height=400, hide_index=True)

                    # Descargar tabla
                    dl1, dl2 = st.columns(2)
                    with dl1:
                        lbl_dl_xlsx = "📥 Descargar reporte Excel" if st.session_state.lang == "es" else "📥 Download Excel report"
                        st.download_button(lbl_dl_xlsx, data=a_excel(df_diag_table),
                            file_name="diagnostico_reporte.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True)
                    with dl2:
                        lbl_dl_csv = "📥 Descargar reporte CSV" if st.session_state.lang == "es" else "📥 Download CSV report"
                        st.download_button(lbl_dl_csv, data=df_diag_table.to_csv(index=False).encode("utf-8-sig"),
                            file_name="diagnostico_reporte.csv", mime="text/csv",
                            use_container_width=True)

                else:
                    # Vista tarjetas
                    for d in filtered_dg:
                        co = sc[d["s"]]
                        st.markdown('<div class="ec" style="border-left-color:{}"><div style="display:flex;justify-content:space-between"><b>{} {}</b><span style="color:{};font-size:11px;font-weight:700">{}</span></div><p style="margin:4px 0 0;font-size:12px;color:{}">{}</p></div>'.format(
                            co, d["i"], d["t"], co, sl[d["s"]], th["text2"], d["d"]), unsafe_allow_html=True)
                        if d.get("e") and len(d["e"]) > 0:
                            with st.expander("📌 Ejemplos"):
                                for e in d["e"]:
                                    try:
                                        st.code(str(e), language=None)
                                    except Exception:
                                        st.text(str(e))

                    # Descargar
                    st.markdown("---")
                    st.download_button(t("dl_diag"),
                        data=diag_excel(filtered_dg), file_name="diagnostico.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # ===================== LIMPIEZA =====================
    with tabs[4]:
        st.markdown("### " + t("tab_clean"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("clean_guide") + '</div>', unsafe_allow_html=True)

        # MASIVA
        st.markdown(t("all_table"))
        lbl_clean_reset = "🗑️ Desmarcar todo" if st.session_state.lang == "es" else "🗑️ Uncheck all"
        st.caption(lbl_clean_reset + " → " + ("recarga la página con F5 o Ctrl+R" if st.session_state.lang == "es" else "reload page with F5 or Ctrl+R"))
        mc1,mc2,mc3 = st.columns(3)
        with mc1:
            me = st.checkbox(t("op_trim"),key="me",help="Ej: '  Juan   Pérez  ' → 'Juan Pérez'")
            ms = st.checkbox(t("op_lb"),key="ms",help="Reemplaza Enter por espacio")
            mf = st.checkbox(t("op_form"),key="mf",help="Limpia #DIV/0!, #N/A, etc.")
        with mc2:
            mu = st.checkbox(t("op_upper"),key="mu",help="Ej: 'Juan' → 'JUAN'")
            ml = st.checkbox(t("op_lower"),key="ml2",help="Ej: 'JUAN' → 'juan'")
            mt = st.checkbox(t("op_title"),key="mt",help="Ej: 'juan pérez' → 'Juan Pérez'")
        with mc3:
            ma = st.checkbox(t("op_accent"),key="ma",help="Ej: 'Información' → 'Informacion'")
            mq = st.checkbox(t("op_quotes"),key="mq",help="Elimina '' y \"\"")
            msp = st.checkbox(t("op_special"),key="msp",help="Elimina §©®™ etc.")
            mv = st.checkbox(t("op_bullets"),key="mv",help="Elimina 1. 2. • - al inicio")

        if st.button(t("btn_clean_all"), type="primary", key="mbn"):
            ops = []
            if me: ops.append("trim")
            if ms: ops.append("lb")
            if mf: ops.append("formula")
            if mu: ops.append("upper")
            if ml: ops.append("lower")
            if mt: ops.append("title")
            if ma: ops.append("accent")
            if mq: ops.append("quotes")
            if msp: ops.append("special")
            if mv: ops.append("bullets")
            if ops:
                push_undo("Limpieza masiva")
                tcols = st.session_state.df.select_dtypes(include="object").columns.tolist()
                prog = st.progress(0)
                for idx, c in enumerate(tcols):
                    st.session_state.df, _ = limpiar_col(st.session_state.df, c, ops)
                    prog.progress((idx+1)/len(tcols))
                log("{} ops × {} cols".format(len(ops), len(tcols)), "success")
                st.rerun()

        st.markdown("---")

        # Imputar nulos
        st.markdown("#### " + t("impute"))
        imp_col = st.selectbox("", df.columns.tolist(), key="imp_col", label_visibility="collapsed")
        if imp_col:
            null_count = df[imp_col].isna().sum()
            if df[imp_col].dtype == object:
                null_count += (df[imp_col].astype(str).str.strip() == "").sum()
            st.caption("{}: {} vacíos".format(imp_col, null_count))
            if null_count > 0:
                ic1, ic2 = st.columns([2,1])
                with ic1:
                    if pd.api.types.is_numeric_dtype(df[imp_col]):
                        imp_type = st.selectbox("", [t("impute_mean"),t("impute_median"),t("impute_mode"),t("impute_value")], key="imp_type")
                    else:
                        imp_type = st.selectbox("", [t("impute_mode"),t("impute_value")], key="imp_type2")
                with ic2:
                    imp_val = st.text_input(t("impute_value"), key="imp_val")
                if st.button(t("impute_btn"), key="bimp"):
                    push_undo("Imputar: " + imp_col)
                    if imp_type == t("impute_mean"):
                        st.session_state.df[imp_col] = st.session_state.df[imp_col].fillna(st.session_state.df[imp_col].mean())
                    elif imp_type == t("impute_median"):
                        st.session_state.df[imp_col] = st.session_state.df[imp_col].fillna(st.session_state.df[imp_col].median())
                    elif imp_type == t("impute_mode"):
                        moda = st.session_state.df[imp_col].mode()
                        if len(moda) > 0:
                            st.session_state.df[imp_col] = st.session_state.df[imp_col].fillna(moda[0])
                    elif imp_type == t("impute_value") and imp_val:
                        st.session_state.df[imp_col] = st.session_state.df[imp_col].fillna(imp_val)
                    log("Imputado: " + imp_col, "success")
                    st.toast(f"Valores nulos imputados en '{imp_col}'.", icon="✅")
                    st.rerun()

        st.markdown("---")

        # Eliminar filas con nulos
        drop_cols = st.multiselect(t("drop_nulls"), df.columns.tolist(), key="drop_cols")
        if drop_cols and st.button(t("drop_nulls_btn"), key="bdrop"):
            push_undo("Drop nulls")
            antes = len(st.session_state.df)
            st.session_state.df = st.session_state.df.dropna(subset=drop_cols).reset_index(drop=True)
            log("-{} filas".format(antes - len(st.session_state.df)), "success")
            st.toast(f"Se eliminaron {antes - len(st.session_state.df)} filas con nulos.", icon="🗑️")
            st.rerun()

        st.markdown("---")

        # POR COLUMNA con preview
        st.markdown(t("one_col"))
        cs = st.selectbox("", df.columns.tolist(), key="cs", label_visibility="collapsed")
        if cs:
            st.dataframe(df[[cs]].head(8), use_container_width=True, hide_index=True)
            cc1,cc2,cc3 = st.columns(3)
            with cc1:
                oe=st.checkbox(t("op_trim"),key="oe");os_=st.checkbox(t("op_lb"),key="os")
                ou=st.checkbox(t("op_upper"),key="ou");ol=st.checkbox(t("op_lower"),key="ol");ot=st.checkbox(t("op_title"),key="ot")
            with cc2:
                oa=st.checkbox(t("op_accent"),key="oa");oq=st.checkbox(t("op_quotes"),key="oq")
                osp=st.checkbox(t("op_special"),key="osp");ov=st.checkbox(t("op_bullets"),key="ov");of_=st.checkbox(t("op_form"),key="of")
            with cc3:
                on=st.checkbox(t("op_numeric"),key="on",help="Convierte texto a número. Si no se puede, queda vacío.")
                od=st.checkbox(t("op_date"),key="od",help="Convierte texto a formato fecha reconocible.")
                # Nuevo: corrección de coordenadas
                ofix = st.checkbox(t("op_fix_coords"), key="ofix", help="Corrige valores de coordenadas fuera de rango dividiendo por potencias de 10.")
                if ofix:
                    coord_type = st.radio("Tipo:", [t("coord_type_lat"), t("coord_type_lon")], key="coord_type", horizontal=True)
                else:
                    coord_type = None

            # Preview
            ops_preview = []
            if oe:ops_preview.append("trim")
            if os_:ops_preview.append("lb")
            if ou:ops_preview.append("upper")
            if ol:ops_preview.append("lower")
            if ot:ops_preview.append("title")
            if oa:ops_preview.append("accent")
            if oq:ops_preview.append("quotes")
            if osp:ops_preview.append("special")
            if ov:ops_preview.append("bullets")
            if of_:ops_preview.append("formula")
            if on:ops_preview.append("to_num")
            if od:ops_preview.append("to_date")
            if ofix:
                if "Latitud" in coord_type:
                    ops_preview.append("fix_lat")
                else:
                    ops_preview.append("fix_lon")

            if ops_preview:
                # Contar afectados
                before_s = df[cs].head(5)
                after_s = preview_operation(df[cs], ops_preview)
                prev1, prev2 = st.columns(2)
                with prev1:
                    st.markdown("**" + t("preview_before") + "**")
                    st.dataframe(before_s, use_container_width=True, hide_index=True)
                with prev2:
                    st.markdown("**" + t("preview_after") + "**")
                    st.dataframe(after_s, use_container_width=True, hide_index=True)

            # Buscar/reemplazar con regex
            fr1, fr2 = st.columns(2)
            with fr1:
                fb = st.text_input(t("find"), key="fb")
                use_regex = st.checkbox(t("regex_find"), key="use_regex", help=t("regex_help"))
            with fr2:
                rb = st.text_input(t("replace"), key="rb")

            if st.button(t("btn_clean_col"), type="primary", key="cbn"):
                ch = False
                if ops_preview:
                    push_undo("Limpieza: " + cs)
                    st.session_state.df, ap = limpiar_col(st.session_state.df, cs, ops_preview)
                    log(", ".join(ap), "success")
                    ch = True
                if fb:
                    push_undo("Reemplazo: " + cs)
                    st.session_state.df[cs] = st.session_state.df[cs].astype(str).str.replace(fb, rb, regex=use_regex)
                    log("'{}' → '{}'".format(fb, rb), "success")
                    ch = True
                if ch:
                    st.toast(f"Columna '{cs}' limpiada correctamente.", icon="🧹")
                    st.rerun()

    # ===================== DUPLICADOS =====================
    with tabs[5]:
        st.markdown("### " + t("tab_dup"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("dup_guide") + '</div>', unsafe_allow_html=True)
        dc = st.multiselect("", df.columns.tolist(), key="dc", label_visibility="collapsed",
                            placeholder="Columnas para buscar duplicados..." if st.session_state.lang=="es" else "Columns to search...")

        # Boton info de cantidad de registros actual
        lbl_current = "📊 Registros actuales: **{}**".format(len(df)) if st.session_state.lang == "es" else "📊 Current records: **{}**".format(len(df))
        st.markdown(lbl_current)

        sub = dc if dc else None
        dm = df.duplicated(subset=sub, keep=False)
        cnt = dm.sum()
        if cnt > 0:
            # Contar grupos de duplicados
            if sub:
                try:
                    groups = df[dm].groupby(list(dc)).size().reset_index(name="repeticiones")
                    n_groups = len(groups)
                except Exception:
                    n_groups = "?"
            else:
                try:
                    groups = df[dm].groupby(df.columns.tolist()).size().reset_index(name="repeticiones")
                    n_groups = len(groups)
                except Exception:
                    n_groups = "?"

            lbl_dup_info = "**{} filas** en **{} grupos** de duplicados".format(cnt, n_groups) if st.session_state.lang == "es" else "**{} rows** in **{} groups** of duplicates".format(cnt, n_groups)

            st.warning(lbl_dup_info)

            # Info sobre columnas seleccionadas
            if dc:
                lbl_searching = "Buscando duplicados donde coincidan: **{}**".format(", ".join(dc)) if st.session_state.lang == "es" else "Searching duplicates where these match: **{}**".format(", ".join(dc))
                st.info(lbl_searching)
            else:
                lbl_all = "Buscando filas 100% idénticas en **todas las columnas**" if st.session_state.lang == "es" else "Searching rows 100% identical in **all columns**"
                st.info(lbl_all)

            st.dataframe(df[dm].head(200), use_container_width=True, height=300)

            kp = st.radio("", [t("keep_first"), t("keep_last"), t("keep_none")], key="kp", horizontal=True)

            # Calcular preview de resultado
            kv_preview = "first" if kp == t("keep_first") else "last" if kp == t("keep_last") else False
            preview_result = df.drop_duplicates(subset=sub, keep=kv_preview)
            to_delete = len(df) - len(preview_result)

            # Explicacion clara
            if kp == t("keep_first"):
                lbl_explain = "Se conservará el **primer** registro de cada grupo y se eliminarán **{} filas**. Quedarán **{} filas**.".format(to_delete, len(preview_result)) if st.session_state.lang == "es" else "The **first** record of each group will be kept and **{} rows** will be deleted. **{} rows** will remain.".format(to_delete, len(preview_result))
            elif kp == t("keep_last"):
                lbl_explain = "Se conservará el **último** registro de cada grupo y se eliminarán **{} filas**. Quedarán **{} filas**.".format(to_delete, len(preview_result)) if st.session_state.lang == "es" else "The **last** record of each group will be kept and **{} rows** will be deleted. **{} rows** will remain.".format(to_delete, len(preview_result))
            else:
                lbl_explain = "Se eliminarán **TODOS** los registros que tengan duplicado (**{} filas**). Quedarán **{} filas**.".format(to_delete, len(preview_result)) if st.session_state.lang == "es" else "**ALL** records with duplicates will be deleted (**{} rows**). **{} rows** will remain.".format(to_delete, len(preview_result))

            st.markdown(lbl_explain)

            # Metricas
            mc1, mc2, mc3 = st.columns(3)
            lbl_before = "Antes" if st.session_state.lang == "es" else "Before"
            lbl_delete = "A eliminar" if st.session_state.lang == "es" else "To delete"
            lbl_after = "Después" if st.session_state.lang == "es" else "After"
            mc1.metric(lbl_before, len(df))
            mc2.metric(lbl_delete, to_delete, delta="-{}".format(to_delete), delta_color="inverse")
            mc3.metric(lbl_after, len(preview_result))

            if st.button(t("btn_del_dup"), type="primary", key="dd"):
                push_undo("Duplicados")
                st.session_state.df = preview_result.reset_index(drop=True)
                log("-{} duplicados".format(to_delete), "success")
                st.toast(f"Se eliminaron {to_delete} filas duplicadas.", icon="🗑️")
                st.rerun()

            # Mostrar preview de como quedaria
            with st.expander("👁️ " + ("Ver cómo quedará la tabla" if st.session_state.lang == "es" else "Preview result table"), expanded=False):
                st.markdown("**{} {}**".format(len(preview_result), t("rows")))
                st.dataframe(preview_result.head(200), use_container_width=True, height=300)
        else:
            if dc:
                msg = "🎉 Sin duplicados en: **{}**".format(", ".join(dc)) if st.session_state.lang == "es" else "🎉 No duplicates in: **{}**".format(", ".join(dc))
            else:
                msg = "🎉 " + ("Sin duplicados en ninguna fila" if st.session_state.lang == "es" else "No duplicate rows found")
            st.success(msg)

            # Mostrar tabla resultado y boton descarga
            if dc:
                lbl_unique = "Registros únicos por **{}** ({} filas):".format(", ".join(dc), len(df)) if st.session_state.lang == "es" else "Unique records by **{}** ({} rows):".format(", ".join(dc), len(df))
                st.markdown(lbl_unique)
                st.dataframe(df.head(300), use_container_width=True, height=350)

                lbl_dl = "📥 Descargar datos actuales (CSV)" if st.session_state.lang == "es" else "📥 Download current data (CSV)"
                st.download_button(lbl_dl, data=df.to_csv(index=False).encode("utf-8-sig"),
                    file_name="{}_sin_duplicados.csv".format(st.session_state.file_name.rsplit(".",1)[0]),
                    mime="text/csv")

    # ===================== ESTRUCTURA =====================
    with tabs[6]:
        st.markdown("### " + t("tab_struct"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("struct_guide") + '</div>', unsafe_allow_html=True)
        s1,s2,s3,s4,s5,s6 = st.tabs([t("add_col"),t("del_col"),t("rename_col"),t("sort_data"),t("calc_field"),t("col_notes")])

        with s1:
            nc_name = st.text_input("Nombre:", key="nc")
            nv_val = st.text_input("Valor:", key="nv")
            if st.button("➕", key="bac"):
                if nc_name and nc_name not in df.columns:
                    push_undo("+ " + nc_name)
                    st.session_state.df[nc_name] = nv_val if nv_val else np.nan
                    st.toast(f"Columna '{nc_name}' agregada correctamente.", icon="✅")
                    st.rerun()
                else:
                    if not nc_name:
                        st.warning("Debe ingresar un nombre de columna.")
                    else:
                        st.warning("La columna ya existe.")

        with s2:
            cd = st.multiselect("", df.columns.tolist(), key="cd", label_visibility="collapsed")
            if st.button("🗑️", key="bdc") and cd:
                push_undo("- " + ",".join(cd))
                st.session_state.df = st.session_state.df.drop(columns=cd)
                st.toast(f"Columna(s) '{', '.join(cd)}' eliminada(s).", icon="🗑️")
                st.rerun()

        with s3:
            rc = st.selectbox("Actual:", df.columns.tolist(), key="rc")
            rn = st.text_input("Nuevo:", key="rn")
            if st.button("✏️", key="brn") and rn and rn != rc:
                push_undo("Rename: " + rc)
                st.session_state.df = st.session_state.df.rename(columns={rc: rn})
                st.toast(f"Columna '{rc}' renombrada a '{rn}'.", icon="✏️")
                st.rerun()
            st.markdown("---")
            br1,br2,br3 = st.columns(3)
            with br1:
                if st.button("MAYÚS", key="rnup"):
                    push_undo("Rename UPPER")
                    st.session_state.df.columns = [c.upper() for c in st.session_state.df.columns]
                    st.toast("Nombres convertidos a MAYÚSCULAS.", icon="🔠")
                    st.rerun()
            with br2:
                if st.button("minús", key="rnlo"):
                    push_undo("Rename lower")
                    st.session_state.df.columns = [c.lower() for c in st.session_state.df.columns]
                    st.toast("Nombres convertidos a minúsculas.", icon="🔡")
                    st.rerun()
            with br3:
                if st.button("Sin espacios", key="rntr"):
                    push_undo("Rename trim")
                    st.session_state.df.columns = [c.strip().replace(" ","_") for c in st.session_state.df.columns]
                    st.toast("Espacios eliminados de los nombres.", icon="✨")
                    st.rerun()

        with s4:
            sc_sort = st.selectbox("", df.columns.tolist(), key="sc", label_visibility="collapsed")
            so = st.radio("", [t("asc"),t("desc")], key="so", horizontal=True)
            if st.button("↕️", key="bs"):
                push_undo("Sort: " + sc_sort)
                st.session_state.df = st.session_state.df.sort_values(by=sc_sort, ascending=so==t("asc"), na_position="last").reset_index(drop=True)
                st.toast(f"Datos ordenados por '{sc_sort}' {so}.", icon="↕️")
                st.rerun()

        with s5:
            cn = st.text_input("Nombre:", key="cn")
            tipos = ["Suma","Resta","Multiplicar","Dividir","Concatenar","Año","Mes","Longitud","Fórmula"] if st.session_state.lang=="es" else ["Sum","Subtract","Multiply","Divide","Concatenate","Year","Month","Length","Formula"]
            ct = st.selectbox("", tipos, key="ct", label_visibility="collapsed")
            ci = tipos.index(ct)
            if ci <= 3:
                f1_calc,f2_calc = st.columns(2)
                with f1_calc: ca = st.selectbox("A:", df.columns.tolist(), key="ca")
                with f2_calc: cb = st.selectbox("B:", df.columns.tolist(), key="cb")
            elif ci == 4:
                ccn = st.multiselect("Cols:", df.columns.tolist(), key="ccn")
                csep = st.text_input("Sep:", " ", key="csep")
            elif ci <= 7:
                csrc = st.selectbox("Col:", df.columns.tolist(), key="csrc")
            else:
                cform = st.text_input("", key="cform", placeholder="col1 + col2 * 0.16")
            if st.button("🧮", key="bcalc") and cn:
                try:
                    push_undo("Calc: " + cn)
                    if ci==0: st.session_state.df[cn] = pd.to_numeric(df[ca],errors="coerce")+pd.to_numeric(df[cb],errors="coerce")
                    elif ci==1: st.session_state.df[cn] = pd.to_numeric(df[ca],errors="coerce")-pd.to_numeric(df[cb],errors="coerce")
                    elif ci==2: st.session_state.df[cn] = pd.to_numeric(df[ca],errors="coerce")*pd.to_numeric(df[cb],errors="coerce")
                    elif ci==3: st.session_state.df[cn] = pd.to_numeric(df[ca],errors="coerce")/pd.to_numeric(df[cb],errors="coerce").replace(0,np.nan)
                    elif ci==4: st.session_state.df[cn] = df[ccn].astype(str).agg(csep.join,axis=1)
                    elif ci==5: st.session_state.df[cn] = pd.to_datetime(df[csrc],errors="coerce").dt.year
                    elif ci==6: st.session_state.df[cn] = pd.to_datetime(df[csrc],errors="coerce").dt.month
                    elif ci==7: st.session_state.df[cn] = df[csrc].astype(str).str.len()
                    elif ci==8: st.session_state.df[cn] = df.eval(cform)
                    log("Calc: " + cn, "success")
                    st.toast(f"Campo calculado '{cn}' agregado.", icon="🧮")
                    st.rerun()
                except Exception as e: st.error(str(e))

        with s6:
            ncol = st.selectbox("", df.columns.tolist(), key="ncol", label_visibility="collapsed")
            existing = st.session_state.col_notes.get(ncol, "")
            ntxt = st.text_area("📝", value=existing, key="ntxt")
            if st.button("💾", key="bnt"):
                st.session_state.col_notes[ncol] = ntxt
                log("Nota: " + ncol, "success")
                st.toast(f"Nota guardada para '{ncol}'.", icon="💾")
                st.rerun()
            if st.session_state.col_notes:
                for k, v in st.session_state.col_notes.items():
                    if v: st.markdown("- **{}**: {}".format(k, v))

    # ===================== VALIDACION =====================
    with tabs[7]:
        st.markdown("### " + t("tab_rules"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("rules_guide") + '</div>', unsafe_allow_html=True)

        vcol = st.selectbox("", df.columns.tolist(), key="vcol", label_visibility="collapsed")
        rule_types = [t("rule_range"),t("rule_email"),t("rule_regex"),t("rule_unique"),
                      t("rule_cross"),t("rule_not_empty"),t("rule_no_future"),t("rule_len"),t("rule_values"),t("rule_coords")]
        vtype = st.selectbox(t("rule_type"), rule_types, key="vtype")
        vti = rule_types.index(vtype)

        if vti == 0:
            vr1,vr2 = st.columns(2)
            with vr1: vmin = st.number_input("Mín:", value=0.0, key="vmin")
            with vr2: vmax = st.number_input("Máx:", value=100.0, key="vmax")
        elif vti == 2:
            regex_pattern = st.text_input("Patrón regex:", key="regex_pat", placeholder=r"^\d{3}-\d{4}$")
        elif vti == 4:
            cross_col = st.selectbox("Columna B (debe ser ≥ A):", df.columns.tolist(), key="cross_col")
        elif vti == 7:
            vl1,vl2 = st.columns(2)
            with vl1: lmin = st.number_input("Mín:", value=1, step=1, key="lmin")
            with vl2: lmax = st.number_input("Máx:", value=50, step=1, key="lmax")
        elif vti == 8:
            allowed = st.text_input("Valores (coma):", key="allowed")
        elif vti == 9:
            st.info(t("coords_guide"))
            coord_type = st.radio(
                "Tipo:" if st.session_state.lang == "es" else "Type:",
                ["Latitud (-90 a 90)", "Longitud (-180 a 180)"],
                key="coord_type", horizontal=True
            )

        val_btn1, val_btn2 = st.columns([1,1])
        with val_btn1:
            validate_clicked = st.button("✅ " + ("Validar" if st.session_state.lang=="es" else "Validate"), type="primary", key="bval")
        with val_btn2:
            lbl_clear_val = "🗑️ Limpiar" if st.session_state.lang == "es" else "🗑️ Clear"
            if st.button(lbl_clear_val, key="clear_val"):
                st.rerun()
        if validate_clicked:
            violations = pd.Series([False]*len(df), index=df.index)
            if vti == 0:
                nums = pd.to_numeric(df[vcol], errors="coerce")
                violations = ((nums < vmin) | (nums > vmax)) & df[vcol].notna()
            elif vti == 1:
                violations = ~df[vcol].astype(str).str.match(r"^[\w.+-]+@[\w-]+\.[\w.]+$", na=False)
                violations = violations & (df[vcol].astype(str).str.strip() != "") & df[vcol].notna()
            elif vti == 2:
                try:
                    violations = ~df[vcol].astype(str).str.match(regex_pattern, na=False)
                    violations = violations & df[vcol].notna()
                except Exception:
                    st.error("Regex inválido")
            elif vti == 3:
                dup_mask = df[vcol].duplicated(keep=False) & df[vcol].notna()
                violations = dup_mask
            elif vti == 4:
                a = pd.to_numeric(df[vcol], errors="coerce")
                b = pd.to_numeric(df[cross_col], errors="coerce")
                violations = a > b
                violations = violations & a.notna() & b.notna()
            elif vti == 5:
                violations = df[vcol].isna() | (df[vcol].astype(str).str.strip() == "")
            elif vti == 6:
                dates = pd.to_datetime(df[vcol], errors="coerce")
                violations = (dates > pd.Timestamp.now()) & dates.notna()
            elif vti == 7:
                lens = df[vcol].astype(str).str.len()
                violations = ((lens < lmin) | (lens > lmax)) & df[vcol].notna()
            elif vti == 8:
                vals = [v.strip() for v in allowed.split(",")]
                violations = ~df[vcol].astype(str).str.strip().isin(vals) & df[vcol].notna()
            elif vti == 9:
                nums = pd.to_numeric(df[vcol], errors="coerce")
                if "Latitud" in coord_type:
                    violations = ((nums < -90) | (nums > 90) | (nums == 0)) & nums.notna()
                else:
                    violations = ((nums < -180) | (nums > 180) | (nums == 0)) & nums.notna()

            cnt_v = violations.sum()
            if cnt_v > 0:
                lbl_v = "NO cumplen" if st.session_state.lang=="es" else "FAIL"
                st.error("❌ **{}: {} {}**".format(lbl_v, cnt_v, t("rows")))
                st.dataframe(df[violations].head(100), use_container_width=True, height=300)
            else:
                st.success("✅ " + ("Todas las filas cumplen" if st.session_state.lang=="es" else "All rows pass"))

    # ===================== CRUCE =====================
    with tabs[8]:
        st.markdown("### " + t("tab_join"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("join_guide") + '</div>', unsafe_allow_html=True)

        lbl_join_info = "📌 **Archivo principal:** {} ({} {})".format(st.session_state.file_name, len(df), t("rows"))
        st.markdown(lbl_join_info)

        f2_file = st.file_uploader(t("join_file"),
                              type=["xlsx","xls","csv","txt"], key="f2")
        if f2_file:
            ext2 = f2_file.name.rsplit(".",1)[-1].lower()
            try:
                if ext2 in ("csv","txt"):
                    raw2 = f2_file.read()
                    try: txt2 = raw2.decode("utf-8")
                    except Exception: txt2 = raw2.decode("latin-1")
                    df2 = pd.read_csv(io.StringIO(txt2), engine="python", on_bad_lines="skip")
                elif ext2 == "xlsx": df2 = pd.read_excel(f2_file, engine="openpyxl")
                elif ext2 == "xls": df2 = pd.read_excel(f2_file, engine="xlrd")
                else: df2 = None

                if df2 is not None:
                    df2.columns = [str(c).strip() for c in df2.columns]
                    st.success("{}: {} {} x {} {}".format(f2_file.name, len(df2), t("rows"), len(df2.columns), t("cols")))

                    jc1,jc2 = st.columns(2)
                    with jc1: jm = st.selectbox(t("join_col_main"), df.columns.tolist(), key="jm")
                    with jc2: js = st.selectbox(t("join_col_sec"), df2.columns.tolist(), key="js")

                    # Columnas a conservar
                    keep_cols = st.multiselect(t("join_keep_cols"), df2.columns.tolist(),
                                              default=df2.columns.tolist(), key="keep_cols")

                    join_labels = [t("join_left"), t("join_inner"), t("join_outer")]
                    jt = st.radio(t("join_type"), join_labels, key="jt", horizontal=True)
                    how = ["left","inner","outer"][join_labels.index(jt)]

                    if st.button(t("btn_join"), type="primary", key="bjoin"):
                        push_undo("Join: " + f2_file.name)
                        df2_keep = df2[[js] + [c for c in keep_cols if c != js]]
                        result = pd.merge(st.session_state.df, df2_keep, left_on=jm, right_on=js, how=how, suffixes=("","_cruce"))
                        st.session_state.df = result

                        # Estadisticas del cruce
                        matched = pd.merge(df, df2_keep, left_on=jm, right_on=js, how="inner")
                        left_only = len(df) - len(matched)
                        right_only = len(df2) - len(matched)

                        st.markdown("#### " + t("join_stats"))
                        js1,js2,js3 = st.columns(3)
                        js1.metric(t("join_matched"), len(matched))
                        js2.metric(t("join_left_only"), left_only)
                        js3.metric(t("join_right_only"), right_only)

                        log("Join OK: {} {}".format(len(result), t("rows")), "success")
                        st.toast("Cruce realizado con éxito.", icon="🔀")
                        st.rerun()
            except Exception as e:
                st.error(str(e))

    # ===================== EXPORTAR =====================
    with tabs[9]:
        st.markdown("### " + t("tab_export"))
        st.markdown('<div class="gb"><h4>' + t("guide") + '</h4>' + t("export_guide") + '</div>', unsafe_allow_html=True)

        # Seleccionar columnas
        export_cols = st.multiselect(t("export_select_cols"), df.columns.tolist(), default=df.columns.tolist(), key="exp_cols")
        df_export = df[export_cols] if export_cols else df

        c1,c2 = st.columns(2)
        with c1:
            st.markdown("`{} {} x {} {}`".format(len(df_export), t("rows"), len(df_export.columns), t("cols")))
            st.download_button("📥 Excel", data=a_excel(df_export),
                file_name="{}_clean.xlsx".format(st.session_state.file_name.rsplit(".",1)[0]),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            st.download_button("📥 CSV", data=df_export.to_csv(index=False).encode("utf-8-sig"),
                file_name="{}_clean.csv".format(st.session_state.file_name.rsplit(".",1)[0]),
                mime="text/csv", use_container_width=True)
        with c2:
            if st.session_state.diagnostics:
                st.download_button(t("dl_diag"),
                    data=diag_excel(st.session_state.diagnostics), file_name="diagnostico.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            st.markdown("#### " + t("compare"))
            if st.session_state.df_original is not None:
                o = st.session_state.df_original
                st.markdown("- Original: {} x {}".format(len(o), len(o.columns)))
                st.markdown("- Actual: {} x {}".format(len(df), len(df.columns)))
                d = len(o) - len(df)
                if d != 0: st.markdown("- Diferencia: {} {}".format(d, t("rows")))

        st.markdown("---")
        st.markdown("#### " + t("history"))
        if st.session_state.history_stack:
            for h in reversed(st.session_state.history_stack[-15:]):
                st.markdown("- `{}` **{}** — {} x {}".format(h.get("time",""), h["label"], h.get("rows",""), h.get("cols","")))
        else:
            st.caption(t("no_history"))
        st.markdown("---")
        rest1, rest2 = st.columns([1,3])
        with rest1:
            if st.button(t("btn_restore"), key="rest", type="primary"):
                st.session_state.df = st.session_state.df_original.copy()
                log("Restaurado", "warning")
                push_undo("Restaurar")
                st.toast("Archivo restaurado a su estado original.", icon="⏪")
                st.rerun()
        with rest2:
            lbl_restore_warn = "⚠️ Esto descartará **TODOS** los cambios realizados y volverá al archivo original." if st.session_state.lang == "es" else "⚠️ This will discard **ALL** changes and restore the original file."
            st.markdown(lbl_restore_warn)