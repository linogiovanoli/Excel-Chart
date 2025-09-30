def build_hovertemplate(col, tooltip_cols):
    # Zeile 1: Linientitel und Wert
    # Zeile 2: Datum und Zeit
    # Ab Zeile 3: Additional Infos
    hover = f"{col}: %{{y}}<br>%{{x}}"
    if tooltip_cols:
        for i, c in enumerate(tooltip_cols):
            hover += f"<br>{c}: %{{customdata[{i}]}}"
    hover += "<extra></extra>"
    return hover
# Streamlit App: Excel → Charts (Full version)
# UI language: English (per client requirement)
# Layout per PDF mockup (rows = fields, columns = charts), wide layout, Plotly charts

import json
from typing import List, Optional, Tuple

import pandas as pd
import numpy as np
import streamlit as st
from plotly.subplots import make_subplots
import plotly.graph_objects as go

# 1️⃣ Session-State initialisieren
DEFAULT_NUM_CHARTS = 15
CHART_ROWS: List[str] = [
    "Title",
    "Y1_1", "Y1_2", "Y1_3", "Y1_4",
    "Y2_1", "Y2_2",
    "Y1_min", "Y1_max",
    "Y2_min", "Y2_max",
    # numeric filters 1..4 (min/max)
    "filter_1", "filter_1_min", "filter_1_max",
    "filter_2", "filter_2_min", "filter_2_max",
    "filter_3", "filter_3_min", "filter_3_max",
    "filter_4", "filter_4_min", "filter_4_max",
    # text filters
    "filter_text_1", "filter_value_1",
    "filter_text_2", "filter_value_2",
]

if "app_state" not in st.session_state:
    st.session_state.app_state = {
        "file_mode": "Excel",  # Excel | CSV | TXT
        "uploaded_file": None,
        "uploaded_cfg": None,
        "sheet_name": None,
        "data": None,
        "columns": [],
        "title_preview": [],
        "config_mode": "Please select…",  # Please select…, Fill in manually, Load configuration file
        "sep_choice": "tabstop",
        "sep_custom": "",
        "inputs": {
            "main_title": "",
            "Title_line": "",
            "Data_start": "",
            "Data_end": "All",
        },
        "time_filter": {
            "x_axis_col": None,
            "date_start": None,
            "date_end": None,
        },
        # chart_inputs wird nicht mehr mit None initialisiert
        "chart_inputs": {row: [None] * DEFAULT_NUM_CHARTS for row in CHART_ROWS},
        "tooltip_info": [None, None, None, None],
        "export_cfg": None,
        "action": "Show only in browser",
    }

state = st.session_state.app_state

# 2️⃣ Dann temporäre Inputs aufbauen
if "temp_chart_inputs" not in st.session_state:
    st.session_state["temp_chart_inputs"] = {
        row_name: list(state["chart_inputs"].get(row_name, [None] * DEFAULT_NUM_CHARTS)) for row_name in CHART_ROWS
    }
temp_inputs = st.session_state["temp_chart_inputs"]

# MUST be called before any Streamlit UI calls
st.set_page_config(layout="wide")

# -----------------------------
# One-time cache clear at startup
# -----------------------------
if "_cache_cleared_once" not in st.session_state:
    try:
        st.cache_data.clear()
        st.cache_resource.clear()
    except Exception:
        pass
    st.session_state["_cache_cleared_once"] = True

# -----------------------------
# Helpers
def get_sep_value():
    return (
        "\t" if state["sep_choice"] == "tabstop"
        else (state["sep_custom"] if state["sep_choice"] == "customized separator" else state["sep_choice"])
    )
# -----------------------------
def safe_int(val: Optional[str]) -> Optional[int]:
    """Safely convert to int, return None on failure."""
    if val is None:
        return None
    if isinstance(val, (int, np.integer)):
        return int(val)
    try:
        s = str(val).strip()
        if s.lower() in {"none", "", "nan"}:
            return None
        return int(float(s))
    except Exception:
        return None


def parse_cell_ref(cell_ref: Optional[str]) -> Optional[Tuple[int, int]]:
    """Convert Excel-like ref (e.g., 'B2') to zero-based (row, col)."""
    if not cell_ref:
        return None
    s = str(cell_ref).strip().upper()
    letters = "".join([c for c in s if c.isalpha()])
    digits = "".join([c for c in s if c.isdigit()])
    if not letters or not digits:
        return None
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - ord('A') + 1)
    row = int(digits)
    return (row - 1, col - 1)

@st.cache_data(show_spinner=False)
def load_data(uploaded_file, file_mode, sheet_name, sep_value) -> Optional[pd.DataFrame]:
    """Lädt Datei nur einmal und cached sie."""
    if uploaded_file is None:
        return None
    try:
        if file_mode == "Excel":
            return pd.read_excel(uploaded_file, sheet_name=sheet_name, header=None)  # ✅ HIER gehört die Zeile rein
        elif file_mode in {"CSV", "TXT"} and sep_value is not None:
            return pd.read_csv(uploaded_file, sep=sep_value, header=None, engine="python")
    except Exception as e:
        st.warning(f"Daten konnten nicht geladen werden: {e}")
    return None



# --- Missing helpers ---
def is_none_like(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip().lower() in {"none", "nan", ""})

def coerce_datetime(series: pd.Series) -> pd.Series:
    try:
        return pd.to_datetime(series, errors="coerce", dayfirst=False, utc=False)
    except Exception:
        return pd.to_datetime(pd.Series([None] * len(series)))

def build_plot_title(main_title: Optional[str], chart_title: Optional[str], date_range: Optional[str], filters_text: Optional[str]) -> str:
    parts = []
    if chart_title and str(chart_title).strip():
        parts.append(str(chart_title).strip())
    if main_title and str(main_title).strip():
        parts.append(str(main_title).strip())
    if date_range and str(date_range).strip():
        parts.append(str(date_range).strip())
    if filters_text and str(filters_text).strip():
        parts.append(str(filters_text).strip())
    return " | ".join(parts)

def parse_meta_line(meta_line: str) -> dict:
    """Parse META line either as JSON (after 'META,') or key=value;key2=value2"""
    if not meta_line:
        return {}
    if meta_line.startswith("META,"):
        payload = meta_line[len("META,"):].strip()
    else:
        payload = meta_line.strip()
    # try JSON
    try:
        return json.loads(payload)
    except Exception:
        pass
    # try key=value;key2=value2
    out = {}
    for part in payload.split(";"):
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = v.strip()
    return out


# -----------------------------
# Funktion für Reste-Button
# -----------------------------
def do_reset():
    try:
        st.cache_data.clear()
        st.cache_resource.clear()
    except Exception:
        pass

    # Ganze Chart Input Tabelle auf None setzen

    empty_chart_inputs = {row: [None] * DEFAULT_NUM_CHARTS for row in CHART_ROWS}
    empty_chart_inputs["Title"] = [None] * DEFAULT_NUM_CHARTS  # 🔹 Titel explizit leeren

    st.session_state.app_state = {
        "file_mode": "Excel",
        "uploaded_file": None,
        "uploaded_cfg": None,
        "sheet_name": None,
        "data": None,
        "columns": [],
        "title_preview": [],
        "config_mode": "Please select…",
        "sep_choice": "tabstop",
        "sep_custom": "",
        "inputs": {
            "main_title": "",
            "Title_line": "",
            "Data_start": "",
            "Data_end": "All",
        },
        "time_filter": {
            "x_axis_col": None,
            "date_start": None,
            "date_end": None,
        },
        "chart_inputs": {row: list(vals) for row, vals in empty_chart_inputs.items()},
        "tooltip_info": [None, None, None, None],
        "export_cfg": None,
        "action": "Show only in browser",
    }

    # Auch die Titel in der Auswahltabelle explizit löschen
    st.session_state["temp_chart_inputs"] = {
        row: [None] * DEFAULT_NUM_CHARTS if row == "Title" else list(vals) for row, vals in empty_chart_inputs.items()
    }

    # 🔹 Alle Widget-Keys für die Tabelle sammeln
    keys_to_delete = []
    for row in CHART_ROWS:
        for idx in range(DEFAULT_NUM_CHARTS):
            keys_to_delete += [
                f"cb_{row}_{idx}",
                f"sb_{row}_{idx}",
                f"txt_{row}_{idx}",
                f"num_{row}_{idx}",
                f"filtertext_{row}_{idx}",
                f"filterval_{row}_{idx}",
                # optional: alte Key-Präfixe aus früheren Versionen
                f"ti_{row}_{idx}",
                f"ni_{row}_{idx}",
            ]

    # 🔹 Extra: Title-Felder explizit (falls 'Title' nicht in CHART_ROWS oder andere Keys existieren)
    for idx in range(DEFAULT_NUM_CHARTS):
        keys_to_delete += [f"txt_Title_{idx}", f"ti_Title_{idx}"]

    # 🔹 Jetzt wirklich löschen
    for k in keys_to_delete:
        if k in st.session_state:
            del st.session_state[k]

    st.rerun()



# -----------------------------
# Session defaults
# -----------------------------
DEFAULT_NUM_CHARTS = 15
CHART_ROWS: List[str] = [
    "Title",
    "Y1_1", "Y1_2", "Y1_3", "Y1_4",
    "Y2_1", "Y2_2",
    "Y1_min", "Y1_max",
    "Y2_min", "Y2_max",
    # numeric filters 1..4 (min/max)
    "filter_1", "filter_1_min", "filter_1_max",
    "filter_2", "filter_2_min", "filter_2_max",
    "filter_3", "filter_3_min", "filter_3_max",
    "filter_4", "filter_4_min", "filter_4_max",
    # text filters
    "filter_text_1", "filter_value_1",
    "filter_text_2", "filter_value_2",
]
# Temporäre Eingabewerte (statt direkter State-Änderung)
if "temp_chart_inputs" not in st.session_state:
    st.session_state["temp_chart_inputs"] = {
        row: list(state["chart_inputs"][row]) for row in CHART_ROWS
    }
temp_inputs = st.session_state["temp_chart_inputs"]

if "app_state" not in st.session_state:
    st.session_state.app_state = {
        "file_mode": "Excel",  # Excel | CSV | TXT
        "uploaded_file": None,
        "uploaded_cfg": None,
        "sheet_name": None,
        "data": None,
        "columns": [],
        "title_preview": [],
        "config_mode": "Please select…",  # Please select…, Fill in manually, Load configuration file
        "sep_choice": "tabstop",
        "sep_custom": "",
        "inputs": {
            "main_title": "",
            "Title_line": "",
            "Data_start": "",
            "Data_end": "All",
        },
        "time_filter": {
            "x_axis_col": None,
            "date_start": None,
            "date_end": None,
        },
        "chart_inputs": {row: [None] * DEFAULT_NUM_CHARTS for row in CHART_ROWS},
        "tooltip_info": [None, None, None, None],
        "export_cfg": None,
        "action": "Show only in browser",
    }

state = st.session_state.app_state

# -----------------------------
# Title / Header
# -----------------------------
st.title("Excel → Charts")
st.caption("Note: In case of missing/unclear inputs the app will show a clear message. Row/column references are 1-based (Excel-style).")

# -----------------------------
# File mode & reset
# -----------------------------
col_a, col_b, col_c, col_d = st.columns([1,1,1,1])
with col_a:
    if st.button("Excel", type="secondary"):
        state["file_mode"] = "Excel"
with col_b:
    if st.button("CSV", type="secondary"):
        state["file_mode"] = "CSV"
with col_c:
    if st.button("TXT", type="secondary"):
        state["file_mode"] = "TXT"
with col_d:
    if st.button("Reset", type="primary"):
        do_reset()


# File uploader
# -----------------------------
if state["file_mode"] == "Excel":
    st.subheader("Upload file")
    st.caption("Drag & drop or browse • Limit ~200MB per file • XLSX, XLS, XLSM")
    up = st.file_uploader("Browse files", type=["xlsx", "xls", "xlsm"], key="upload_excel")
    if up is not None:
        state["uploaded_file"] = up
else:
    st.subheader("Upload file")
    st.caption("Drag & drop or browse • Limit ~200MB per file • CSV, TXT")
    types = ["csv"] if state["file_mode"] == "CSV" else ["txt", "log", "csv"]
    up = st.file_uploader("Browse files", type=types, key="upload_csvtxt")
    if up is not None:
        state["uploaded_file"] = up

# -----------------------------
# Configuration mode
# -----------------------------
st.subheader("How would you like to proceed?")
config_mode = st.radio(
    "",
    options=["Please select…", "Fill in manually", "Load configuration file"],
    index=["Please select…", "Fill in manually", "Load configuration file"].index(state["config_mode"])
)
state["config_mode"] = config_mode

if state["config_mode"] == "Load configuration file":
    cfg = st.file_uploader("Load configuration CSV", type=["csv"], key="upload_cfg")

    # Fall 1: Datei wurde gelöscht → Reset
    if state.get("uploaded_cfg") is not None and cfg is None:
        do_reset()

    # Fall 2: Neue Datei ausgewählt → Reset
    if state.get("uploaded_cfg") is not None and cfg is not None and cfg != state["uploaded_cfg"]:
        do_reset()

    if cfg is not None:
        state["uploaded_cfg"] = cfg
        try:
            text = cfg.getvalue().decode("utf-8", errors="ignore")
            lines = text.splitlines()
            if not lines:
                st.error("Empty configuration file.")
            else:
                meta_raw = lines[0]
                meta = parse_meta_line(meta_raw)
                # restore basic meta if present
                inputs = meta.get("inputs")
                if isinstance(inputs, dict):
                    state["inputs"].update(inputs)
                tf = meta.get("time_filter")
                if isinstance(tf, dict):
                    state["time_filter"].update(tf)
                sheet = meta.get("sheet_name")
                if sheet:
                    state["sheet_name"] = sheet
                # expect header then rows
                if len(lines) >= 2:
                    header = [h.strip() for h in lines[1].split(",")]
                    name_to_idx = {name: i for i, name in enumerate(header)}
                    # reset chart inputs
                    state["chart_inputs"] = {row: [None] * DEFAULT_NUM_CHARTS for row in CHART_ROWS}
                    st.session_state["temp_chart_inputs"] = {row: [None] * DEFAULT_NUM_CHARTS for row in CHART_ROWS}
                    # reset tooltip info
                    state["tooltip_info"] = [None, None, None, None]

                    for row in lines[2:]:
                        parts = row.split(",")
                        if not parts:
                            continue
                        try:
                            cidx = int(parts[name_to_idx.get("chart_index", 0)])
                        except Exception:
                            continue
                        for field in CHART_ROWS:
                            if field in name_to_idx and name_to_idx[field] < len(parts):
                                val = parts[name_to_idx[field]].strip()
                                val = None if val in {"", "None", "nan"} else val
                                if 0 <= cidx < DEFAULT_NUM_CHARTS:
                                    state["chart_inputs"][field][cidx] = val
                    # Synchronisiere temp_chart_inputs mit chart_inputs
                    st.session_state["temp_chart_inputs"] = {
                        row: list(state["chart_inputs"].get(row, [None] * DEFAULT_NUM_CHARTS))
                        for row in CHART_ROWS
                    }
                # Übernehme X-axis column und Additional_info Felder aus meta falls vorhanden
                if "time_filter" in meta and isinstance(meta["time_filter"], dict):
                    xcol = meta["time_filter"].get("x_axis_col")
                    if xcol:
                        state["time_filter"]["x_axis_col"] = xcol
                if "tooltip_info" in meta and isinstance(meta["tooltip_info"], list):
                    for i in range(4):
                        if i < len(meta["tooltip_info"]):
                            state["tooltip_info"][i] = meta["tooltip_info"][i]
                            
                # Sicherstellen, dass temp_chart_inputs existiert
                if "temp_chart_inputs" not in st.session_state:
                    st.session_state["temp_chart_inputs"] = {row: [None] * DEFAULT_NUM_CHARTS for row in CHART_ROWS}

                temp_inputs = st.session_state["temp_chart_inputs"]
                # Automatisch Apply ausführen: Werte aus temp_chart_inputs übernehmen
                for row in CHART_ROWS:
                    for idx in range(DEFAULT_NUM_CHARTS):
                        temp_inputs[row][idx] = state["chart_inputs"][row][idx]
                state["chart_inputs"] = {row: list(temp_inputs[row]) for row in CHART_ROWS}
                st.success("Configuration file loaded and applied.")
        except Exception as e:
            st.error(f"Failed to read configuration CSV: {e}")

else:
    # block progression if "Please select…" (per spec) – we still render UI but warn
    if state["config_mode"] == "Please select…":
        st.warning("Please choose how to proceed (Fill in manually or Load configuration file).")

st.write("---")

# -----------------------------
# Separator choice (for CSV/TXT)
# -----------------------------
if state["file_mode"] in {"CSV", "TXT"}:
    st.subheader("Separator for CSV/TXT")
    sep_choice = st.selectbox(
        "Choose separator",
        ["tabstop", ";", ":", ",", "customized separator"],
        index=["tabstop", ";", ":", ",", "customized separator"].index(state["sep_choice"])
    )
    state["sep_choice"] = sep_choice
    sep_value = "\t" if sep_choice == "tabstop" else (None if sep_choice == "customized separator" else sep_choice)
    if sep_choice == "customized separator":
        state["sep_custom"] = st.text_input("Enter custom separator", value=state.get("sep_custom", ""))
        sep_value = state["sep_custom"] or None
else:
    sep_value = None

# -----------------------------
# Input window
# -----------------------------
st.subheader("Input window")
main_title = st.text_input("'main_title' (Excel cell, e.g., B2). Optional for CSV/TXT.", value=state["inputs"].get("main_title", ""))
state["inputs"]["main_title"] = main_title

title_line = st.text_input("'Title_line' (row number, 1-based) required", value=state["inputs"].get("Title_line", ""))
state["inputs"]["Title_line"] = title_line

data_start = st.text_input("'Data_start' (row number, 1-based) required", value=state["inputs"].get("Data_start", ""))
state["inputs"]["Data_start"] = data_start

data_end = st.text_input("'Data_end' (row number, 1-based, or 'All')", value=state["inputs"].get("Data_end", "All"))
state["inputs"]["Data_end"] = data_end

# Read and preview headers (first 10) if possible
columns_from_title_line: List[str] = []
if state["uploaded_file"] is not None and title_line:
    tl = safe_int(title_line)
    if tl is None or tl < 1:
        st.error("Invalid 'Title_line'. Please provide a positive integer (1-based).")
    else:
        try:
            if state["file_mode"] == "Excel":
                xls = pd.ExcelFile(state["uploaded_file"])
                sheet_names = xls.sheet_names
                if state["sheet_name"] is None:
                    state["sheet_name"] = sheet_names[0] if sheet_names else None
                state["sheet_name"] = st.selectbox("Select sheet", sheet_names, index=sheet_names.index(state["sheet_name"]))
                sep_value = get_sep_value()
                df = load_data(state["uploaded_file"], state["file_mode"], state["sheet_name"], sep_value)
            else:
                if sep_value is None:
                    st.warning("Please provide a valid separator to read the file.")
                    df = None
                else:
                    df = pd.read_csv(state["uploaded_file"], header=None, sep=sep_value, engine="python")
            if df is not None:
                header_row = [str(h).strip() for h in df.iloc[tl-1].astype(str).tolist()]
                columns_from_title_line = header_row
                df.columns = header_row
                df = df.iloc[tl:]          # Datenzeilen unterhalb der Titelzeile
                state["data"] = df         # 🔹 DataFrame im State speichern

                st.write("First 10 titles from the title row (preview):")
                st.code(", ".join(header_row[:10]) or "(empty)")
        except Exception as e:
            st.error(f"Failed to read/preview file: {e}")

state["columns"] = columns_from_title_line

st.write("---")

# -----------------------------
# Global time filter & X-axis
# -----------------------------

st.subheader("Global time filter & X-axis selection")

options = [None] + state["columns"]
current_x = state["time_filter"].get("x_axis_col")
idx = options.index(current_x) if current_x in options else 0

x_axis_col = st.selectbox("X-axis column (date/time)", options=options, index=idx)
state["time_filter"]["x_axis_col"] = x_axis_col


# Automatische Vorauswahl für Start/Ende
min_date = None

import datetime
max_date = None
if x_axis_col and x_axis_col in state["columns"] and state["uploaded_file"] is not None and title_line:
    tl = safe_int(title_line)
    try:
        if state["file_mode"] == "Excel":
            sep_value = get_sep_value()
            df = load_data(state["uploaded_file"], state["file_mode"], state["sheet_name"], sep_value)
        else:
            sep_value = "\t" if state["sep_choice"] == "tabstop" else (None if state["sep_choice"] == "customized separator" else state["sep_choice"])
            if state["sep_choice"] == "customized separator":
                sep_value = state["sep_custom"] or None
            df = pd.read_csv(state["uploaded_file"], header=None, sep=sep_value, engine="python") if sep_value is not None else None

        if df is not None:
            header_row = [str(h).strip() for h in df.iloc[tl-1].astype(str).tolist()]
            df.columns = header_row
            df = df.iloc[tl:]
            if x_axis_col in df.columns:
                dates = coerce_datetime(df[x_axis_col]).dropna()
                if not dates.empty:
                    min_date = dates.min().date()
                    max_date = dates.max().date()

    except Exception:
        pass

# CSV-Werte haben Vorrang, sonst automatisch min/max
date_start_default = state["time_filter"].get("date_start") or min_date
date_end_default   = state["time_filter"].get("date_end")   or max_date

# Setze breiten Bereich für erlaubte Daten
min_allowed = datetime.date(1900, 1, 1)
max_allowed = datetime.date(2100, 12, 31)

date_start = st.date_input("Global start (date)", value=date_start_default, min_value=min_allowed, max_value=max_allowed)
date_end = st.date_input("Global end (date)", value=date_end_default, min_value=min_allowed, max_value=max_allowed)
state["time_filter"]["date_start"] = date_start
state["time_filter"]["date_end"] = date_end

st.write("---")


# -----------------------------
# Chart Inputs Grid (rows = fields, columns = charts)
# -----------------------------
sep_value = get_sep_value()
st.subheader("Chart Inputs")

# Sicherstellen, dass temp_chart_inputs existiert
if "temp_chart_inputs" not in st.session_state:
    st.session_state["temp_chart_inputs"] = {
        r: list(state["chart_inputs"].get(r, [None] * DEFAULT_NUM_CHARTS)) for r in CHART_ROWS
    }
temp_inputs = st.session_state["temp_chart_inputs"]

for row_idx, row_name in enumerate(CHART_ROWS):
    cols = st.columns([3] + [3] * DEFAULT_NUM_CHARTS)

    # Erste Spalte = Label, deaktiviertes Textfeld (gleiche Höhe wie rechts)
    with cols[0]:
        st.text_input(
            "",
            value=row_name,
            key=f"lbl_{row_name}_{row_idx}",  # eindeutiger Key
            disabled=True,
            label_visibility="collapsed"
        )

    # Eingabe-Spalten
    for idx in range(DEFAULT_NUM_CHARTS):
        prev_val = state["chart_inputs"][row_name][idx]
        key_base = f"{row_name}_{idx}"

        # Typ-Erkennung
        SERIES_FIELDS = {"Y1_1","Y1_2","Y1_3","Y1_4","Y2_1","Y2_2"}
        NUMERIC_FIELDS = {
            "Y1_min","Y1_max","Y2_min","Y2_max",
            "filter_1_min","filter_1_max",
            "filter_2_min","filter_2_max",
            "filter_3_min","filter_3_max",
            "filter_4_min","filter_4_max",
        }
        TEXT_SELECTOR_FIELDS = {"filter_text_1","filter_text_2"}

        is_checkbox        = row_name.lower().startswith("show")
        is_series_selector = row_name in SERIES_FIELDS
        is_text_selector   = row_name in TEXT_SELECTOR_FIELDS
        is_numeric         = (row_name in NUMERIC_FIELDS
                              or "size" in row_name.lower()
                              or "width" in row_name.lower())

        with cols[idx + 1]:
            # Filter_1 bis Filter_4 als Dropdown
            if row_name in ["filter_1", "filter_2", "filter_3", "filter_4"]:
                options = [None] + state["columns"]
                if prev_val and prev_val not in options:
                    st.text_input(
                        f"{row_name} (aus Konfiguration – Spalte nicht gefunden)",
                        value=str(prev_val),
                        disabled=True,
                        key=f"warn_{row_name}_{idx}"
                    )
                    val = prev_val
                else:
                    idx_opt = options.index(prev_val) if prev_val in options else 0
                    val = st.selectbox("", options=options, index=idx_opt, key=f"{row_name}_{idx}")
                temp_inputs[row_name][idx] = val if val is not None else prev_val

            # Filtertext_1 und Filtertext_2 als Dropdown
            elif row_name in ["filter_text_1", "filter_text_2"]:
                options = [None] + state["columns"]
                if prev_val and prev_val not in options:
                    st.text_input(
                        f"{row_name} (aus Konfiguration – Spalte nicht gefunden)",
                        value=str(prev_val),
                        disabled=True,
                        key=f"warn_{row_name}_{idx}"
                    )
                    val = prev_val
                else:
                    idx_opt = options.index(prev_val) if prev_val in options else 0
                    val = st.selectbox("", options=options, index=idx_opt, key=f"filtertext_{row_name}_{idx}")
                temp_inputs[row_name][idx] = val if val is not None else prev_val

            # Filter_value_1 und Filter_value_2 als Dropdown
            elif row_name in ["filter_value_1", "filter_value_2"]:
                filter_idx = 1 if row_name.endswith("1") else 2
                filter_text_row = f"filter_text_{filter_idx}"
                selected_column = temp_inputs.get(filter_text_row, [None] * DEFAULT_NUM_CHARTS)[idx]

                if (
                    selected_column
                    and "data" in state
                    and state["data"] is not None
                    and selected_column in state["data"].columns
                ):
                    unique_vals = sorted(state["data"][selected_column].dropna().unique().tolist())
                    options = [None] + [str(v) for v in unique_vals]
                elif prev_val is not None:
                    # CSV-Wert beibehalten, auch wenn Spalte fehlt
                    options = [None, str(prev_val)]                   
                else:
                    options = [None]

                idx_opt = options.index(prev_val) if prev_val in options else 0
                val = st.selectbox("", options=options, index=idx_opt, key=f"filterval_{row_name}_{idx}")
                temp_inputs[row_name][idx] = val

            elif is_checkbox:
                val = st.checkbox("", value=bool(prev_val) if prev_val is not None else False, key=f"cb_{key_base}")
                temp_inputs[row_name][idx] = val

            elif is_series_selector or is_text_selector:
                if not state["columns"]:
                    st.text_input("", value=str(prev_val) if prev_val else "", disabled=True, key=f"txt_{key_base}")
                    val = prev_val
                else:
                    options = [None] + state["columns"]
                    idx_opt = options.index(prev_val) if prev_val in options else 0
                    val = st.selectbox("", options=options, index=idx_opt, key=f"sb_{key_base}")
                temp_inputs[row_name][idx] = val

            elif is_numeric:
                # Textfeld → erlaubt auch Kommas
                val = st.text_input(
                    "",
                    value=str(prev_val) if prev_val is not None else "",
                    key=f"num_{key_base}"
                )
                temp_inputs[row_name][idx] = val

            else:
                val = st.text_input("", value=str(prev_val) if prev_val is not None else "", key=f"txt_{key_base}")
                temp_inputs[row_name][idx] = val

if st.button("Apply"):
    # Werte aus temp → dauerhaft übernehmen
    state["chart_inputs"] = {
        row: list(temp_inputs[row]) for row in CHART_ROWS
    }
    st.success("Inputs applied.")

st.write("---")



# -----------------------------
# Tooltip additional info
# -----------------------------
st.subheader("Additional info for tooltip (dropdowns)")

for i in range(4):
    cur = state["tooltip_info"][i]

    if not state["columns"]:
        # Spalten noch nicht bekannt → zeige nur den geladenen Wert (falls vorhanden)
        st.text_input(f"Additional_info_{i+1}", value=str(cur) if cur else "", disabled=True, key=f"tooltip_ro_{i}")
        continue

    options = [None] + state["columns"]

    if cur and cur not in state["columns"]:
        # Zeige Hinweis, dass die Spalte fehlt, aber überschreibe nicht
        st.text_input(
            f"Additional_info_{i+1}",
            value=f"{cur} (aus Konfiguration – Spalte nicht gefunden)",
            disabled=True,
            key=f"tooltip_warn_{i}",
        )
        continue

    idx = options.index(cur) if cur in options else 0
    selected = st.selectbox(f"Additional_info_{i+1}", options=options, index=idx, key=f"tooltip_{i}")
    state["tooltip_info"][i] = selected



st.write("---")

# -----------------------------
# Export (config as CSV)
# -----------------------------
st.subheader("Export inputs as CSV")

meta = {
    "file_mode": state["file_mode"],
    "sheet_name": state.get("sheet_name"),
    "inputs": state["inputs"],
    "time_filter": {
        "x_axis_col": state["time_filter"].get("x_axis_col"),
        "date_start": str(state["time_filter"].get("date_start")) if state["time_filter"].get("date_start") else None,
        "date_end": str(state["time_filter"].get("date_end")) if state["time_filter"].get("date_end") else None,
    },
    "tooltip_info": state["tooltip_info"],
}

# Serialize chart grid by chart (column-major)
chart_dicts = []
for c in range(DEFAULT_NUM_CHARTS):
    d = {row: state["chart_inputs"][row][c] for row in CHART_ROWS}
    chart_dicts.append(d)

csv_lines = []
csv_lines.append("META," + json.dumps(meta))
# Header
csv_header = ["chart_index"] + CHART_ROWS
csv_lines.append(",".join(csv_header))
# Rows per chart
for idx, d in enumerate(chart_dicts):
    row_vals = [str(idx)] + [str(d.get(r, "")) for r in CHART_ROWS]
    csv_lines.append(",".join([v.replace(",", " ") for v in row_vals]))

csv_blob = "\n".join(csv_lines)

download_btn = st.download_button(
    label="Download CSV",
    data=csv_blob.encode("utf-8"),
    file_name="chart_inputs_export.csv",
    mime="text/csv",
)

if download_btn:
    st.success("Export configuration prepared.")

st.write("---")

# -----------------------------
# Output (Charts)
# -----------------------------
st.subheader("Output (generate charts)")
action = st.radio("Action", ["Show only in browser", "Show in browser and save as HTML"], index=0)
state["action"] = action

# Fixed colors per requirement
FIXED_COLORS = {
    "Y1_1": "red",
    "Y1_2": "green",
    "Y1_3": "blue",
    "Y1_4": "orange",
    "Y2_1": "black",
    "Y2_2": "violet",
}

def apply_global_date_filter(df: pd.DataFrame, xcol: Optional[str]) -> pd.DataFrame:
    ds = state["time_filter"].get("date_start")
    de = state["time_filter"].get("date_end")
    if not xcol or xcol not in df.columns or (ds is None and de is None):
        return df
    x = coerce_datetime(df[xcol]).reset_index(drop=True)
    df_reset = df.reset_index(drop=True)
    mask = pd.Series([True] * len(df_reset))
    if ds is not None:
        mask &= (x >= pd.to_datetime(str(ds)))
    if de is not None:
        mask &= (x <= pd.to_datetime(str(de)) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1))
    return df_reset.loc[mask]

def apply_row_bounds(df: pd.DataFrame) -> pd.DataFrame:
    """Limit to Data_start..Data_end (1-based row numbers relative to data start after title line)."""
    ds = safe_int(state["inputs"].get("Data_start"))
    de_raw = state["inputs"].get("Data_end", "All")
    if df is None or df.empty:
        return df
    if ds is None or ds < 1:
        return df
    if isinstance(de_raw, str) and de_raw.strip().lower() == "all":
        return df.iloc[ds-1:]
    de = safe_int(de_raw)
    if de is None or de < ds:
        return df.iloc[ds-1:]
    return df.iloc[ds-1:de]

def build_filters_text(numeric_ranges, text_equals) -> str:
    parts = []
    for k, (mn, mx) in numeric_ranges.items():
        seg = []
        if mn is not None:
            seg.append(f">= {mn}")
        if mx is not None:
            seg.append(f"<= {mx}")
        if seg:
            parts.append(f"{k} ({' & '.join(seg)})")
    for k, v in text_equals.items():
        if v is not None:
            parts.append(f"{k} = '{v}'")
    return "; ".join(parts)

def add_traces(fig, df, x, chart_conf, tooltip_cols):
    # Tooltip: Zeile 1 = Linientitel und Wert, Zeile 2 = Datum+Zeit, ab Zeile 3 Additional Infos
    def build_hovertemplate(col, tooltip_cols):
        # Zeile 1: Linientitel und Wert
        # Zeile 2: Datum und Zeit
        # Ab Zeile 3: Additional Infos
        hover = f"{col}: %{{y}}<br>%{{x}}"
        if tooltip_cols:
            for i, c in enumerate(tooltip_cols):
                hover += f"<br>{c}: %{{customdata[{i}]}}"
        hover += "<extra></extra>"
        return hover

    customdata = None
    if tooltip_cols:
        customdata = df[tooltip_cols].values

    for key in ["Y1_1", "Y1_2", "Y1_3", "Y1_4"]:
        col = chart_conf.get(key)
        if col and col in df.columns:
            y = pd.to_numeric(df[col], errors="coerce")
            hovertemplate = build_hovertemplate(col, tooltip_cols)
            fig.add_trace(
                go.Scatter(
                    x=x,
                    y=y,
                    mode="lines",
                    name=str(col),
                    line=dict(color=FIXED_COLORS[key]),
                    hovertemplate=hovertemplate,
                    customdata=customdata
                ), secondary_y=False
            )
    for key in ["Y2_1", "Y2_2"]:
        col = chart_conf.get(key)
        if col and col in df.columns:
            y = pd.to_numeric(df[col], errors="coerce")
            hovertemplate = build_hovertemplate(col, tooltip_cols)
            fig.add_trace(
                go.Scatter(
                    x=x,
                    y=y,
                    mode="lines",
                    name=str(col),
                    line=dict(color=FIXED_COLORS[key]),
                    hovertemplate=hovertemplate,
                    customdata=customdata
                ), secondary_y=True
            )

if st.button("Create chart"):
    if state["uploaded_file"] is None or not state["columns"]:
        st.error("No valid data available. Please upload file and set Title_line.")
    else:
        try:
            # Load full dataset with headers based on Title_line
            tl = safe_int(state["inputs"].get("Title_line"))
            if tl is None or tl < 1:
                st.error("Invalid 'Title_line'.")
            else:
                if state["file_mode"] == "Excel":
                    sep_value = get_sep_value()
                    df_all = load_data(state["uploaded_file"], state["file_mode"], state["sheet_name"], sep_value)
                else:
                    sep_value = "\t" if state["sep_choice"] == "tabstop" else (None if state["sep_choice"] == "customized separator" else state["sep_choice"])
                    if state["sep_choice"] == "customized separator":
                        sep_value = state["sep_custom"] or None
                    if sep_value is None:
                        st.error("Please provide a valid separator to read the file.")
                        st.stop()
                    df_all = pd.read_csv(state["uploaded_file"], header=None, sep=sep_value, engine="python")

                header = [str(h).strip() for h in df_all.iloc[tl-1].astype(str).tolist()]
                df_all.columns = header
                df_all = df_all.iloc[tl:]  # data rows below the title row
                state["data"] = df_all     # 🔹 DataFrame im State speichern

                # Optionally pull main_title from Excel cell
                main_title_val = state["inputs"].get("main_title")
                if main_title_val and state["file_mode"] == "Excel":
                    rc = parse_cell_ref(main_title_val)
                    if rc is not None:
                        r0, c0 = rc
                        try:
                            # read again with header=None
                            df_raw = pd.read_excel(state["uploaded_file"], sheet_name=state.get("sheet_name"), header=None)
                            extracted = df_raw.iloc[r0, c0]
                            if pd.notna(extracted):
                                state["inputs"]["_main_title_text"] = str(extracted)
                        except Exception:
                            pass

                # Prepare global x and date filter
                xcol = state["time_filter"].get("x_axis_col")
                # Limit to Data_start..Data_end first
                df_all = apply_row_bounds(df_all.copy())
                # Apply global date filter if xcol present
                if xcol in df_all.columns:
                    df_all = apply_global_date_filter(df_all.copy(), xcol)
                    x_all = coerce_datetime(df_all[xcol])
                else:
                    x_all = df_all.index

                html_fragments = []

                for idx in range(DEFAULT_NUM_CHARTS):
                    chart_conf = {row: state["chart_inputs"][row][idx] for row in CHART_ROWS}
                    # skip empty chart
                    if all(is_none_like(v) for v in chart_conf.values()):
                        continue

                    # Start with full filtered df per chart
                    df = df_all.copy()

                    # Per-chart numeric filters
                    numeric_ranges = {}
                    for k in ["filter_1", "filter_2", "filter_3", "filter_4"]:
                        col = chart_conf.get(k)
                        if col and col in df.columns:
                            mn = safe_int(chart_conf.get(f"{k}_min"))
                            mx = safe_int(chart_conf.get(f"{k}_max"))
                            if mn is not None or mx is not None:
                                s = pd.to_numeric(df[col], errors="coerce")
                                if mn is not None:
                                    df = df[s >= mn]
                                if mx is not None:
                                    df = df[s <= mx]
                                numeric_ranges[col] = (mn, mx)

                    # Per-chart text filters (exact equality)
                    text_equals = {}
                    for ktxt, kval in [("filter_text_1", "filter_value_1"), ("filter_text_2", "filter_value_2")]:
                        col = chart_conf.get(ktxt)
                        val = chart_conf.get(kval)
                        if col and (val is not None) and col in df.columns:
                            df = df[df[col].astype(str) == str(val)]
                            text_equals[col] = val

                    if df.empty:
                        st.warning(f"Chart {idx+1}: No data after applying filters.")
                        continue

                    # Build x for this chart after per-chart filters
                    if xcol in df.columns:
                        x = coerce_datetime(df[xcol])
                    else:
                        x = df.index

                    # Tooltip additional info
                    tooltip_cols = [c for c in state["tooltip_info"] if c and c in df.columns]

                    # Figure with secondary y-axis
                    fig = make_subplots(specs=[[{"secondary_y": True}]])

                    # Add traces
                    # Y1_.. on primary y, Y2_.. on secondary y
                    # Only color the lines; legend text displayed below the chart
                    for key in ["Y1_1", "Y1_2", "Y1_3", "Y1_4"]:
                        col = chart_conf.get(key)
                        if col and col in df.columns:
                            y = pd.to_numeric(df[col], errors="coerce")
                            customdata = df[tooltip_cols].values if tooltip_cols else None
                            hovertemplate = build_hovertemplate(col, tooltip_cols)
                            fig.add_trace(go.Scatter(
                                x=x, y=y, mode="lines", name=str(col),
                                line=dict(color=FIXED_COLORS[key]),
                                customdata=customdata,
                                hovertemplate=hovertemplate
                            ), secondary_y=False)

                    for key in ["Y2_1", "Y2_2"]:
                        col = chart_conf.get(key)
                        if col and col in df.columns:
                            y = pd.to_numeric(df[col], errors="coerce")
                            customdata = df[tooltip_cols].values if tooltip_cols else None
                            hovertemplate = build_hovertemplate(col, tooltip_cols)
                            fig.add_trace(go.Scatter(
                                x=x, y=y, mode="lines", name=str(col),
                                line=dict(color=FIXED_COLORS[key]),
                                customdata=customdata,
                                hovertemplate=hovertemplate
                            ), secondary_y=True)


                    # Achsenbeschriftung automatisch setzen
                    y1_labels = [chart_conf.get(k) for k in ["Y1_1", "Y1_2", "Y1_3", "Y1_4"] if chart_conf.get(k)]
                    y2_labels = [chart_conf.get(k) for k in ["Y2_1", "Y2_2"] if chart_conf.get(k)]
                    y1_title = " / ".join(y1_labels) if y1_labels else None
                    y2_title = " / ".join(y2_labels) if y2_labels else None

                    # Axis ranges
                    y1_min = safe_int(chart_conf.get("Y1_min"))
                    y1_max = safe_int(chart_conf.get("Y1_max"))
                    y2_min = safe_int(chart_conf.get("Y2_min"))
                    y2_max = safe_int(chart_conf.get("Y2_max"))
                    fig.update_yaxes(
                        title_text=y1_title,
                        range=[y1_min, y1_max] if y1_min is not None or y1_max is not None else None,
                        gridcolor="#C5C3C3",  # dunkleres Grau für horizontale Linien
                        zerolinecolor="#C5C3C3",  # dunkleres Grau für Null-Linie
                        secondary_y=False
                    )
                    fig.update_yaxes(
                        title_text=y2_title,
                        range=[y2_min, y2_max] if y2_min is not None or y2_max is not None else None,
                        gridcolor="#C5C3C3",
                        zerolinecolor="#C5C3C3",
                        secondary_y=True
                    )

                    # Title pieces
                    chart_title = chart_conf.get("Title")
                    main_title_text = state["inputs"].get("_main_title_text") or state["inputs"].get("main_title")
                    date_span_text = None
                    if xcol in df.columns and (state["time_filter"].get("date_start") or state["time_filter"].get("date_end")):
                        dmin = pd.to_datetime(str(state["time_filter"].get("date_start"))) if state["time_filter"].get("date_start") else None
                        dmax = pd.to_datetime(str(state["time_filter"].get("date_end"))) if state["time_filter"].get("date_end") else None
                        if dmin or dmax:
                            date_span_text = f"{dmin.date() if dmin else ''} – {dmax.date() if dmax else ''}".strip(" –")

                    filters_text = build_filters_text(numeric_ranges, text_equals)
                    plot_title = build_plot_title(main_title_text, chart_title, date_span_text, filters_text)

                    # Layout (Legende unter der Grafik)
                    fig.update_layout(
                        title=plot_title,
                        legend=dict(orientation="h", yanchor="top", y=-0.2, xanchor="left", x=0),
                        margin=dict(l=40, r=20, t=60, b=150),
                        height=520,
                        plot_bgcolor="#eaf6ff",   # sehr helles Blau für Plotfläche
                    )

                    st.plotly_chart(fig, use_container_width=True)

                    html_fragments.append(fig.to_html(full_html=False, include_plotlyjs="cdn"))

                if not html_fragments:
                    st.warning("No charts generated (empty configuration).")

                if state["action"] == "Show in browser and save as HTML" and html_fragments:
                    html_doc = "<html><head><meta charset='utf-8'></head><body>" + "\n".join(html_fragments) + "</body></html>"
                    st.download_button("Download HTML", data=html_doc.encode("utf-8"), file_name="charts.html", mime="text/html")

        except Exception as e:
            st.error(f"Failed to generate charts: {e}")

## Hinweis zu Linecolors und doppelte Legende entfernt

# Run
# uv run streamlit run Excel-Chart_12.py
