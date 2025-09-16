# Streamlit-Seitenlayout auf 'wide' setzen

def safe_int(val):
    try:
        return int(val)
    except Exception:
        return None

def parse_cell_ref(cell_ref):
    # Converts Excel cell reference (e.g., 'B2') to (row, col) indices (0-based)
    import re
    match = re.match(r"([A-Za-z]+)([0-9]+)", cell_ref.strip())
    if not match:
        raise ValueError(f"Ungültige Zellreferenz: {cell_ref}")
    col_letters, row_num = match.groups()
    col = 0
    for char in col_letters.upper():
        col = col * 26 + (ord(char) - ord('A') + 1)
    return int(row_num) - 1, col - 1
# -*- coding: utf-8 -*-
# Streamlit-App: «Excel -> Charts»
# Erfüllt das Pflichtenheft aus "Text für Promt-Erstellung vereinfacht.docx"
# Sprache: Schweizer Hochdeutsch (de-CH)

import io
import re
import math


import pandas as pd
import streamlit as st
import plotly.graph_objects as go
import plotly.io as pio
import io
from datetime import datetime
from typing import Dict, List, Optional

# Streamlit-Seitenlayout auf 'wide' setzen
st.set_page_config(layout="wide")


def is_none_like(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip().lower() == "none")


def coerce_datetime(series: pd.Series) -> pd.Series:
    """Versucht, in Datetime umzuwandeln, ohne Fehler zu werfen."""
    try:
        return pd.to_datetime(series, errors="coerce", dayfirst=False)
    except Exception:
        return pd.to_datetime(series.astype(str), errors="coerce", dayfirst=False)


def build_plot_title(main_title: str,
                     chart_title: str,
                     start_dt: Optional[pd.Timestamp],
                     end_dt: Optional[pd.Timestamp],
                     filters_info: List[str]) -> str:
    date_bits = []
    if start_dt is not None:
        date_bits.append(start_dt.strftime("%Y-%m-%d"))
    if end_dt is not None:
        date_bits.append(end_dt.strftime("%Y-%m-%d"))
    date_part = " – ".join(date_bits) if date_bits else ""
    filt_part = " | ".join([f for f in filters_info if f])
    parts = [p for p in [main_title, chart_title, date_part, filt_part] if p]
    return " – ".join(parts)


COLOR_MAP = {
    "Y1_1": "red",
    "Y1_2": "green",
    "Y1_3": "blue",
    "Y1_4": "orange",
    "Y2_1": "black",
    "Y2_2": "violet",
}

# Reihenfolge/Definition der Chart-Input-Zeilen
ROW_ORDER = [
    "Title",
    "Y1_1", "Y1_2", "Y1_3", "Y1_4",
    "Y2_1", "Y2_2",
    "Y1_min", "Y1_max",
    "Y2_min", "Y2_max",
    "filter_1", "filter_1_min", "filter_1_max",
    "filter_2", "filter_2_min", "filter_2_max",
    "filter_3", "filter_3_min", "filter_3_max",
    "filter_4", "filter_4_min", "filter_4_max",
    "filter_text_1", "filter_value_1", "filter_text_2", "filter_value_2",
]

# -------------------------------
# Kopfbereich / Datei-Eingang
# -------------------------------

st.title("Excel -> Charts")

st.markdown(
    "_Hinweis: Bei Unklarheiten oder fehlenden Angaben zeigt die App eine klare Rückmeldung. "
    "Spalten-/Zeilenangaben sind 1-basiert (Excel-Format)._"
)

# Datei-Quelle wählen (Excel / CSV / TXT / Reset)
st.subheader("Browse File")
col_mode1, col_mode2, col_mode3, col_reset = st.columns(4)
mode = st.session_state.get("file_mode", "Excel")
with col_mode1:
    if st.button("Excel"):
        mode = "Excel"
with col_mode2:
    if st.button("CSV"):
        mode = "CSV"
with col_mode3:
    if st.button("TXT"):
        mode = "TXT"
with col_reset:
    if st.button("Reset", type="secondary"):
        st.session_state.clear()
        st.experimental_rerun()
st.session_state["file_mode"] = mode

uploaded_file = st.file_uploader(
    "Drag and drop file here oder über den Button auswählen",
    type=(["xlsx", "xls",  "xlsm"] if mode == "Excel" else (["csv"] if mode == "CSV" else ["txt", "csv", "dat", "log"])),
    accept_multiple_files=False,
    key="file_uploader_key",
)

if uploaded_file is not None:
    st.caption(f"Gewählte Datei: **{uploaded_file.name}**")

# CSV/TXT Trennzeichen-Einstellungen
sep = None
custom_sep = None
if mode in ("CSV", "TXT"):
    st.markdown("#### Column separator")
    sep_choice = st.selectbox(
        "Spalten-Trennzeichen (für «Text zu Spalte»)",
        options=["tabstop (default)", ";", ":", ",", "customised separator"],
        index=0,
    )
    if sep_choice == "tabstop (default)":
        sep = "\t"
    elif sep_choice in [";", ":", ","]:
        sep = sep_choice
    else:
        custom_sep = st.text_input("Eigenes Trennzeichen", value="")
        sep = custom_sep if custom_sep else None

# Sobald Eingabequelle feststeht, restliches GUI anzeigen
ready_for_details = False
df_raw = None
excel_sheets = []
selected_sheet = None

read_error = None

if uploaded_file is not None and (mode == "Excel" or (mode in ("CSV", "TXT") and sep is not None)):
    try:
        if mode == "Excel":
            xls = pd.ExcelFile(uploaded_file)
            excel_sheets = xls.sheet_names
            selected_sheet = st.selectbox("Sheet auswählen", options=excel_sheets, index=0)
            df_raw = xls.parse(selected_sheet, header=None)  # ohne Header, da Title_line später definiert wird
        else:
            # CSV/TXT mit frei wählbarem Separator
            data = uploaded_file.read()
            df_raw = pd.read_csv(io.BytesIO(data), sep=sep, header=None, engine="python")
        ready_for_details = True
    except Exception as e:
        read_error = str(e)

if read_error:
    st.error(f"Fehler beim Einlesen: {read_error}")

# -------------------------------
# Eingabefelder (nur wenn Quelle ok)
# -------------------------------
if ready_for_details and df_raw is not None and len(df_raw) > 0:
    st.markdown("### Eingabefenster")

    col_a, col_b, col_c, col_d = st.columns([1.2, 1, 1, 1])
    with col_a:
        main_title_cell = st.text_input(
            "«main_title» (Zelle in Excel, z. B. B2). Optional bei CSV/TXT.",
            value=st.session_state.get("main_title_cell", ""),
            placeholder="z. B. B2",
        )
    with col_b:
        title_line = st.text_input(
            "«Title_line» (Zeilennummer, 1-basiert) *erforderlich*",
            value=st.session_state.get("title_line", ""),
            placeholder="z. B. 1",
        )
    with col_c:
        data_start = st.text_input(
            "«Data_start» (Zeilennummer, 1-basiert) *erforderlich*",
            value=st.session_state.get("data_start", ""),
            placeholder="z. B. 2",
        )
    with col_d:
        data_end = st.text_input(
            "«Data_end» (Zeilennummer, 1-basiert, oder «All»)",
            value=st.session_state.get("data_end", "All"),
            placeholder="All oder z. B. 1000",
        )

    # State aktualisieren
    st.session_state["main_title_cell"] = main_title_cell
    st.session_state["title_line"] = title_line
    st.session_state["data_start"] = data_start
    st.session_state["data_end"] = data_end

    # Titelzeilen-Validierung und Vorschau der ersten 10 Spaltennamen
    headers_preview = []
    header_titles = []
    problems = []

    # Main Title aus Zelle (nur wenn Excel & Zelle angegeben)
    main_title_value = ""
    if mode == "Excel" and main_title_cell.strip():
        try:
            r, c = parse_cell_ref(main_title_cell)
            main_title_value = str(df_raw.iat[r, c])
        except Exception as e:
            # Nur Hinweis, keine Pflicht
            st.info(f"Hinweis: «main_title» Zelle ungültig oder leer. Die Angabe ist optional.")

    # Title_line / Data_start / Data_end prüfen
    tl = safe_int(title_line)
    ds = safe_int(data_start)
    de = None if (isinstance(data_end, str) and data_end.strip().lower() == "all") else safe_int(data_end)

    if tl is None or tl < 1:
        problems.append("«Title_line» muss gesetzt und ≥ 1 sein (Excel-Format).")
    if ds is None or ds < 1:
        problems.append("«Data_start» muss gesetzt und ≥ 1 sein (Excel-Format).")
    if de is not None and de < ds:
        problems.append("«Data_end» darf nicht kleiner als «Data_start» sein.")

    if not problems and tl is not None:
        # 1-basiert → 0-basiert
        header_row_idx = tl - 1
        if header_row_idx >= len(df_raw):
            problems.append("«Title_line» liegt ausserhalb des Datenbereichs.")
        else:
            header_row = df_raw.iloc[header_row_idx].astype(str).tolist()
            header_titles = [h if h.strip() else f"Spalte_{i+1}" for i, h in enumerate(header_row)]
            headers_preview = header_titles[:10]

    if headers_preview:
        st.caption("Erste 10 Titel aus der Titel-Zeile (zur Kontrolle):")
        st.code(", ".join(headers_preview), language="text")

    if problems:
        for p in problems:
            st.error(p)

    # Nur fortfahren, wenn alles Notwendige gesetzt
    can_proceed = len(problems) == 0 and len(header_titles) > 0
    chart_section_ready = False

    # Datenbereich schneiden
    df = None
    if can_proceed:
        start_idx = ds - 1  # 0-basiert inkl.
        if data_end.strip().lower() == "all":
            end_idx = len(df_raw)  # exklusiv
        else:
            end_idx = de
            end_idx = min(end_idx, len(df_raw))

        try:
            df = df_raw.iloc[start_idx:end_idx].copy()
            df.columns = header_titles[: df.shape[1]]
            chart_section_ready = True
        except Exception as e:
            st.error(f"Konnte Datenbereich mit Header nicht anwenden: {e}")
            chart_section_ready = False

        # ✅ Jetzt ausserhalb des try: weiterarbeiten – UI & Filter setzen
        if chart_section_ready:
            st.markdown("### Globaler Zeitfilter & X-Achsenwahl")

            col_xcol, col_start, col_end = st.columns([1.2, 1, 1])

            with col_xcol:
                        global_x_col = st.selectbox(
                            "X-Achsen-Spalte (Datum/Zeit)",
                            options=["None"] + header_titles,
                            index=0,
                            key="global_x_col_1"
                        )

            # Hole X-Spalte & prüfe
            x_filter_col = st.session_state.get("global_x_col_1", None)

            if x_filter_col and x_filter_col != "None" and x_filter_col in df.columns:
                df[x_filter_col] = coerce_datetime(df[x_filter_col])
                df = df.dropna(subset=[x_filter_col])
                col_min = df[x_filter_col].min().date()
                col_max = df[x_filter_col].max().date()
            else:
                x_filter_col = None
                col_min = datetime.today().date()
                col_max = datetime.today().date()

            with col_start:
                global_start_date = st.date_input(
                    "Globaler Start (Datum)",
                    value=col_min,
                    min_value=min(col_min, col_max),
                    max_value=max(col_min, col_max),
                    key="global_start_date"
                )

            with col_end:
                global_end_date = st.date_input(
                    "Globales Ende (Datum)",
                    value=col_max,
                    min_value=datetime(2010, 1, 1).date(),
                    max_value=datetime(2100, 1, 1).date(),
                    key="global_end_date"
                )

            # Filter anwenden
            x_start = st.session_state.get("global_start_date", None)
            x_end = st.session_state.get("global_end_date", None)

            if x_filter_col:
                if x_start:
                    df = df[df[x_filter_col] >= pd.Timestamp(x_start)]
                if x_end:
                    df = df[df[x_filter_col] <= pd.Timestamp(x_end)]


    # -------------------------------
    # Auswahltabelle „Chart inputs“
    # -------------------------------
        st.markdown("### Chart inputs")

        # Wenn df oder header_titles fehlen, setze Dummy-Werte (damit GUI trotzdem angezeigt wird)
        if df is None:
            df = pd.DataFrame()
        if not header_titles:
            header_titles = []

        # Chart-Konfiguration anzeigen, auch wenn Eingaben unvollständig sind
        chart_section_ready = True
        
    # ...existing code...

        col_exp, col_imp = st.columns(2)

        with col_exp:
            if st.button("Export inputs als CSV"):
                if "chart_inputs" in st.session_state:
                    cfg_df = st.session_state["chart_inputs"].copy()
                    meta = {
                        "selected_sheet": selected_sheet or "",
                        "main_title_cell": st.session_state.get("main_title_cell", ""),
                        "main_title_value": main_title_value,
                        "title_line": st.session_state.get("title_line", ""),
                        "data_start": st.session_state.get("data_start", ""),
                        "data_end": st.session_state.get("data_end", ""),
                        **st.session_state.get("extra_info", {}),
                    }
                                        # Erste Zeile als Metadaten (als Kommentar)
                    meta_row = pd.DataFrame([["#META"] + [f"{k}={v}" for k, v in meta.items()] + [""] * (cfg_df.shape[1] - len(meta) - 1)],
                                            columns=cfg_df.columns)
                    export_df = pd.concat([meta_row, cfg_df])
                    csv_data = export_df.to_csv(index=True)
                    st.download_button("CSV herunterladen", data=csv_data, file_name="chart_inputs_export.csv", mime="text/csv")
                else:
                    st.warning("Keine Eingaben zum Exportieren vorhanden.")

        with col_imp:
            imp_file = st.file_uploader("Importiere Konfiguration (CSV)", type=["csv"], key="import_csv")
            if imp_file is not None:
                try:
                    imported_df = pd.read_csv(imp_file, index_col=0)
                    meta_row = imported_df.iloc[0]
                    if meta_row[0] == "#META":
                        # Meta-Infos aus erster Zeile extrahieren
                        meta_vals = {}
                        for kv in meta_row[1:]:
                            if isinstance(kv, str) and "=" in kv:
                                key, val = kv.split("=", 1)
                                meta_vals[key] = val

                        for key in ["selected_sheet", "title_line", "data_start", "data_end", "main_title_cell"]:
                            if key in meta_vals:
                                st.session_state[key] = meta_vals[key]
                        st.session_state["extra_info"] = {k: v for k, v in meta_vals.items() if k.startswith("extra_info_")}
                        # Restliche Zeilen = chart_inputs
                        st.session_state["chart_inputs"] = imported_df.iloc[1:]
                        st.success("Konfiguration erfolgreich importiert. Bitte Seite neu laden oder Felder überprüfen.")
                    else:
                        st.error("CSV-Datei hat kein gültiges META-Format.")
                except Exception as e:
                    st.error(f"Fehler beim Importieren: {e}")

   
        st.info(
            "Grösse: **15 Spalten** (jede Spalte = ein Diagramm). "
            "Wähle in den Dropdowns Spaltentitel aus der Titel-Zeile. "
            "Nicht benötigte Felder bleiben «None». "
            "Die X-Achse ist stets eine Zeitachse (wird automatisch erkannt/konvertiert)."
        )

        # Vorlage-Tabelle 26 x 15 mit „None“
        NUM_CHARTS = 15
        chart_df = pd.DataFrame(
            [["None"] * NUM_CHARTS for _ in ROW_ORDER],
            index=ROW_ORDER,
            columns=[f"Chart_{i+1}" for i in range(NUM_CHARTS)],
        )

        # Falls schon eine Konfiguration bearbeitet wurde, wiederherstellen
        if "chart_inputs" in st.session_state:
            prev = st.session_state["chart_inputs"]
            try:
                # Nur übernehmen, wenn Dimensionen passen
                if list(prev.index) == ROW_ORDER and prev.shape[1] == NUM_CHARTS:
                    chart_df = prev.copy()
            except Exception:
                pass

        # Dropdown-Optionen für bestimmte Reihen
        dropdown_rows = {
            "Y1_1", "Y1_2", "Y1_3", "Y1_4", "Y2_1", "Y2_2",
            "filter_1", "filter_2", "filter_3", "filter_4",
            "filter_text_1", "filter_text_2",
        }
    # Die neuen Zeilen 'filter_value_1' und 'filter_value_2' sind Dropdowns mit Werten aus der gewählten Spalte
        value_rows = {"filter_value_1", "filter_value_2"}
        numeric_limit_rows = {
            "Y1_min", "Y1_max", "Y2_min", "Y2_max",
            "filter_1_min", "filter_1_max",
            "filter_2_min", "filter_2_max",
            "filter_3_min", "filter_3_max",
            "filter_4_min", "filter_4_max"
        }

        # Interaktive Bearbeitung: Wir rendern pro Zeile eine passende Eingabe
        edited_cols = {}
        
        # Möglichkeit: Nachträgliches Importieren einer gespeicherten Konfiguration (CSV)
        with st.expander("📥 Importiere gespeicherte Konfiguration (CSV)"):
            config_file = st.file_uploader("Wähle eine gespeicherte Konfigurations-CSV", type=["csv"], key="late_import_csv")
            if config_file is not None:
                try:
                    imported_df = pd.read_csv(config_file, index_col=0)
                    meta_row = imported_df.iloc[0]

                    if str(meta_row[0]).strip() == "#META":
                        # Metadaten extrahieren
                        meta_vals = {
                            kv.split("=")[0]: kv.split("=")[1]
                            for kv in meta_row[1:]
                            if isinstance(kv, str) and "=" in kv
                        }

                        # Wiederherstellen der Meta-Informationen
                        for key in ["title_line", "data_start", "data_end", "main_title_cell"]:
                            if key in meta_vals:
                                st.session_state[key] = meta_vals[key]

                        # Zusatzinfos (extra_info)
                        st.session_state["extra_info"] = {
                            k: v for k, v in meta_vals.items() if k.startswith("extra_info_")
                        }

                        # Setze die Dropdowns in den UI-State
                        for k, v in st.session_state["extra_info"].items():
                            st.session_state[k] = v

                        # chart_inputs (ohne die erste Zeile)
                        st.session_state["chart_inputs"] = imported_df.iloc[1:]
                        st.success("Konfiguration erfolgreich importiert. Bitte Felder prüfen oder Seite neu laden.")

                    else:
                        st.warning("Die CSV-Datei enthält keine gültige META-Zeile (erste Zeile fehlt oder ungültig).")

                except Exception as e:
                    st.error(f"Fehler beim Importieren der Konfiguration: {e}")

        
        with st.form("chart_inputs_form"):
            # Zwischenspeicher für die aktuelle Auswahl der Filter-Text-Spalten
            current_filter_text_1 = chart_df.loc["filter_text_1"].copy() if "filter_text_1" in chart_df.index else ["None"] * NUM_CHARTS
            current_filter_text_2 = chart_df.loc["filter_text_2"].copy() if "filter_text_2" in chart_df.index else ["None"] * NUM_CHARTS

            for row_name in ROW_ORDER:
                row = chart_df.loc[row_name].copy()
                cols = st.columns([3] + [3]*NUM_CHARTS)
                with cols[0]:
                    st.text_input("", value=row_name, disabled=True)
                for i, c in enumerate(chart_df.columns):
                    with cols[i+1]:
                        if row_name == "Title":
                            row[i] = st.text_input("", value=str(row[i]), key=f"title_{i}")
                        elif row_name in dropdown_rows:
                            current = str(row[i])
                            row[i] = st.selectbox(
                                "",
                                options=["None"] + header_titles,
                                index=(0 if current not in header_titles else header_titles.index(current) + 1),
                                key=f"{row_name}_{i}",
                            )
                        elif row_name in value_rows:
                            # Dynamisch: Hole die aktuelle Auswahl der zugehörigen Filter-Text-Spalte
                            filter_text_row = "filter_text_1" if row_name == "filter_value_1" else "filter_text_2"
                            # Die aktuelle Auswahl aus dem gerade bearbeiteten Formular (nicht aus chart_df!)
                            selected_col = None
                            if filter_text_row == "filter_text_1":
                                selected_col = current_filter_text_1[i] if i < len(current_filter_text_1) else "None"
                            else:
                                selected_col = current_filter_text_2[i] if i < len(current_filter_text_2) else "None"
                            options = ["None"]
                            if selected_col in df.columns:
                                unique_vals = df[selected_col].dropna().astype(str).unique().tolist()
                                options += sorted(unique_vals)
                            current_val = str(row[i])
                            index = options.index(current_val) if current_val in options else 0
                            row[i] = st.selectbox("", options=options, index=index, key=f"{row_name}_{i}")
                        elif row_name in numeric_limit_rows:
                            val = st.text_input("", value=str(row[i]), key=f"{row_name}_{i}")
                            row[i] = val
                        else:
                            row[i] = str(row[i])
                edited_cols[row_name] = row.tolist()

            submitted = st.form_submit_button("Übernehmen")
            if submitted:
                new_df = pd.DataFrame.from_dict(edited_cols, orient="index", columns=chart_df.columns)
                st.session_state["chart_inputs"] = new_df
                st.success("Eingaben übernommen.")

        # 4 Dropdowns für Zusatzinfos unter der Auswahltabelle
        st.markdown("#### Zusatz-Infos für Tooltip (Dropdowns)")
        extra_info_keys = ["extra_info_1", "extra_info_2", "extra_info_3", "extra_info_4"]
        extra_info = {}
        cols = st.columns(4)
        for i, key in enumerate(extra_info_keys):
            with cols[i]:
                # Vorbelegung aus Session-State (falls vorhanden)
                current_val = st.session_state.get(key, "None")
                options = ["None"] + header_titles
                index = options.index(current_val) if current_val in options else 0
                val = st.selectbox(f"Zusatzinfo_{i+1}", options=options, index=index, key=key)
                extra_info[key] = val
        st.session_state["extra_info"] = extra_info


        if "chart_inputs" in st.session_state:
            st.caption("Aktuelle Konfiguration (Kurzsicht):")
            # Zeige explizit die Reihenfolge und alle Zeilen inkl. filter_value_1/2
            df_preview = st.session_state["chart_inputs"].copy()
            # Falls Reihen fehlen, ergänzen
            for rn in ROW_ORDER:
                if rn not in df_preview.index:
                    df_preview.loc[rn] = ["None"] * df_preview.shape[1]
            df_preview = df_preview.loc[ROW_ORDER]
            st.dataframe(df_preview)

        st.divider()
        st.text_input("### Ausgabe (Charts erzeugen)")

        col_left, col_mid = st.columns([1, 2])
        with col_left:
            action = st.radio(
                "Aktion",
                options=["Nur im Browser anzeigen", "Im Browser anzeigen **und** als HTML speichern"],
                index=0,
            )

        if st.button("Create chart", type="primary"):
            if "chart_inputs" not in st.session_state:
                st.error("Keine Chart-Konfiguration vorhanden.")
            else:
                cfg = st.session_state["chart_inputs"].copy()

                # Validierung Basis
                errors = []

                # X-Spalte: muss gesetzt sein, sonst Chart überspringen
                charts_html: List[str] = []
                combined_filters_info: List[str] = []

                # Hilfsfunktion: Filter anwenden
                def apply_filters(df_in: pd.DataFrame, col: str, vmin, vmax):
                    dfo = df_in
                    if not is_none_like(col) and col in dfo.columns:
                        # numerisch erzwingen
                        ser = pd.to_numeric(dfo[col], errors="coerce")
                        if not is_none_like(vmin):
                            try:
                                vmin = float(vmin)
                                dfo = dfo[ser >= vmin]
                            except Exception:
                                pass
                        if not is_none_like(vmax):
                            try:
                                vmax = float(vmax)
                                dfo = dfo[ser <= vmax]
                            except Exception:
                                pass
                    return dfo

                # Globale X-Spalte und Datumsfilter anwenden
                x_filter_col = st.session_state.get("global_x_col_1", None)
                x_start = st.session_state.get("global_start_date", None)
                x_end = st.session_state.get("global_end_date", None)

                if x_filter_col and x_filter_col != "None" and x_filter_col in df.columns:
                    df[x_filter_col] = coerce_datetime(df[x_filter_col])
                    df = df.dropna(subset=[x_filter_col])
                    if x_start:
                        df = df[df[x_filter_col] >= pd.Timestamp(x_start)]
                    if x_end:
                        df = df[df[x_filter_col] <= pd.Timestamp(x_end)]

                
                # Iteriere über die 15 Charts (Spalten)
                for ci, chart_name in enumerate(cfg.columns):
                    col_cfg = cfg[chart_name].fillna("None").astype(str)

                    # Iteriere über die 15 Charts (Spalten)
                    for ci, chart_name in enumerate(cfg.columns):
                        col_cfg = cfg[chart_name].fillna("None").astype(str)

                        # ⏱️ X-Achsen-Spalte global anwenden
                        x_col = x_filter_col if x_filter_col and x_filter_col in df.columns else None
                        if not x_col or x_col not in df.columns:
                            continue  # Ohne gültige X-Spalte: Diagramm überspringen

                        # Daten kopieren & vorbereiten
                        dfx = df.copy()
                        dfx[x_col] = coerce_datetime(dfx[x_col])
                        dfx = dfx.dropna(subset=[x_col])
                        dfx = dfx.sort_values(by=x_col)
                        x_full = dfx[x_col]  # einheitlich für spätere .reindex()
                        dfx = dfx.set_index(x_col)

                        # Textfilter (optional – aktuell leer)
                        text_filters_desc = []
                        for tfi in [1, 2]:
                            t_col = col_cfg.get(f"filter_text_{tfi}", "None")
                            if not is_none_like(t_col) and t_col in dfx.columns:
                                # Placeholder für spätere Textfiltersuche
                                pass


                    # Da das Pflichtenheft für Textfilter nur die Spalte und nicht den Suchtext in der Tabelle vorsieht,
                    # führen wir *oben* zwei zusätzliche freie Eingaben ein – hier greifen wir sie aus session_state:
                # Ende for – wir müssen jedoch die Suchtexte einholen, bevor wir Charts bauen.

                # Die globalen Textfilter-Felder werden entfernt, da die Eingabe jetzt pro Grafik erfolgt.

                # Jetzt Charts erzeugen
                charts_html = []
                for ci, chart_name in enumerate(cfg.columns):
                    col_cfg = cfg[chart_name].fillna("None").astype(str)

                    # Spalte komplett leer? → weiter
                    if all(is_none_like(v) or v.strip() == "" for v in col_cfg.tolist()):
                        continue

                    x_col = x_filter_col if x_filter_col and x_filter_col in df.columns else None
                    x_full = df[x_col] if x_col in df.columns else None
                    if x_full is None or x_full.empty:
                        continue
                    if is_none_like(x_col) or x_col not in df.columns:
                        continue
                    if not x_col:
                        continue  # Ohne gültige X-Spalte → skip

                    dfx = df.copy()
                    dfx[x_col] = coerce_datetime(dfx[x_col])
                    dfx = dfx.dropna(subset=[x_col])
                    dfx = dfx.sort_values(by=x_col)

                    # Numerische Filter 1..4
                    filters_info_bits = []
                    for fi in [1, 2, 3, 4]:
                        fcol = col_cfg.get(f"filter_{fi}", "None")
                        fmin = col_cfg.get(f"filter_{fi}_min", "None")
                        fmax = col_cfg.get(f"filter_{fi}_max", "None")
                        if not is_none_like(fcol) and fcol in dfx.columns:
                            before = len(dfx)
                            dfx = apply_filters(dfx, fcol, fmin, fmax)
                            after = len(dfx)
                            if not is_none_like(fmin) or not is_none_like(fmax):
                                filters_info_bits.append(
                                    f"{fcol}: {('min='+str(fmin)) if not is_none_like(fmin) else ''} "
                                    f"{('max='+str(fmax)) if not is_none_like(fmax) else ''}".strip()
                                )

                    # Textfilter 1..2 (exakt)
                    for tfi in [1, 2]:
                        tcol = col_cfg.get(f"filter_text_{tfi}", "None")
                        tval = col_cfg.get(f"filter_value_{tfi}", "None")
                        if not is_none_like(tcol) and tcol in dfx.columns and not is_none_like(tval) and tval.strip() != "":
                            dfx = dfx[dfx[tcol].astype(str) == tval.strip()]
                            filters_info_bits.append(f"{tcol} = '{tval.strip()}'")

                    # Y-Achsen-Auswahl
                    y1_cols = [c for c in [col_cfg.get("Y1_1", "None"),
                                           col_cfg.get("Y1_2", "None"),
                                           col_cfg.get("Y1_3", "None"),
                                           col_cfg.get("Y1_4", "None")] if (not is_none_like(c) and c in df.columns)]
                    y2_cols = [c for c in [col_cfg.get("Y2_1", "None"),
                                           col_cfg.get("Y2_2", "None")] if (not is_none_like(c) and c in df.columns)]

                    if len(y1_cols) == 0 and len(y2_cols) == 0:
                        # Nichts zu plotten
                        continue

                    # Figur mit Sekundärachse bei Bedarf
                    fig = go.Figure()

                    # Primäre (Y1) Serien
                    for idx, key_name in enumerate(["Y1_1", "Y1_2", "Y1_3", "Y1_4"]):
                        ycol = col_cfg.get(key_name, "None")
                        if is_none_like(ycol) or ycol not in df.columns:
                            continue
                        color = COLOR_MAP[key_name]
                        # Linienname aus Titelzeile
                        line_name = ycol
                        # Y-Werte auf vollen X-Bereich reindexieren
                        y_vals = pd.to_numeric(dfx[ycol], errors="coerce").reindex(x_full.index)
                        # Tooltip/hovertext: Wert, Linienname, Zusatzinfos
                        hovertext = []
                        extra_info = st.session_state.get("extra_info", {})
                        for idx_x in x_full.index:
                            info_vals = []
                            # Wert und Linienname (erste Zeile)
                            y_val = y_vals.loc[idx_x] if idx_x in y_vals.index else ""
                            info_vals.append(f"{line_name}: {y_val}")
                            # X-Wert (zweite Zeile, als Datum/Zeit aus der X-Spalte)
                            try:
                                x_val = x_full.loc[idx_x] if idx_x in x_full.index else idx_x
                                if hasattr(x_val, 'strftime'):
                                    x_str = x_val.strftime('%Y-%m-%d %H:%M:%S')
                                else:
                                    x_str = str(x_val)
                            except Exception:
                                x_str = str(x_val)
                            info_vals.append(f"Datum/Zeit: {x_str}")
                            # Zusatzinfos
                            for k in ["extra_info_1", "extra_info_2", "extra_info_3", "extra_info_4"]:
                                colname = extra_info.get(k, None)
                                if colname and colname != "None" and colname in df.columns:
                                    val = str(df.loc[idx_x, colname]) if idx_x in df.index else ""
                                    info_vals.append(f"{colname}: {val}")
                            hovertext.append("<br>".join(info_vals))
                        fig.add_trace(
                            go.Scatter(
                                x=x_full,
                                y=y_vals,
                                mode="lines",
                                name=line_name,
                                line=dict(color=color),
                                yaxis="y1",
                                hovertext=hovertext,
                                hoverinfo="text",
                            )
                        )

                    # Sekundäre (Y2) Serien
                    has_y2 = len(y2_cols) > 0
                    for key_name in ["Y2_1", "Y2_2"]:
                        ycol = col_cfg.get(key_name, "None")
                        if is_none_like(ycol) or ycol not in df.columns:
                            continue
                        color = COLOR_MAP[key_name]
                        line_name = ycol
                        y_vals = pd.to_numeric(dfx[ycol], errors="coerce").reindex(x_full.index)
                        hovertext = []
                        extra_info = st.session_state.get("extra_info", {})
                        for idx_x in x_full.index:
                            info_vals = []
                            # Wert und Linienname (erste Zeile)
                            y_val = y_vals.loc[idx_x] if idx_x in y_vals.index else ""
                            info_vals.append(f"{line_name}: {y_val}")
                            # X-Wert (zweite Zeile, als Datum/Zeit aus der X-Spalte)
                            try:
                                x_val = x_full.loc[idx_x] if idx_x in x_full.index else idx_x
                                if hasattr(x_val, 'strftime'):
                                    x_str = x_val.strftime('%Y-%m-%d %H:%M:%S')
                                else:
                                    x_str = str(x_val)
                            except Exception:
                                x_str = str(x_val)
                            info_vals.append(f"Datum/Zeit: {x_str}")
                            for k in ["extra_info_1", "extra_info_2", "extra_info_3", "extra_info_4"]:
                                colname = extra_info.get(k, None)
                                if colname and colname != "None" and colname in df.columns:
                                    val = str(df.loc[idx_x, colname]) if idx_x in df.index else ""
                                    info_vals.append(f"{colname}: {val}")
                            hovertext.append("<br>".join(info_vals))
                        fig.add_trace(
                            go.Scatter(
                                x=x_full,
                                y=y_vals,
                                mode="lines",
                                name=line_name,
                                line=dict(color=color),
                                yaxis="y2" if has_y2 else "y1",
                                hovertext=hovertext,
                                hoverinfo="text",
                            )
                        )

                    # Achsenbeschriftungen
                    y1_label = " / ".join([c for c in y1_cols]) if y1_cols else ""
                    y2_label = " / ".join([c for c in y2_cols]) if y2_cols else ""

                    # Y-Min/Max
                    def parse_float(v):
                        if is_none_like(v):
                            return None
                        try:
                            return float(v)
                        except Exception:
                            return None

                    y1_min = parse_float(col_cfg.get("Y1_min", "None"))
                    y1_max = parse_float(col_cfg.get("Y1_max", "None"))
                    y2_min = parse_float(col_cfg.get("Y2_min", "None"))
                    y2_max = parse_float(col_cfg.get("Y2_max", "None"))

                    layout = dict(
                        xaxis=dict(
                            title=x_col,
                            type="date",
                            gridcolor="#000000"  # Farbe der vertikalen Linien
                        ),
                        yaxis=dict(
                            title=y1_label if y1_label else None,
                            rangemode="tozero",
                            gridcolor="#000000",  # Farbe der horizontalen Linien
                            zeroline=True,
                            zerolinecolor="#000000"
                        ),

                        legend=dict(orientation="h"),
                        margin=dict(l=60, r=60, t=60, b=40),
                        template="plotly_white",
                        height=900,
                        width=2000,
                        plot_bgcolor="#eaf7fc",   # Hintergrund der Zeichenfläche
                    )
                    if has_y2:
                        layout["yaxis2"] = dict(
                            title=y2_label if y2_label else None,
                            overlaying="y",
                            side="right",
                            rangemode="tozero",
                            gridcolor="#9C9B9B",  # Farbe der horizontalen Linien Sekundärachse
                            zeroline=True,
                            zerolinecolor="#000000"
                        )
                        if y2_min is not None or y2_max is not None:
                            layout["yaxis2"]["range"] = [
                                y2_min if y2_min is not None else None,
                                y2_max if y2_max is not None else None,
                            ]

                    fig.update_layout(**layout)

                    # Y1-Bereich korrekt auf yaxis setzen
                    if y1_min is not None or y1_max is not None:
                        fig.update_layout(
                            yaxis=dict(
                                range=[
                                    y1_min if y1_min is not None else None,
                                    y1_max if y1_max is not None else None
                                ],
                                title=y1_label if y1_label else None,
                                rangemode="tozero",
                                gridcolor="#000000",
                                zeroline=True,
                                zerolinecolor="#000000"
                            )
                        )

                    # Y2-Bereich nur setzen, wenn Sekundärachse vorhanden
                    if has_y2 and (y2_min is not None or y2_max is not None):
                        fig.update_layout(
                            yaxis2=dict(
                                range=[
                                    y2_min if y2_min is not None else None,
                                    y2_max if y2_max is not None else None
                                ],
                                title=y2_label if y2_label else None,
                                overlaying="y",
                                side="right",
                                rangemode="tozero",
                                gridcolor="#9C9B9B",
                                zeroline=True,
                                zerolinecolor="#000000"
                            )
                        )


                    # Titel
                    # Start/Ende für Titel (aus gefilterten Daten)
                    start_dt = dfx[x_col].min() if not dfx.empty else None
                    end_dt = dfx[x_col].max() if not dfx.empty else None
                    chart_title_free = col_cfg.get("Title", "None")
                    chart_title_free = "" if is_none_like(chart_title_free) else str(chart_title_free).strip()
                    composed_title = build_plot_title(
                        (main_title_value or "main title"),
                        (chart_title_free or chart_name),
                        start_dt, end_dt,
                        filters_info_bits
                    )
                    fig.update_layout(title=composed_title)

                    # HTML für einzelnen Chart
                    charts_html.append(pio.to_html(fig, include_plotlyjs=False, full_html=False))

                if len(charts_html) == 0:
                    st.warning("Es wurden keine Diagramme erzeugt (prüfe X/Y-Auswahl und Filter).")
                else:
                    # Kombiniere alle Charts in ein Dokument
                    doc_title = f"Charts – {(main_title_value or 'main title')}"
                    full_html = f"""<!DOCTYPE html>
<html lang="de">
<head>
<meta charset="utf-8" />
<title>{doc_title}</title>
<script src="https://cdn.plot.ly/plotly-2.32.0.min.js"></script>
<style>
body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Helvetica Neue', Arial, 'Noto Sans', 'Liberation Sans', sans-serif; margin: 16px; }}
.chart-block {{ margin: 60px 0; }}
h1 {{ font-size: 22px; }}
</style>
</head>
<body>
<h1>{doc_title}</h1>
{"".join(f'<div class="chart-block">{h}</div>' for h in charts_html)}
</body>
</html>"""

                    # Sofort im Browser (Streamlit) anzeigen
                    st.success("HTML-Dokument erzeugt.")
                    st.download_button(
                        label="HTML herunterladen",
                        data=full_html.encode("utf-8"),
                        file_name="charts_output.html",
                        mime="text/html",
                    )
                    st.markdown("**Vorschau:**")
                    st.components.v1.html(full_html, height=min(900, 500 + 320 * min(2, len(charts_html))), scrolling=True)

        # Hinweis zu Farben / Spalte W
        st.info(
            "Linienfarben: Y1_1=Rot, Y1_2=Grün, Y1_3=Blau, Y1_4=Orange, Y2_1=Schwarz, Y2_2=Violett. "
            "Eine erwähnte «Spalte W» ist nicht spezifiziert; sobald definiert, kann die Farbregel erweitert werden."
        )

# Streamlit run vereinfacht_7.py