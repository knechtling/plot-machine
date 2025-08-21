import dash
from dash import html, dcc, Input, Output, State, callback, MATCH, ALL

import base64
import io
import uuid
from typing import Dict, List, Tuple

import pandas as pd
import plotly.graph_objects as go
from plot_config import modebar_config
from dash.exceptions import PreventUpdate

# Optional imports for Excel parsing
try:
    import openpyxl  # for .xlsx
    from openpyxl.utils.exceptions import InvalidFileException as OpenpyxlInvalidFile
except Exception:  # pragma: no cover - environment may not have openpyxl yet
    openpyxl = None
    class OpenpyxlInvalidFile(Exception):
        pass

try:
    import xlrd  # for .xls
except Exception:  # pragma: no cover - environment may not have xlrd yet
    xlrd = None

# Minimal styling via Bootstrap CDN (no dash-bootstrap-components dependency needed)
external_stylesheets = [
    "https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css",
]

app = dash.Dash(__name__, external_stylesheets=external_stylesheets)
app.title = "Plot Machine"

# Reusable alert factory

def _alert(message: str, level: str = "warning") -> html.Div:
    level = level if level in {"primary", "secondary", "success", "danger", "warning", "info", "light", "dark"} else "warning"
    return html.Div(message, className=f"alert alert-{level}")

# Constants
MAX_TOTAL_BYTES = 100 * 1024 * 1024  # 100 MB
ALLOWED_EXTS = {".xls", ".xlsx"}
# Global color palette for per-sheet coloring
PALETTE = [
    "#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd",
    "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf",
]

# Core layout scaffold. Callbacks will populate file-containers dynamically.
app.layout = html.Div(
    [
        html.H1("Plot-Machine", className="mb-4"),
        dcc.Upload(
            id="uploader",
            multiple=True,
            accept=".xls,.xlsx",
            children=html.Div([
                html.Div("Excel-Dateien hierher ziehen oder zum Auswählen klicken", className="fw-semibold"),
                html.Small("Akzeptiert: .xls, .xlsx", className="text-muted")
            ], className="text-center"),
            className=(
                "d-flex flex-column align-items-center justify-content-center "
                "border border-secondary-subtle rounded p-4 mb-4 bg-light"
            ),
            style={"minHeight": "120px", "cursor": "pointer"},
        ),
        # This container will be populated dynamically with one sub-div per workbook
        # Each sub-div should include:
        #  - checklist of sheets
        #  - axis-title inputs
        #  - style controls
        #  - SVG export button
        #  - dcc.Graph(id=f"graph-<file_uid>")
        html.Div(id="file-containers", className="vstack gap-4"),

        # Store raw bytes of uploaded files in memory
        dcc.Store(id="stored-files", data={}, storage_type="memory"),

        # Store descriptors for UI generation (name, uid, sheet names)
        dcc.Store(id="workbook-descriptors", data=[], storage_type="memory"),

        # Global alerts to surface user-friendly messages
        html.Div(id="global-alert"),

        # Persist user axis titles across sessions (localStorage)
        dcc.Store(id="axis-prefs", data={"x": "", "y": ""}, storage_type="local"),
        # Persist last selected PNG export preset across sessions (localStorage)
        dcc.Store(id="png-preset", data="1080p@2x", storage_type="local"),

        # Button to save current axis titles into localStorage
        html.Div([
            html.Button("Achsentitel speichern", id="save-axis", className="btn btn-sm btn-secondary")
        ], className="mb-3"),
    ],
    className="container py-4",
)

# Utility functions

def _split_data_url(data_url: str) -> Tuple[str, str]:
    """Split a data URL into (header, b64payload)."""
    if not data_url:
        return "", ""
    if "," not in data_url:
        return "", data_url
    header, b64data = data_url.split(",", 1)
    return header, b64data


def _get_ext(filename: str) -> str:
    filename = filename or ""
    dot = filename.rfind(".")
    return filename[dot:].lower() if dot != -1 else ""


def _safe_decode_base64(b64data: str) -> bytes:
    try:
        return base64.b64decode(b64data)
    except Exception as e:  # noqa: BLE001
        raise ValueError("Unable to decode uploaded file (invalid base64).") from e


def _sheet_names_from_bytes(file_bytes: bytes, ext: str) -> List[str]:
    """Return sheet names using openpyxl (.xlsx) or xlrd (.xls)."""
    if ext == ".xlsx":
        if openpyxl is None:
            raise RuntimeError(".xlsx support requires openpyxl to be installed.")
        try:
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
            try:
                return list(wb.sheetnames)
            finally:
                wb.close()
        except OpenpyxlInvalidFile as e:
            raise ValueError("The .xlsx file appears to be invalid or corrupted.") from e
        except Exception as e:  # noqa: BLE001
            raise ValueError("Failed to read .xlsx workbook. Please check the file.") from e
    elif ext == ".xls":
        if xlrd is None:
            raise RuntimeError(".xls support requires xlrd to be installed.")
        try:
            book = xlrd.open_workbook(file_contents=file_bytes)
            return [sheet.name for sheet in book.sheets()]
        except xlrd.biffh.XLRDError as e:
            raise ValueError("The .xls file appears to be invalid or corrupted.") from e
        except Exception as e:  # noqa: BLE001
            raise ValueError("Failed to read .xls workbook. Please check the file.") from e
    else:
        raise ValueError("Unsupported file extension.")


# Callback: handle file upload & in-memory storage
@callback(
    Output("stored-files", "data"),
    Output("workbook-descriptors", "data"),
    Output("global-alert", "children"),
    Input("uploader", "contents"),
    State("uploader", "filename"),
    State("stored-files", "data"),
    State("workbook-descriptors", "data"),
    prevent_initial_call=True,
)
def handle_upload(contents_list, filenames, stored_files: Dict[str, dict], existing_descriptors):
    """
    Process each uploaded file:
      1) verify extension
      2) ensure cumulative size ≤ 25 MB
      3) base64 decode bytes
      4) save into stored-files dict keyed by a generated UID
    Return: list of workbook descriptors: [{name, uid, sheets}]
    Surface user-friendly alerts on exceptions.
    """
    alerts: List[str] = []
    # Start from existing descriptors to support multiple file uploads across batches
    descriptors: List[Dict] = list(existing_descriptors or [])

    if not contents_list or not filenames:
        # Nothing new: do not disturb existing UI or alerts
        return stored_files or {}, dash.no_update, dash.no_update

    # Normalize incoming to lists
    if not isinstance(contents_list, (list, tuple)):
        contents_list = [contents_list]
    if not isinstance(filenames, (list, tuple)):
        filenames = [filenames]

    stored_files = stored_files or {}

    # Current total size
    current_total = sum(meta.get("size", 0) for meta in stored_files.values())

    for content, fname in zip(contents_list, filenames):
        ext = _get_ext(fname)
        if ext not in ALLOWED_EXTS:
            alerts.append(f"Übersprungen '{fname}': nicht unterstützte Erweiterung '{ext}'. Erlaubt: .xls, .xlsx.")
            continue

        header, b64data = _split_data_url(content or "")
        if not b64data:
            alerts.append(f"Übersprungen '{fname}': keine Dateidaten empfangen.")
            continue

        try:
            file_bytes = _safe_decode_base64(b64data)
        except ValueError as e:
            alerts.append(f"Übersprungen '{fname}': {e}")
            continue

        # Enforce cumulative size limit
        new_total = current_total + len(file_bytes)
        if new_total > MAX_TOTAL_BYTES:
            allowed_mb = MAX_TOTAL_BYTES / (1024 * 1024)
            alerts.append(
                f"Übersprungen '{fname}': Datei zu groß. Gesamt-Uploads würden das Limit von {allowed_mb:.0f} MB überschreiten."
            )
            continue

        # Parse sheet names, catch parsing errors and surface user-friendly alerts
        try:
            sheets = _sheet_names_from_bytes(file_bytes, ext)
        except Exception as e:
            alerts.append(f"Skipped '{fname}': {e}")
            continue

        # Accept file: generate UID and store base64 payload in memory store
        uid = uuid.uuid4().hex
        stored_files[uid] = {
            "name": fname,
            "ext": ext,
            "size": len(file_bytes),
            # Store as base64 to keep dcc.Store JSON-serializable; exclude data URL header
            "b64": base64.b64encode(file_bytes).decode("ascii"),
        }
        current_total += len(file_bytes)

        descriptors.append({
            "name": fname,
            "uid": uid,
            "sheets": sheets,
        })

    # Build global alert if any issues were encountered
    global_alert = dash.no_update
    if alerts:
        # Join multi-line message into bullet-like string
        message = "\n".join(alerts)
        global_alert = _alert(message, level="warning")

    return stored_files, descriptors, global_alert


# ----- UI generation per workbook (Pattern-Matching IDs) -----

def _build_workbook_block(descriptor: Dict, png_preset: str | None = None) -> html.Div:
    name = descriptor.get("name", "(unnamed)")
    uid = descriptor.get("uid")
    sheets = descriptor.get("sheets", []) or []
    first_sheet = sheets[0] if sheets else None

    # Discrete palettes to avoid extra dependencies (e.g., dash_daq)
    color_options = (
        [{"label": "Automatisch (pro Blatt)", "value": "auto"}]
        + [
            {"label": label, "value": value}
            for label, value in [
                ("Blau", "#1f77b4"),
                ("Orange", "#ff7f0e"),
                ("Grün", "#2ca02c"),
                ("Rot", "#d62728"),
                ("Lila", "#9467bd"),
                ("Braun", "#8c564b"),
                ("Pink", "#e377c2"),
                ("Grau", "#7f7f7f"),
                ("Oliv", "#bcbd22"),
                ("Cyan", "#17becf"),
            ]
        ]
    )

    line_style_options = [
        {"label": "Durchgezogen", "value": "solid"},
        {"label": "Gestrichelt", "value": "dash"},
        {"label": "Gepunktet", "value": "dot"},
        {"label": "Strich-Punkt", "value": "dashdot"},
    ]

    return html.Div(
        [
            # Hidden store to hold parsed sheet data for this workbook
            dcc.Store(id={"type": "parsed-sheets", "uid": uid}, data=[]),
            html.H4(name, className="mb-3"),
            html.Div(
                [
                    html.Div(
                        [
                            html.Label("Blätter", className="form-label"),
                            dcc.Checklist(
                                id={"type": "sheet-select", "uid": uid},
                                options=[{"label": s, "value": s} for s in sheets],
                                value=[first_sheet] if first_sheet else [],
                                inputClassName="form-check-input",
                                labelClassName="form-check-label me-3",
                                className="d-flex flex-wrap gap-3",
                            ),
                        ],
                        className="col-md-12 col-lg-6 mb-3",
                    ),
                    html.Div(
                        [
                            html.Label("Achsentitel", className="form-label"),
                            html.Div(
                                [
                                    dcc.Input(
                                        id={"type": "axis-x", "uid": uid},
                                        type="text",
                                        placeholder="X-Achsentitel",
                                        className="form-control me-2",
                                        debounce=True,
                                    ),
                                    dcc.Input(
                                        id={"type": "axis-y", "uid": uid},
                                        type="text",
                                        placeholder="Y-Achsentitel",
                                        className="form-control",
                                        debounce=True,
                                    ),
                                ],
                                className="d-flex",
                            ),
                        ],
                        className="col-md-12 col-lg-6 mb-3",
                    ),
                ],
                className="row",
            ),
            # Per-workbook alert area
            html.Div(id={"type": "alert", "uid": uid}),
            html.Div(
                [
                    html.Div(
                        [
                            html.Label("Linienstil", className="form-label"),
                            dcc.Dropdown(
                                id={"type": "line-style", "uid": uid},
                                options=line_style_options,
                                value="solid",
                                clearable=False,
                                className="",
                            ),
                        ],
                        className="col-sm-6 col-md-4 mb-3",
                    ),
                    html.Div(
                        [
                            html.Label("Farbe", className="form-label"),
                            dcc.Dropdown(
                                id={"type": "color", "uid": uid},
                                options=color_options,
                                value="auto",
                                clearable=False,
                            ),
                        ],
                        className="col-sm-6 col-md-4 mb-3",
                    ),
                    html.Div(
                        [
                            html.Label("Marker", className="form-label d-block"),
                            dcc.Checklist(
                                id={"type": "markers", "uid": uid},
                                options=[{"label": "Marker anzeigen", "value": "markers"}],
                                value=[],
                                inputClassName="form-check-input",
                                labelClassName="form-check-label",
                                className="",
                            ),
                        ],
                        className="col-sm-6 col-md-4 mb-3",
                    ),
                    html.Div(
                        [
                            html.Label("PNG-Größe", className="form-label"),
                            dcc.Dropdown(
                                id={"type": "png-size", "uid": uid},
                                options=[
                                    {"label": "800×600 @1x (SD)", "value": "800x600@1x"},
                                    {"label": "1280×720 @1.5x (HD)", "value": "1280x720@1.5x"},
                                    {"label": "1600×900 @2x (HD+)", "value": "1600x900@2x"},
                                    {"label": "1920×1080 @2x (FHD)", "value": "1080p@2x"},
                                    {"label": "2560×1440 @2x (QHD)", "value": "1440p@2x"},
                                    {"label": "3840×2160 @2x (4K)", "value": "2160p@2x"},
                                ],
                                value=(png_preset or None),
                                placeholder="Voreinstellung wählen (Standard: 1080p@2x)",
                                clearable=True,
                            ),
                        ],
                        className="col-sm-6 col-md-4 mb-3",
                    ),
                    html.Div(
                        [
                            html.Label("X-Achse Δ (dtick)", className="form-label"),
                            dcc.Input(
                                id={"type": "x-dtick", "uid": uid},
                                type="number",
                                min=0,
                                step=0.1,
                                value=5,
                                className="form-control",
                            ),
                        ],
                        className="col-sm-6 col-md-4 mb-3",
                    ),
                    html.Div(
                        [
                            html.Label("Y-Achse Δ (dtick)", className="form-label"),
                            dcc.Input(
                                id={"type": "y-dtick", "uid": uid},
                                type="number",
                                min=0,
                                step=0.1,
                                value=0.5,
                                className="form-control",
                            ),
                        ],
                        className="col-sm-6 col-md-4 mb-3",
                    ),
                ],
                className="row",
            ),
            dcc.Graph(
                id={"type": "graph", "uid": uid},
                config=modebar_config(filename_prefix=f"graph-{uid}"),
                figure=go.Figure(),
            ),
        ],
        className="border rounded p-3 bg-white",
    )


@callback(
    Output("file-containers", "children"),
    Input("workbook-descriptors", "data"),
    State("png-preset", "data"),
)
def build_file_containers(descriptors: List[Dict], png_preset):
    if not descriptors:
        return []
    # Ensure stable order by name for user experience
    try:
        descriptors = sorted(descriptors, key=lambda d: d.get("name", ""))
    except Exception:
        pass
    return [_build_workbook_block(d, png_preset) for d in descriptors]


# ----- Parse selected sheets to DataFrames and store numeric series -----
@callback(
    Output({"type": "parsed-sheets", "uid": MATCH}, "data"),
    Output({"type": "alert", "uid": MATCH}, "children"),
    Input("stored-files", "data"),
    Input({"type": "sheet-select", "uid": MATCH}, "value"),
)
def parse_selected_sheets(stored_files: Dict[str, dict], selected_sheets: List[str]):
    """
    For the workbook identified by the MATCHed uid, parse the selected sheet names into
    numeric x/y series using pandas.read_excel and return a list of dicts:
      [{"sheet": str, "x": list[float], "y": list[float]}, ...]

    Rules:
      - Choose engine by file extension (.xlsx -> openpyxl, .xls -> xlrd)
      - Read only the first two columns efficiently (usecols=[0,1])
      - Coerce to numeric (errors='coerce') and drop rows with NaNs in either column
      - Limit to ~20k rows efficiently
    """
    # Resolve which uid we are handling from the triggered id
    ctx = dash.callback_context
    if not ctx or not ctx.inputs_list:
        return [], dash.no_update

    # Pattern-matching id is in the Output; Dash provides it in ctx.outputs_list[0]["id"]
    try:
        out_id = ctx.outputs_list[0]["id"]  # type: ignore[index]
        uid = out_id.get("uid")
    except Exception:
        uid = None

    if not uid or not stored_files:
        return [], dash.no_update

    meta = stored_files.get(uid) or {}
    b64 = meta.get("b64")
    ext = meta.get("ext", "").lower()

    if not b64 or not selected_sheets:
        return [], dash.no_update

    try:
        file_bytes = base64.b64decode(b64)
    except Exception:
        return dash.no_update, _alert("Datei konnte zum Parsen nicht dekodiert werden.", level="danger")

    # Choose pandas engine based on extension
    if ext == ".xlsx":
        engine = "openpyxl"
    elif ext == ".xls":
        engine = "xlrd"
    else:
        # Unsupported ext should have been filtered earlier
        return dash.no_update, _alert("Nicht unterstützter Dateityp ausgewählt.", level="warning")

    # Prepare a single BytesIO buffer to reuse per sheet
    # Note: must reset pointer before each read_excel call
    results: List[Dict] = []
    sheet_errors: List[str] = []
    for sheet in (selected_sheets or []):
        try:
            bio = io.BytesIO(file_bytes)
            df = pd.read_excel(
                bio,
                sheet_name=sheet,
                engine=engine,
                usecols=[0, 1],
                nrows=20000,  # efficiently cap to ~20k rows
            )
        except Exception:
            sheet_errors.append(f"Fehler beim Lesen des Blatts: '{sheet}' konnte nicht geparst werden.")
            continue

        if df is None or df.empty or df.shape[1] < 2:
            sheet_errors.append(f"Fehler beim Lesen des Blatts: '{sheet}' enthält unzureichende Daten.")
            continue

        x = pd.to_numeric(df.iloc[:, 0], errors="coerce")
        y = pd.to_numeric(df.iloc[:, 1], errors="coerce")
        mask = x.notna() & y.notna()
        if not mask.any():
            sheet_errors.append(f"Nicht-numerische Daten: '{sheet}' enthält keine numerischen Paare in den ersten zwei Spalten.")
            continue
        x_vals = x[mask]
        y_vals = y[mask]

        # Enforce the limit again post-cleaning to be safe
        if len(x_vals) > 20000:
            x_vals = x_vals.iloc[:20000]
            y_vals = y_vals.iloc[:20000]

        results.append({
            "sheet": str(sheet),
            "x": x_vals.tolist(),
            "y": y_vals.tolist(),
        })

    if sheet_errors and not results:
        # Do not overwrite prior valid data; notify user
        return dash.no_update, _alert("\n".join(sheet_errors), level="warning")

    # No critical issues; clear alert area
    return results, (None if not sheet_errors else _alert("\n".join(sheet_errors), level="warning"))


# ----- Build Plotly Figure (Scattergl) from parsed data and style controls -----
def _build_figure_from_params(parsed_series, line_style, color, markers_opt, x_title, y_title) -> go.Figure:
    # Defaults
    x_title = (x_title or "").strip() or "Column 1"
    y_title = (y_title or "").strip() or "Column 2"
    line_style = line_style or "solid"
    color_choice = (color or "auto")
    show_markers = isinstance(markers_opt, (list, tuple)) and ("markers" in markers_opt)
    mode = "lines+markers" if show_markers else "lines"

    fig = go.Figure()

    # Add one Scattergl trace per selected sheet, overlay on shared axes
    for idx, item in enumerate(parsed_series or []):
        x = item.get("x") if isinstance(item, dict) else None
        y = item.get("y") if isinstance(item, dict) else None
        name = item.get("sheet") if isinstance(item, dict) else None
        if not x or not y:
            continue
        # Stable trace uid enables Plotly to restyle without full redraws
        trace_uid = f"{name}" if name else None
        # Per-trace color assignment
        trace_color = PALETTE[idx % len(PALETTE)] if color_choice == "auto" else color_choice
        fig.add_trace(
            go.Scattergl(
                x=x,
                y=y,
                mode=mode,
                name=name or "",
                line=dict(color=trace_color, dash=line_style, width=2),
                marker=dict(color=trace_color, size=6),
                hovertemplate="%{x}<br>%{y}<extra>%{fullData.name}</extra>",
                uid=trace_uid,
            )
        )

    # Axes and layout
    fig.update_xaxes(
        title=x_title,
        rangeslider_visible=True,
        showspikes=True,
        spikemode="across+marker",
        spikethickness=1,
    )
    fig.update_yaxes(
        title=y_title,
        showspikes=True,
        spikemode="across+marker",
        spikethickness=1,
    )
    fig.update_layout(
        hovermode="x unified",
        dragmode="zoom",
        legend=dict(orientation="h", y=1.02, x=0),
        margin=dict(l=60, r=20, t=40, b=60),
        uirevision="keep",
        paper_bgcolor="white",
        plot_bgcolor="white",
    )

    # If no traces, still show axes with titles
    if not fig.data:
        fig.add_trace(go.Scattergl(x=[], y=[], mode=mode, line=dict(color=color_choice if color_choice != "auto" else "#1f77b4", dash=line_style), uid="empty"))

    return fig


@callback(
    Output({"type": "graph", "uid": MATCH}, "figure"),
    Output({"type": "graph", "uid": MATCH}, "config"),
    Input({"type": "parsed-sheets", "uid": MATCH}, "data"),
    Input({"type": "line-style", "uid": MATCH}, "value"),
    Input({"type": "color", "uid": MATCH}, "value"),
    Input({"type": "markers", "uid": MATCH}, "value"),
    Input({"type": "axis-x", "uid": MATCH}, "value"),
    Input({"type": "axis-y", "uid": MATCH}, "value"),
    Input({"type": "png-size", "uid": MATCH}, "value"),
    Input({"type": "x-dtick", "uid": MATCH}, "value"),
    Input({"type": "y-dtick", "uid": MATCH}, "value"),
    State("png-preset", "data"),
)
def build_figure(parsed_series, line_style, color, markers_opt, x_title, y_title, png_size_value, x_dtick, y_dtick, stored_preset):
    try:
        fig = _build_figure_from_params(parsed_series, line_style, color, markers_opt, x_title, y_title)
        # Determine uid from callback context to set a meaningful filename prefix
        ctx = dash.callback_context
        try:
            out_id = ctx.outputs_list[0]["id"]  # type: ignore[index]
            uid = out_id.get("uid")
        except Exception:
            uid = None
        filename_prefix = f"graph-{uid}" if uid else "graph"

        # Resolve preset, falling back to stored value, then default
        preset = png_size_value or stored_preset or "1080p@2x"
        def preset_to_whs(p):
            mapping = {
                "800x600@1x": (800, 600, 1.0),
                "1280x720@1.5x": (1280, 720, 1.5),
                "1600x900@2x": (1600, 900, 2.0),
                "1080p@2x": (1920, 1080, 2.0),
                "1440p@2x": (2560, 1440, 2.0),
                "2160p@2x": (3840, 2160, 2.0),
            }
            return mapping.get(p, (1920, 1080, 2.0))
        w, h, s = preset_to_whs(preset)

        # Apply axis dtick with sensible defaults
        try:
            xd = float(x_dtick) if x_dtick is not None and float(x_dtick) > 0 else 5.0
        except Exception:
            xd = 5.0
        try:
            yd = float(y_dtick) if y_dtick is not None and float(y_dtick) > 0 else 0.5
        except Exception:
            yd = 0.5
        fig.update_xaxes(dtick=xd)
        fig.update_yaxes(dtick=yd)

        return fig, modebar_config(filename_prefix=filename_prefix, width=w, height=h, scale=s)
    except Exception:
        return dash.no_update, dash.no_update


# ----- Persist axis titles to localStorage and hydrate inputs -----
@callback(
    Output("axis-prefs", "data"),
    Input("save-axis", "n_clicks"),
    State({"type": "axis-x", "uid": ALL}, "value"),
    State({"type": "axis-y", "uid": ALL}, "value"),
    State("axis-prefs", "data"),
    prevent_initial_call=True,
)
def save_axis_prefs(n_clicks, x_vals, y_vals, stored):
    stored = stored or {"x": "", "y": ""}
    def pick_first_nonempty(values, fallback):
        for v in values or []:
            if isinstance(v, str) and v.strip():
                return v
        return fallback
    return {
        "x": pick_first_nonempty(x_vals, stored.get("x", "")),
        "y": pick_first_nonempty(y_vals, stored.get("y", "")),
    }


@callback(
    Output({"type": "axis-x", "uid": ALL}, "value"),
    Output({"type": "axis-y", "uid": ALL}, "value"),
    Input("axis-prefs", "data"),
    State({"type": "axis-x", "uid": ALL}, "value"),
    State({"type": "axis-y", "uid": ALL}, "value"),
)
def hydrate_axis_inputs(prefs, x_vals, y_vals):
    prefs = prefs or {"x": "", "y": ""}
    # Only apply stored values where current is empty/None
    def apply(values, pref):
        out = []
        for v in values or []:
            if isinstance(v, str) and v.strip():
                out.append(v)
            else:
                out.append(pref)
        return out
    return apply(x_vals, prefs.get("x", "")), apply(y_vals, prefs.get("y", ""))

# Persist last selected preset whenever any dropdown changes
@callback(
    Output("png-preset", "data"),
    Input({"type": "png-size", "uid": ALL}, "value"),
    State("png-preset", "data"),
)
def save_png_preset(values, stored):
    # Pick the last non-empty value from the list of dropdown values
    for v in reversed(values or []):
        if v:
            return v
    return stored or "1080p@2x"

# Expose server for deployment (e.g., gunicorn)
server = app.server

if __name__ == "__main__":
    app.run(debug=True)

