from __future__ import annotations

import html
import json
import math
import re
from pathlib import Path

import pandas as pd
from docx import Document


BASE_DIR = Path(__file__).resolve().parent
SOURCE_DIR = BASE_DIR.parent
XLSX_PATH = SOURCE_DIR / "ESTADO DE PLANES DE ACONDICIONAMIENTO TERRITORIAL (PAT).xlsx"
DOCX_PATH = SOURCE_DIR / "ESTADO DE PLANES DE ACONDICIONAMIENTO TERRITORIAL (PAT).docx"
OUTPUT_DIR = BASE_DIR
DATA_DIR = BASE_DIR / "data"
CSV_PATH = DATA_DIR / "pat_clean.csv"
HTML_PATH = BASE_DIR / "index.html"


STATUS_ORDER = [
    "Vigente Act.",
    "Vigente Des.",
    "Elaboración S/A.T.",
    "Culminado",
    "Aprobado con AC/RA",
    "Sin Registro",
    "Sin dato",
]

STATUS_COLORS = {
    "Vigente Act.": "#4F8F7B",
    "Vigente Des.": "#C58A4A",
    "Elaboración S/A.T.": "#6E86A6",
    "Culminado": "#8C7A6B",
    "Aprobado con AC/RA": "#47566A",
    "Sin Registro": "#B9C1C8",
    "Sin dato": "#D7DCE0",
}

THEME = {
    "bg": "#ffffff",
    "panel": "#ffffff",
    "panel_soft": "#F6F4EF",
    "text": "#1F2933",
    "muted": "#65717C",
    "line": "#E7E1D8",
    "accent": "#4F8F7B",
    "accent_2": "#6E86A6",
    "accent_3": "#C58A4A",
}


def clean_columns(columns: list[str]) -> list[str]:
    cleaned = []
    for col in columns:
        text = str(col).replace("\n", " ").replace("\r", " ").strip()
        text = re.sub(r"\s+", " ", text)
        cleaned.append(text)
    return cleaned


def json_default(value):
    if pd.isna(value):
        return None
    if hasattr(value, "item"):
        try:
            return value.item()
        except Exception:
            pass
    if isinstance(value, (pd.Timestamp,)):
        return value.isoformat()
    return str(value)


def format_number(value, decimals=0):
    if pd.isna(value):
        return ""
    if decimals:
        return f"{float(value):,.{decimals}f}"
    return f"{int(round(float(value))):,}"


def slugify(text: str) -> str:
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_") or "item"


def parse_vigency(value):
    if pd.isna(value):
        return pd.NA, pd.NA, pd.NA
    match = re.match(r"^\s*(\d{4})-(\d{4})\s*$", str(value))
    if not match:
        return pd.NA, pd.NA, pd.NA
    start, end = map(int, match.groups())
    return start, end, end - start


def load_sources():
    raw_df = pd.read_excel(XLSX_PATH)
    raw_df.columns = clean_columns(list(raw_df.columns))
    raw_df = raw_df[raw_df["NOMB_DEP"].notna()].copy()

    # Standardize and preserve the main analytical fields.
    raw_df["ESTADO"] = raw_df["ESTADO"].fillna("Sin dato").astype(str).str.strip()
    raw_df["AÑO_PAT"] = pd.to_numeric(raw_df["AÑO_PAT"], errors="coerce").astype("Int64")
    raw_df["AREA_Has"] = pd.to_numeric(raw_df["AREA_Has"], errors="coerce")
    raw_df["POB_2017"] = pd.to_numeric(raw_df["POB_2017"], errors="coerce").astype("Int64")
    raw_df["MVCS"] = pd.to_numeric(raw_df["MVCS"], errors="coerce").fillna(0).astype("Int64")
    raw_df["MUNIC"] = pd.to_numeric(raw_df["MUNIC"], errors="coerce").fillna(0).astype("Int64")
    raw_df["IDPROV"] = pd.to_numeric(raw_df["IDPROV"], errors="coerce").astype("Int64")
    raw_df["CODIGO ENTIDAD"] = pd.to_numeric(raw_df["CODIGO ENTIDAD"], errors="coerce").astype("Int64")
    raw_df["ID"] = pd.to_numeric(raw_df["ID"], errors="coerce").astype("Int64")

    vig_data = raw_df["VIGENC_PAT"].apply(parse_vigency)
    raw_df["VIG_START"] = vig_data.apply(lambda x: x[0]).astype("Int64")
    raw_df["VIG_END"] = vig_data.apply(lambda x: x[1]).astype("Int64")
    raw_df["VIG_DUR"] = vig_data.apply(lambda x: x[2]).astype("Int64")

    # Preserve a readable code version for display.
    raw_df["IDPROV_CODIGO"] = raw_df["IDPROV"].apply(
        lambda x: f"{int(x):04d}" if pd.notna(x) else ""
    )

    dict_rows = extract_dictionary()
    return raw_df, dict_rows


def extract_dictionary():
    doc = Document(DOCX_PATH)
    rows = []
    for table in doc.tables:
        for i, row in enumerate(table.rows):
            cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
            if i == 0:
                continue
            if len(cells) >= 3 and cells[0]:
                rows.append(
                    {
                        "atributo": cells[0],
                        "descripcion": cells[1],
                        "formato": cells[2],
                    }
                )
    return rows


def build_charts(df: pd.DataFrame):
    status_counts = df["ESTADO"].value_counts().reindex(STATUS_ORDER, fill_value=0)
    status_counts = status_counts[status_counts > 0]

    # Chart 1: status donut
    chart_status_donut = {
        "data": [
            {
                "type": "pie",
                "labels": status_counts.index.tolist(),
                "values": status_counts.values.tolist(),
                "hole": 0.58,
                "sort": False,
                "direction": "clockwise",
                "textinfo": "label+percent",
                "textposition": "inside",
                "marker": {
                    "colors": [STATUS_COLORS.get(x, "#99aabb") for x in status_counts.index]
                },
                "hovertemplate": "<b>%{label}</b><br>Registros: %{value}<br>%{percent}<extra></extra>",
            }
        ],
        "layout": {
            "margin": {"l": 10, "r": 10, "t": 15, "b": 10},
            "showlegend": True,
            "legend": {"orientation": "h", "y": -0.05, "x": 0},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
        },
    }

    # Chart 2: assistance flags
    flag_counts = pd.DataFrame(
        {
            "campo": ["MVCS", "MUNIC"],
            "Sí": [df["MVCS"].fillna(0).eq(1).sum(), df["MUNIC"].fillna(0).eq(1).sum()],
            "No": [df["MVCS"].fillna(0).ne(1).sum(), df["MUNIC"].fillna(0).ne(1).sum()],
        }
    )
    chart_flags = {
        "data": [
            {
                "type": "bar",
                "x": flag_counts["campo"].tolist(),
                "y": flag_counts["Sí"].tolist(),
                "name": "Sí",
                "marker": {"color": THEME["accent"]},
                "hovertemplate": "<b>%{x}</b><br>Sí: %{y}<extra></extra>",
            },
            {
                "type": "bar",
                "x": flag_counts["campo"].tolist(),
                "y": flag_counts["No"].tolist(),
                "name": "No",
                "marker": {"color": "#D7DCE0"},
                "hovertemplate": "<b>%{x}</b><br>No: %{y}<extra></extra>",
            },
        ],
        "layout": {
            "barmode": "group",
            "margin": {"l": 30, "r": 10, "t": 10, "b": 40},
            "yaxis": {"title": "Registros", "gridcolor": "#edf2f7"},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
        },
    }

    # Chart 3: area box by status
    box_traces = []
    for status in [x for x in STATUS_ORDER if x in df["ESTADO"].unique()]:
        subset = df.loc[df["ESTADO"] == status, "AREA_Has"].dropna()
        if subset.empty:
            continue
        box_traces.append(
            {
                "type": "box",
                "name": status,
                "y": subset.tolist(),
                "boxpoints": "outliers",
                "marker": {"color": STATUS_COLORS.get(status, "#8899aa")},
                "line": {"color": STATUS_COLORS.get(status, "#8899aa")},
                "hovertemplate": "<b>%{fullData.name}</b><br>Área: %{y:,.0f} has<extra></extra>",
            }
        )
    chart_area_box = {
        "data": box_traces,
        "layout": {
            "margin": {"l": 40, "r": 10, "t": 10, "b": 50},
            "yaxis": {"title": "Área (hectáreas)", "gridcolor": "#edf2f7"},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
            "boxmode": "group",
        },
    }

    # Chart 4: departments by volume
    dept_counts = df["NOMB_DEP"].value_counts()
    chart_dept_bar = {
        "data": [
            {
                "type": "bar",
                "orientation": "h",
                "y": dept_counts.index.tolist()[::-1],
                "x": dept_counts.values.tolist()[::-1],
                "marker": {"color": THEME["accent_2"]},
                "hovertemplate": "<b>%{y}</b><br>Registros: %{x}<extra></extra>",
            }
        ],
        "layout": {
            "margin": {"l": 120, "r": 20, "t": 10, "b": 35},
            "xaxis": {"title": "Registros", "gridcolor": "#edf2f7"},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
        },
    }

    # Chart 5: stacked status by top departments
    top_departments = dept_counts.head(10).index.tolist()
    stacked_rows = (
        df[df["NOMB_DEP"].isin(top_departments)]
        .groupby(["NOMB_DEP", "ESTADO"])
        .size()
        .unstack(fill_value=0)
        .reindex(top_departments)
        .fillna(0)
    )
    stacked_traces = []
    for status in [x for x in STATUS_ORDER if x in stacked_rows.columns]:
        stacked_traces.append(
            {
                "type": "bar",
                "x": stacked_rows.index.tolist(),
                "y": stacked_rows[status].tolist(),
                "name": status,
                "marker": {"color": STATUS_COLORS.get(status, "#8899aa")},
                "hovertemplate": "<b>%{x}</b><br>Status: " + status + "<br>Registros: %{y}<extra></extra>",
            }
        )
    chart_stacked = {
        "data": stacked_traces,
        "layout": {
            "barmode": "stack",
            "margin": {"l": 35, "r": 10, "t": 10, "b": 90},
            "yaxis": {"title": "Registros", "gridcolor": "#edf2f7"},
            "xaxis": {"tickangle": -25},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
            "legend": {"orientation": "h", "y": 1.05, "x": 0},
        },
    }

    # Chart 6: timeline by approval year
    year_counts = (
        df["AÑO_PAT"]
        .dropna()
        .astype(int)
        .value_counts()
        .sort_index()
    )
    chart_years = {
        "data": [
            {
                "type": "bar",
                "x": year_counts.index.tolist(),
                "y": year_counts.values.tolist(),
                "marker": {"color": THEME["accent_2"]},
                "text": year_counts.values.tolist(),
                "textposition": "outside",
                "hovertemplate": "<b>%{x}</b><br>Registros: %{y}<extra></extra>",
            }
        ],
        "layout": {
            "margin": {"l": 40, "r": 10, "t": 10, "b": 55},
            "xaxis": {"title": "Año", "dtick": 1},
            "yaxis": {"title": "Registros", "gridcolor": "#edf2f7"},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
        },
    }

    # Chart 7: vigency start/end
    vig_start = (
        df["VIG_START"]
        .dropna()
        .astype(int)
        .value_counts()
        .sort_index()
    )
    vig_end = (
        df["VIG_END"]
        .dropna()
        .astype(int)
        .value_counts()
        .sort_index()
    )
    chart_vigency = {
        "data": [
            {
                "type": "bar",
                "x": vig_start.index.tolist(),
                "y": vig_start.values.tolist(),
                "name": "Inicio",
                "marker": {"color": THEME["accent"]},
                "hovertemplate": "<b>Inicio %{x}</b><br>Registros: %{y}<extra></extra>",
            },
            {
                "type": "bar",
                "x": vig_end.index.tolist(),
                "y": vig_end.values.tolist(),
                "name": "Fin",
                "marker": {"color": THEME["accent_3"]},
                "hovertemplate": "<b>Fin %{x}</b><br>Registros: %{y}<extra></extra>",
            },
        ],
        "layout": {
            "barmode": "group",
            "margin": {"l": 35, "r": 10, "t": 10, "b": 55},
            "xaxis": {"title": "Año", "dtick": 1},
            "yaxis": {"title": "Registros", "gridcolor": "#edf2f7"},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
            "legend": {"orientation": "h", "y": 1.08, "x": 0},
        },
    }

    # Chart 8: area vs population scatter
    scatter_traces = []
    for status in [x for x in STATUS_ORDER if x in df["ESTADO"].unique()]:
        subset = df[(df["ESTADO"] == status) & df["AREA_Has"].notna() & df["POB_2017"].notna()]
        if subset.empty:
            continue
        scatter_traces.append(
            {
                "type": "scatter",
                "mode": "markers",
                "name": status,
                "x": subset["AREA_Has"].tolist(),
                "y": subset["POB_2017"].astype(int).tolist(),
                "text": subset["NOMB_DEP"].tolist(),
                "customdata": subset["NOMB_PROV"].tolist(),
                "marker": {
                    "size": 10,
                    "opacity": 0.78,
                    "color": STATUS_COLORS.get(status, "#8899aa"),
                    "line": {"width": 0.5, "color": "#ffffff"},
                },
                "hovertemplate": "<b>%{text}</b><br>%{customdata}<br>Área: %{x:,.0f} has<br>Población: %{y:,.0f}<extra></extra>",
            }
        )
    chart_scatter = {
        "data": scatter_traces,
        "layout": {
            "margin": {"l": 55, "r": 10, "t": 10, "b": 55},
            "xaxis": {"title": "Área (has)", "type": "log", "gridcolor": "#edf2f7"},
            "yaxis": {"title": "Población 2017", "type": "log", "gridcolor": "#edf2f7"},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
            "legend": {"orientation": "h", "y": 1.05, "x": 0},
        },
    }

    # Chart 9: hierarchical treemap
    root_id = "root"
    ids = [root_id]
    labels = ["PAT"]
    parents = [""]
    values = [int(len(df))]
    node_colors = [THEME["accent_2"]]

    for dept, dept_df in df.groupby("NOMB_DEP"):
        dept_id = f"dept_{slugify(dept)}"
        dept_total = int(len(dept_df))
        ids.append(dept_id)
        labels.append(dept)
        parents.append(root_id)
        values.append(dept_total)
        node_colors.append("#DDE7E2")

        for status, count in dept_df["ESTADO"].value_counts().items():
            status_id = f"{dept_id}_{slugify(status)}"
            ids.append(status_id)
            labels.append(status)
            parents.append(dept_id)
            values.append(int(count))
            node_colors.append(STATUS_COLORS.get(status, THEME["muted"]))

    chart_treemap = {
        "data": [
            {
                "type": "treemap",
                "ids": ids,
                "labels": labels,
                "parents": parents,
                "values": values,
                "branchvalues": "total",
                "textinfo": "label+value",
                "hovertemplate": "<b>%{label}</b><br>Registros: %{value}<extra></extra>",
                "marker": {
                    "colors": node_colors,
                    "line": {"width": 1, "color": "#ffffff"},
                },
                "pathbar": {"visible": False},
            }
        ],
        "layout": {
            "margin": {"l": 10, "r": 10, "t": 10, "b": 10},
            "paper_bgcolor": "rgba(0,0,0,0)",
            "plot_bgcolor": "rgba(0,0,0,0)",
            "font": {"family": "Manrope, sans-serif", "color": THEME["text"]},
        },
    }

    return {
        "status_donut": chart_status_donut,
        "flags": chart_flags,
        "area_box": chart_area_box,
        "dept_bar": chart_dept_bar,
        "stacked_departments": chart_stacked,
        "timeline_years": chart_years,
        "vigency": chart_vigency,
        "scatter": chart_scatter,
        "treemap": chart_treemap,
    }


def summary_cards(df: pd.DataFrame):
    total_records = len(df)
    departments = int(df["NOMB_DEP"].nunique())
    units = int(df["NOMB_PROV"].nunique())
    with_year = int(df["AÑO_PAT"].notna().sum())
    with_vigency = int(df["VIG_END"].notna().sum())
    active = int((df["ESTADO"] == "Vigente Act.").sum())
    no_record = int((df["ESTADO"] == "Sin Registro").sum())

    top_status = df["ESTADO"].value_counts().idxmax()
    top_status_count = int(df["ESTADO"].value_counts().max())
    top_year = int(df["AÑO_PAT"].dropna().astype(int).value_counts().idxmax()) if with_year else ""
    top_vigency = (
        df["VIGENC_PAT"].dropna().astype(str).value_counts().idxmax()
        if with_vigency
        else ""
    )

    return [
        {"label": "Registros analizados", "value": f"{total_records:,}", "note": "ámbitos territoriales"},
        {"label": "Departamentos", "value": f"{departments}", "note": "cobertura nacional"},
        {"label": "Planes vigentes", "value": f"{active:,}", "note": f"{active / total_records:.1%} del total"},
        {"label": "Sin registro", "value": f"{no_record:,}", "note": f"{no_record / total_records:.1%} del total"},
        {"label": "Con año de aprobación", "value": f"{with_year:,}", "note": f"{with_year / total_records:.1%} del total"},
        {"label": "Vigencia más frecuente", "value": f"{top_vigency}", "note": "periodo modal"},
    ]


def build_insights(df: pd.DataFrame):
    total = len(df)
    status_counts = df["ESTADO"].value_counts()
    pct_no = 100 * status_counts.get("Sin Registro", 0) / total
    pct_active = 100 * status_counts.get("Vigente Act.", 0) / total
    with_year = int(df["AÑO_PAT"].notna().sum())
    with_vigency = int(df["VIG_END"].notna().sum())
    peak_year = int(df["AÑO_PAT"].dropna().astype(int).value_counts().idxmax()) if with_year else None
    peak_year_count = int(df["AÑO_PAT"].dropna().astype(int).value_counts().max()) if with_year else 0
    modal_vigency = df["VIGENC_PAT"].dropna().astype(str).value_counts().idxmax() if with_vigency else ""
    modal_vigency_count = int(df["VIGENC_PAT"].dropna().astype(str).value_counts().max()) if with_vigency else 0

    return [
        f"El estado más frecuente es <strong>Sin Registro</strong>, con {status_counts.get('Sin Registro', 0)} casos ({pct_no:.1f}%).",
        f"<strong>Vigente Act.</strong> reúne {status_counts.get('Vigente Act.', 0)} registros ({pct_active:.1f}%), por encima de <strong>Elaboración S/A.T.</strong>.",
        f"Solo {with_year} filas tienen año de PAT y {with_vigency} muestran un rango de vigencia explícito, así que la lectura temporal conviene hacerla con cuidado.",
        f"El año con más registros es <strong>{peak_year}</strong> ({peak_year_count} casos) y la vigencia modal es <strong>{modal_vigency}</strong> ({modal_vigency_count} casos).",
        "Las variables de área y población están muy sesgadas; por eso el diagrama de dispersión usa escala logarítmica en ambos ejes.",
    ]


def render_table(df: pd.DataFrame) -> str:
    cols = [
        ("ID", "ID"),
        ("Departamento", "NOMB_DEP"),
        ("Provincia", "NOMB_PROV"),
        ("Año PAT", "AÑO_PAT"),
        ("Vigencia", "VIGENC_PAT"),
        ("Inicio", "VIG_START"),
        ("Fin", "VIG_END"),
        ("Duración", "VIG_DUR"),
        ("Estado", "ESTADO"),
        ("Área (has)", "AREA_Has"),
        ("Población 2017", "POB_2017"),
        ("MVCS", "MVCS"),
        ("MUNIC", "MUNIC"),
    ]

    thead = "".join(f"<th>{html.escape(label)}</th>" for label, _ in cols)
    rows_html = []
    for _, row in df.iterrows():
        cells = []
        for label, key in cols:
            value = row.get(key, "")
            order_value = ""
            display = ""

            if key in {"MVCS", "MUNIC"}:
                yes_flag = pd.notna(value) and int(value) == 1
                display = "Sí" if yes_flag else "No"
                order_value = "1" if yes_flag else "0"
            elif key in {"AREA_Has"}:
                display = format_number(value, 1)
                order_value = "" if pd.isna(value) else f"{float(value):.1f}"
            elif key in {"POB_2017", "AÑO_PAT", "VIG_START", "VIG_END", "VIG_DUR", "ID"}:
                display = "" if pd.isna(value) else f"{int(value):,}"
                order_value = "" if pd.isna(value) else str(int(value))
            else:
                display = "" if pd.isna(value) else str(value)
                order_value = display

            display = html.escape(display)
            order_attr = f' data-order="{html.escape(order_value)}"' if order_value != "" else ""
            cells.append(f"<td{order_attr}>{display}</td>")
        rows_html.append(f"<tr>{''.join(cells)}</tr>")

    return f"""
    <table id="pat-table" class="display nowrap" style="width:100%">
      <thead><tr>{thead}</tr></thead>
      <tbody>
        {''.join(rows_html)}
      </tbody>
    </table>
    """


def render_dictionary_table(rows) -> str:
    thead = "<tr><th>Atributo</th><th>Descripción</th><th>Formato</th></tr>"
    body_rows = []
    for item in rows:
        body_rows.append(
            "<tr>"
            f"<td>{html.escape(item['atributo'])}</td>"
            f"<td>{html.escape(item['descripcion'])}</td>"
            f"<td>{html.escape(item['formato'])}</td>"
            "</tr>"
        )
    return f"""
    <table class="dict-table">
      <thead>{thead}</thead>
      <tbody>{''.join(body_rows)}</tbody>
    </table>
    """


def render_summary_cards(cards):
    items = []
    for card in cards:
        items.append(
            f"""
            <article class="metric-card">
              <div class="metric-label">{html.escape(card['label'])}</div>
              <div class="metric-value">{html.escape(card['value'])}</div>
              <div class="metric-note">{html.escape(card['note'])}</div>
            </article>
            """
        )
    return "\n".join(items)


def render_insights(insights):
    return "\n".join(f"<li>{insight}</li>" for insight in insights)


def render_chart_cards():
    card_specs = [
        {"id": "status_donut", "title": "Estado de los planes", "subtitle": "Distribución general de la situación registrada.", "span": "span-12"},
        {"id": "flags", "title": "Modalidad de asistencia", "subtitle": "Participación del MVCS y de los gobiernos locales.", "span": "span-12"},
        {"id": "area_box", "title": "Escala territorial", "subtitle": "Área provincial según estado del plan.", "span": "span-12"},
        {"id": "dept_bar", "title": "Cobertura por departamento", "subtitle": "Volumen de registros en cada departamento.", "span": "span-12"},
        {"id": "stacked_departments", "title": "Composición territorial", "subtitle": "Estado de los planes en los departamentos con mayor presencia.", "span": "span-12"},
        {"id": "timeline_years", "title": "Años de aprobación", "subtitle": "Concentración temporal de los planes registrados.", "span": "span-12"},
        {"id": "vigency", "title": "Horizonte de vigencia", "subtitle": "Años de inicio y fin de los periodos declarados.", "span": "span-12"},
        {"id": "scatter", "title": "Área y población", "subtitle": "Relación entre escala territorial y población censal 2017.", "span": "span-12"},
        {"id": "treemap", "title": "Lectura jerárquica", "subtitle": "Departamentos y estados en una vista de composición.", "span": "span-12"},
    ]
    blocks = []
    for spec in card_specs:
        blocks.append(
            f"""
            <article class="chart-card {spec['span']}">
              <div class="chart-header">
                <div>
                  <h3>{html.escape(spec['title'])}</h3>
                  <p>{html.escape(spec['subtitle'])}</p>
                </div>
              </div>
              <div id="{spec['id']}" class="plot-container"></div>
            </article>
            """
        )
    return "\n".join(blocks)


def build_page():
    df, dict_rows = load_sources()
    charts = build_charts(df)
    cards = summary_cards(df)
    insights = build_insights(df)

    # Keep a clean CSV next to the landing page.
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    df.to_csv(CSV_PATH, index=False, encoding="utf-8-sig")

    chart_specs_json = json.dumps(charts, ensure_ascii=False, default=json_default)
    summary_cards_html = render_summary_cards(cards)
    chart_cards_html = render_chart_cards()
    insights_html = render_insights(insights)
    table_html = render_table(
        df[
            [
                "ID",
                "NOMB_DEP",
                "NOMB_PROV",
                "AÑO_PAT",
                "VIGENC_PAT",
                "VIG_START",
                "VIG_END",
                "VIG_DUR",
                "ESTADO",
                "AREA_Has",
                "POB_2017",
                "MVCS",
                "MUNIC",
            ]
        ].copy()
    )
    dictionary_html = render_dictionary_table(dict_rows)

    total_records = len(df)
    departments = df["NOMB_DEP"].nunique()
    with_year = int(df["AÑO_PAT"].notna().sum())
    with_vigency = int(df["VIG_END"].notna().sum())
    year_peak = int(df["AÑO_PAT"].dropna().astype(int).value_counts().idxmax()) if with_year else ""
    status_counts = df["ESTADO"].value_counts()
    active = int(status_counts.get("Vigente Act.", 0))
    no_record = int(status_counts.get("Sin Registro", 0))
    source_name = "INEI-RENAMU / MVCS-DGPRVU"

    html_page = f"""
<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Estado de Planes de Acondicionamiento Territorial (PAT)</title>
  <meta name="theme-color" content="{THEME['accent']}" />
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700;800&display=swap" rel="stylesheet">
  <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css">
  <link rel="stylesheet" href="https://cdn.datatables.net/1.13.8/css/jquery.dataTables.min.css">
  <style>
    :root {{
      --bg: {THEME['bg']};
      --panel: {THEME['panel']};
      --panel-soft: {THEME['panel_soft']};
      --text: {THEME['text']};
      --muted: {THEME['muted']};
      --line: {THEME['line']};
      --accent: {THEME['accent']};
      --accent-2: {THEME['accent_2']};
      --accent-3: {THEME['accent_3']};
      --shadow: 0 18px 50px rgba(16, 32, 51, 0.08);
      --radius: 24px;
    }}
    * {{ box-sizing: border-box; }}
    html {{ scroll-behavior: smooth; }}
    body {{
      margin: 0;
      font-family: "Manrope", system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: #fff;
      color: var(--text);
    }}
    a {{ color: inherit; }}
    .page {{
      max-width: 1400px;
      margin: 0 auto;
      padding: 36px 28px 56px;
    }}
    .hero {{
      position: relative;
      padding: 28px 0 34px;
      color: var(--text);
      background: #fff;
      margin-bottom: 20px;
    }}
    .hero::after {{
      display: none;
    }}
    .hero-inner {{
      position: relative;
      z-index: 1;
      display: grid;
      grid-template-columns: 1.1fr 0.9fr;
      gap: 42px;
      align-items: end;
    }}
    .eyebrow {{
      display: inline-flex;
      align-items: center;
      gap: 10px;
      font-size: 0.85rem;
      text-transform: uppercase;
      letter-spacing: 0.12em;
      color: var(--accent);
      margin-bottom: 14px;
    }}
    .hero h1 {{
      margin: 0 0 14px;
      max-width: 18ch;
      font-size: 4.2rem;
      line-height: 1.02;
      font-weight: 800;
    }}
    .hero p {{
      margin: 0 0 18px;
      max-width: 64ch;
      color: var(--muted);
      font-size: 1.08rem;
      line-height: 1.65;
    }}
    .hero-actions {{
      display: none;
    }}
    .hero-actions .btn {{
      border-radius: 999px;
      padding: 11px 16px;
      font-weight: 700;
      border: none;
    }}
    .btn-light-accent {{
      background: #fff;
      color: var(--text);
    }}
    .btn-outline-light-accent {{
      background: rgba(255, 255, 255, 0.08);
      color: #fff;
      border: 1px solid rgba(255, 255, 255, 0.22);
    }}
    .hero-note {{
      background: var(--panel-soft);
      border-radius: 10px;
      padding: 24px;
    }}
    .hero-note .label {{
      font-size: 0.82rem;
      letter-spacing: 0.1em;
      text-transform: uppercase;
      color: var(--accent-2);
      margin-bottom: 10px;
    }}
    .hero-note p {{
      margin: 0;
      color: var(--text);
      font-size: 1rem;
      line-height: 1.72;
    }}
    .hero-note ul {{
      margin: 0;
      padding-left: 18px;
      color: var(--text);
    }}
    .hero-note li {{
      margin-bottom: 8px;
      line-height: 1.5;
    }}
    .top-line {{
      display: none;
    }}
    .pill {{
      display: none;
      align-items: center;
      gap: 8px;
      padding: 8px 12px;
      border-radius: 999px;
      background: rgba(255,255,255,0.08);
      border: 1px solid rgba(255,255,255,0.12);
    }}
    .section {{
      margin-top: 42px;
    }}
    .section-title {{
      display: flex;
      justify-content: space-between;
      align-items: end;
      gap: 16px;
      margin-bottom: 14px;
    }}
    .section-title h2 {{
      margin: 0;
      font-size: 1.45rem;
      font-weight: 800;
    }}
    .section-title p {{
      margin: 0;
      color: var(--muted);
      line-height: 1.55;
      max-width: 70ch;
    }}
    .metric-grid {{
      display: grid;
      grid-template-columns: repeat(12, 1fr);
      gap: 14px;
    }}
    .metric-card {{
      grid-column: span 2;
      background: #fff;
      border-radius: 10px;
      padding: 20px 18px 18px;
      min-height: 128px;
      display: flex;
      flex-direction: column;
      justify-content: space-between;
    }}
    .metric-card:nth-child(1) {{ background: #F6F4EF; }}
    .metric-card:nth-child(3) {{ background: #EEF4F1; }}
    .metric-card:nth-child(4) {{ background: #F4F0EA; }}
    .metric-card:nth-child(6) {{ background: #EEF1F5; }}
    .metric-label {{
      color: var(--muted);
      font-size: 0.88rem;
      text-transform: uppercase;
      letter-spacing: 0.1em;
      margin-bottom: 14px;
    }}
    .metric-value {{
      font-size: 1.8rem;
      font-weight: 800;
      line-height: 1;
      margin-bottom: 8px;
    }}
    .metric-note {{
      color: var(--muted);
      font-size: 0.95rem;
      line-height: 1.45;
    }}
    .insight-band {{
      background: var(--panel-soft);
      border-radius: 10px;
      padding: 18px 20px;
    }}
    .insight-band ul {{
      margin: 0;
      padding-left: 18px;
      line-height: 1.75;
      color: var(--text);
    }}
    .insight-band li + li {{ margin-top: 6px; }}
    .charts-grid {{
      display: grid;
      grid-template-columns: repeat(12, 1fr);
      gap: 46px;
    }}
    .chart-card {{
      background: #fff;
      padding: 8px 0 22px;
      overflow: hidden;
    }}
    .chart-card:hover {{ box-shadow: none; }}
    .span-4, .span-5, .span-6, .span-7, .span-12 {{
      grid-column: span 12;
      min-height: 560px;
    }}
    .chart-header {{
      margin-bottom: 10px;
    }}
    .chart-header h3 {{
      margin: 0;
      font-size: 1.02rem;
      font-weight: 800;
    }}
    .chart-header p {{
      margin: 6px 0 0;
      color: var(--muted);
      font-size: 0.92rem;
      line-height: 1.45;
    }}
    .plot-container {{
      width: 100%;
      height: 490px;
    }}
    .span-6 .plot-container, .span-7 .plot-container, .span-12 .plot-container {{ height: 490px; }}
    .data-card {{
      background: #fff;
      padding: 0;
    }}
    .data-toolbar {{
      display: flex;
      flex-wrap: wrap;
      gap: 12px;
      align-items: end;
      margin-bottom: 14px;
    }}
    .data-toolbar label {{
      display: block;
      font-size: 0.83rem;
      letter-spacing: 0.08em;
      text-transform: uppercase;
      color: var(--muted);
      margin-bottom: 6px;
    }}
    .data-toolbar input, .data-toolbar select {{
      min-width: 220px;
      padding: 10px 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
      color: var(--text);
      outline: none;
      box-shadow: inset 0 1px 0 rgba(16, 32, 51, 0.03);
    }}
    table.dataTable, table.dict-table {{
      width: 100% !important;
      border-collapse: separate !important;
      border-spacing: 0;
    }}
    table.dataTable thead th, table.dict-table thead th {{
      background: var(--panel-soft) !important;
      color: var(--text) !important;
      font-weight: 800;
      border-bottom: 1px solid var(--line) !important;
    }}
    table.dataTable tbody td, table.dict-table tbody td {{
      vertical-align: top;
      border-top: 1px solid #eef3f8;
      font-size: 0.92rem;
    }}
    table.dataTable tbody tr:hover, table.dict-table tbody tr:hover {{
      background: #fbfaf7;
    }}
    .dict-wrap {{
      max-height: 460px;
      overflow: auto;
      border: 1px solid var(--line);
      border-radius: 18px;
    }}
    .footer-note {{
      margin-top: 22px;
      color: var(--muted);
      font-size: 0.92rem;
      line-height: 1.6;
    }}
    details.dictionary {{
      background: #fff;
      border-radius: 10px;
      padding: 14px 18px;
    }}
    details.dictionary > summary {{
      cursor: pointer;
      font-size: 1.02rem;
      font-weight: 800;
      color: var(--text);
      list-style: none;
    }}
    details.dictionary > summary::-webkit-details-marker {{ display: none; }}
    details.dictionary p {{
      color: var(--muted);
      margin: 10px 0 14px;
    }}
    .table-caption {{
      margin: 0 0 12px;
      color: var(--muted);
    }}
    .muted {{
      color: var(--muted);
    }}
    @media (max-width: 900px) {{
      .hero-inner, .metric-card, .span-4, .span-5, .span-6, .span-7 {{
        grid-column: span 12;
      }}
      .hero-inner {{
        grid-template-columns: 1fr;
      }}
      .span-4, .span-5, .span-6, .span-7 {{
        min-height: auto;
      }}
      .plot-container {{ height: 320px; }}
    }}
    @media (max-width: 768px) {{
      .page {{ padding: 16px 12px 30px; }}
      .hero {{ padding: 24px 0 20px; }}
      .hero h1 {{ font-size: 2.65rem; }}
      .metric-grid, .charts-grid {{ gap: 12px; }}
      .metric-card {{ grid-column: span 12; }}
      .data-toolbar input, .data-toolbar select {{ min-width: 100%; width: 100%; }}
      .section-title {{ flex-direction: column; align-items: start; }}
    }}
    .fade-in {{
      animation: fadeIn 0.65s ease both;
    }}
    @keyframes fadeIn {{
      from {{ opacity: 0; transform: translateY(10px); }}
      to {{ opacity: 1; transform: translateY(0); }}
    }}
  </style>
</head>
<body>
  <main class="page">
    <header class="hero fade-in">
      <div class="hero-inner">
        <div>
          <div class="eyebrow">Planificación territorial</div>
          <h1>Estado de Planes de Acondicionamiento Territorial (PAT)</h1>
          <p>
            Análisis nacional del estado, vigencia, cobertura y escala territorial de los planes registrados.
          </p>
        </div>
        <aside class="hero-note">
          <div class="label">Información analizada</div>
          <p>
            Se analiza la información disponible sobre los Planes de Acondicionamiento Territorial a nivel nacional,
            considerando departamentos, provincias, estado del plan, año de aprobación, vigencia, área, población y
            modalidad de asistencia técnica.
          </p>
        </aside>
      </div>
    </header>

    <section class="section fade-in">
      <div class="section-title">
        <div>
          <h2>Resumen del análisis</h2>
          <p>Principales señales de cobertura, vigencia y disponibilidad de información.</p>
        </div>
      </div>
      <div class="metric-grid">
        {summary_cards_html}
      </div>
    </section>

    <section class="section fade-in" id="visualizaciones">
      <div class="section-title">
        <div>
          <h2>Visualizaciones interactivas</h2>
          <p>Exploración de estado, cobertura, vigencia y escala territorial de los planes registrados.</p>
        </div>
      </div>
      <div class="charts-grid">
        {chart_cards_html}
      </div>
    </section>

    <section class="section fade-in" id="tabla-datos">
      <div class="section-title">
        <div>
          <h2>Tabla interactiva</h2>
          <p>Detalle consultable de los registros analizados, con búsqueda y filtros rápidos.</p>
        </div>
      </div>
      <div class="data-card">
        <div class="data-toolbar">
          <div>
            <label for="global-search">Buscar en la tabla</label>
            <input id="global-search" type="text" placeholder="Escribe un nombre, año, estado o disposición legal" />
          </div>
          <div>
            <label for="department-filter">Filtrar departamento</label>
            <select id="department-filter">
              <option value="">Todos</option>
              {''.join(f'<option value="{html.escape(dep)}">{html.escape(dep)}</option>' for dep in sorted(df['NOMB_DEP'].dropna().unique()))}
            </select>
          </div>
          <div>
            <label for="status-filter">Filtrar estado</label>
            <select id="status-filter">
              <option value="">Todos</option>
              {''.join(f'<option value="{html.escape(status)}">{html.escape(status)}</option>' for status in [x for x in STATUS_ORDER if x in df['ESTADO'].unique()])}
            </select>
          </div>
        </div>
        {table_html}
      </div>
    </section>

    <section class="section fade-in">
      <div class="footer-note">
        <strong>Fuente:</strong> <a href="https://www.datosabiertos.gob.pe/dataset/estado-de-planes-de-acondicionamiento-territorial" target="_blank" rel="noopener noreferrer">https://www.datosabiertos.gob.pe/dataset/estado-de-planes-de-acondicionamiento-territorial</a>
        <br />
        <strong>Elaborado por:</strong> Noam López Villanes
      </div>
    </section>
  </main>

  <script src="https://code.jquery.com/jquery-3.7.1.min.js"></script>
  <script src="https://cdn.datatables.net/1.13.8/js/jquery.dataTables.min.js"></script>
  <script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
  <script>
    window.PAT_CHARTS = __CHART_SPECS_JSON__;
  </script>
  <script>
    document.addEventListener('DOMContentLoaded', function () {{
      const chartConfig = window.PAT_CHARTS;
      const commonConfig = {{
        responsive: true,
        displayModeBar: false,
        displaylogo: false,
        modeBarButtonsToRemove: ['lasso2d', 'select2d', 'toImage']
      }};

      Object.entries(chartConfig).forEach(([id, spec]) => {{
        const el = document.getElementById(id);
        if (!el) return;
        Plotly.newPlot(el, spec.data, spec.layout, commonConfig);
      }});

      const table = $('#pat-table').DataTable({{
        pageLength: 10,
        scrollX: true,
        autoWidth: false,
        order: [[1, 'asc']],
        dom: 'lrtip',
        language: {{
          url: 'https://cdn.datatables.net/plug-ins/1.13.8/i18n/es-ES.json'
        }}
      }});

      const deptColumn = 1;
      const statusColumn = 8;
      const searchInput = document.getElementById('global-search');
      const departmentFilter = document.getElementById('department-filter');
      const statusFilter = document.getElementById('status-filter');

      function applyFilters() {{
        const deptValue = departmentFilter.value;
        const statusValue = statusFilter.value;

        if (deptValue) {{
          table.column(deptColumn).search('^' + $.fn.dataTable.util.escapeRegex(deptValue) + '$', true, false);
        }} else {{
          table.column(deptColumn).search('');
        }}

        if (statusValue) {{
          table.column(statusColumn).search('^' + $.fn.dataTable.util.escapeRegex(statusValue) + '$', true, false);
        }} else {{
          table.column(statusColumn).search('');
        }}

        table.draw();
      }}

      searchInput.addEventListener('input', function (event) {{
        table.search(event.target.value).draw();
      }});
      departmentFilter.addEventListener('change', applyFilters);
      statusFilter.addEventListener('change', applyFilters);
    }});
  </script>
</body>
</html>
"""
    HTML_PATH.write_text(html_page.replace("__CHART_SPECS_JSON__", chart_specs_json), encoding="utf-8")
    return HTML_PATH, CSV_PATH


if __name__ == "__main__":
    html_path, csv_path = build_page()
    print(f"HTML generado: {html_path}")
    print(f"CSV limpio generado: {csv_path}")
