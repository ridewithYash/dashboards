"""
ARAI-Style Household Fuel Survey Analytics Dashboard

Required Excel columns:
District, Sr.No, Sector_Category, Latitude, Longitude, Type_of_house,
No_of_Family_Numbers, Fuel_Type, LPG (Kg/Month), Wood (Kg/Month),
Coal (Kg/Month), Kerosene (Kg/Month), PNG (Kg/Month),
Type_of_Transport_Used, Daily_Distance_travelled,
Annual_Family_Income, AP_Source

Run:
    streamlit run household_fuel_arai_dashboard_final.py
"""

from __future__ import annotations

import io
import re
import zipfile
from datetime import datetime
from typing import Dict, List

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="ARAI Household Fuel Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

RAW_SHEET_NAME = "Households"

FIXED_HEADERS = [
    "District", "Sr.No", "Sector_Category", "Latitude", "Longitude",
    "Type_of_house", "No_of_Family_Numbers", "Fuel_Type",
    "LPG (Kg/Month)", "Wood (Kg/Month)", "Coal (Kg/Month)",
    "Kerosene (Kg/Month)", "PNG (Kg/Month)",
    "Type_of_Transport_Used", "Daily_Distance_travelled",
    "Annual_Family_Income", "AP_Source",
]

LANDUSE_ORDER = [
    "HIG & MIG Residential", "Commercial", "Fringe", "Industrial",
    "Slum Areas", "Outside/Village Areas",
]

# Fixed ARAI-style display order requested for fuel-wise analysis.
ARAI_FUELS = ["LPG", "Wood", "Coal", "Kerosene", "PNG"]
ARAI_FUEL_CLASS = {
    "LPG": "Gaseous Fuel",
    "Wood": "Solid Fuel",
    "Coal": "Solid Fuel",
    "Kerosene": "Liquid Fuel",
    "PNG": "Gaseous Fuel",
}
KG_FUEL_COLUMNS = {
    "LPG": "LPG (Kg/Month)",
    "Wood": "Wood (Kg/Month)",
    "Coal": "Coal (Kg/Month)",
    "Kerosene": "Kerosene (Kg/Month)",
    "PNG": "PNG (Kg/Month)",
}
FUEL_COLORS = {
    "LPG": "#5B9BD5", "Wood": "#ED7D31", "Coal": "#A5A5A5",
    "Kerosene": "#FFC000", "PNG": "#4472C4",
}
VEHICLE_ORDER = ["2W", "Auto", "Car", "Office Bus", "Public Transport", "Taxi", "Walk/Cycle", "Other", "Unknown"]
VEHICLE_COLORS = {
    "2W": "#1f77b4", "Auto": "#ff7f0e", "Car": "#2ca02c",
    "Office Bus": "#d62728", "Public Transport": "#9467bd",
    "Taxi": "#8c564b", "Walk/Cycle": "#17becf", "Other": "#7f7f7f",
    "Unknown": "#bcbd22",
}
DEFAULTS = {
    "income_low": 60000.0, "income_high": 1800000.0,
    "lpg_min": 3.0, "lpg_max": 100.0,
    "wood_min": 0.0, "wood_max": 500.0,
    "family_min": 1.0, "family_max": 10.0,
    "coal_min": 60.0, "coal_max": 500.0,
    "distance_min": 100.0, "distance_max": 1000.0,
}

st.markdown("""
<style>
.block-container {padding-top: 1rem; padding-bottom: 2rem;}
.hero {padding: 20px 24px; border-radius: 18px; color: white;
background: linear-gradient(120deg,#0f172a,#1d4ed8,#0891b2); margin-bottom: 14px;}
.chart-note {color:#64748b; font-size:.82rem; margin-top:-8px;}
</style>
""", unsafe_allow_html=True)


def clean_col_name(value) -> str:
    return re.sub(r"\s+", " ", str(value).strip())


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = [clean_col_name(c) for c in out.columns]
    return out


def validate_headers(df: pd.DataFrame) -> None:
    missing = [c for c in FIXED_HEADERS if c not in df.columns]
    if missing:
        raise ValueError("Missing required headers: " + ", ".join(missing))


def safe_numeric(series: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    cleaned = series.astype(str).str.replace(",", "", regex=False)
    return pd.to_numeric(cleaned.str.extract(r"(-?\d+(?:\.\d+)?)", expand=False), errors="coerce")


def engine_for(filename: str) -> str:
    return "xlrd" if filename.lower().endswith(".xls") else "openpyxl"


@st.cache_data(show_spinner=False)
def sheets_from_excel(data: bytes, filename: str) -> List[str]:
    with pd.ExcelFile(io.BytesIO(data), engine=engine_for(filename)) as book:
        return book.sheet_names


@st.cache_data(show_spinner=False)
def read_excel(data: bytes, filename: str, sheet: str) -> pd.DataFrame:
    return normalize_columns(pd.read_excel(io.BytesIO(data), sheet_name=sheet, engine=engine_for(filename)))


def clean_vehicle(value) -> str:
    text = str(value).strip().lower()
    if not text or text == "nan": return "Unknown"
    if any(x in text for x in ["2w", "two wheeler", "bike", "scooter", "motorcycle"]): return "2W"
    if "auto" in text or "rickshaw" in text: return "Auto"
    if "car" in text or "4w" in text or "four wheeler" in text: return "Car"
    if "office" in text or "company bus" in text: return "Office Bus"
    if "public" in text or "bus" in text or "metro" in text or "train" in text: return "Public Transport"
    if "taxi" in text or "cab" in text: return "Taxi"
    if "walk" in text or "cycle" in text or "bicycle" in text: return "Walk/Cycle"
    return "Other"


def income_group(value: float, low: float, high: float) -> str:
    if pd.isna(value): return "Unknown"
    if value < low: return f"Below ₹{low:,.0f}"
    if value <= high: return f"₹{low:,.0f} to ₹{high:,.0f}"
    return f"Above ₹{high:,.0f}"


def prepare_data(raw: pd.DataFrame, income_low: float, income_high: float) -> pd.DataFrame:
    df = normalize_columns(raw)
    validate_headers(df)
    df["District Clean"] = df["District"].fillna("Unknown").astype(str).str.strip()
    df["Landuse Category"] = df["Sector_Category"].fillna("Unknown").astype(str).str.strip()
    df["House Type"] = df["Type_of_house"].fillna("Unknown").astype(str).str.strip()
    df["AP Source Clean"] = df["AP_Source"].fillna("Unknown").astype(str).str.strip()
    df["Family Members"] = safe_numeric(df["No_of_Family_Numbers"])
    df["Family Income"] = safe_numeric(df["Annual_Family_Income"])
    df["Vehicle Distance Km Per Day"] = safe_numeric(df["Daily_Distance_travelled"])
    df["Latitude Numeric"] = safe_numeric(df["Latitude"])
    df["Longitude Numeric"] = safe_numeric(df["Longitude"])
    df["Vehicle Category"] = df["Type_of_Transport_Used"].map(clean_vehicle)
    df["Income Group"] = df["Family Income"].map(lambda x: income_group(x, income_low, income_high))
    fuel_text = df["Fuel_Type"].fillna("").astype(str).str.lower()
    for fuel in ARAI_FUELS:
        column = f"{fuel} Kg Per Month"
        df[column] = safe_numeric(df[KG_FUEL_COLUMNS[fuel]]).fillna(0)
        text_match = fuel_text.str.contains(rf"\b{re.escape(fuel.lower())}\b", regex=True, na=False)
        df[f"Uses {fuel}"] = text_match | df[column].gt(0)
    df["Primary ARAI Fuel"] = df.apply(
        lambda row: next((fuel for fuel in ARAI_FUELS if row[f"Uses {fuel}"]), "Unknown"), axis=1
    )
    df["ARAI Fuel Class"] = df["Primary ARAI Fuel"].map(ARAI_FUEL_CLASS).fillna("Unknown")
    df["Fuel Combination"] = df.apply(
        lambda row: " + ".join(f for f in ARAI_FUELS if row[f"Uses {f}"]) or "Unknown", axis=1
    )
    return df


def ordered_landuse(df: pd.DataFrame) -> List[str]:
    existing = df["Landuse Category"].dropna().astype(str).unique().tolist()
    return [x for x in LANDUSE_ORDER if x in existing] + sorted(x for x in existing if x not in LANDUSE_ORDER)


def safe_name(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", str(value)).strip("_") or "Combined_Districts"


def graph_style(
    fig: go.Figure,
    title: str,
    y_title: str = "",
    x_title: str = "Landuse Category",
    category_order: List[str] | None = None,
) -> go.Figure:
    fig.update_layout(
        title=dict(text=title, x=0.5, xanchor="center", font=dict(size=21, color="#111827")),
        template="plotly_white", height=520, margin=dict(l=55, r=25, t=75, b=80),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="center", x=0.5),
        plot_bgcolor="#f3f4f6", paper_bgcolor="#f3f4f6",
        font=dict(family="Arial", color="#111827"),
    )
    fig.update_xaxes(
        title=x_title,
        categoryorder="array" if category_order else "trace",
        categoryarray=category_order or [],
        gridcolor="#d1d5db",
    )
    fig.update_yaxes(title=y_title, gridcolor="#d1d5db")
    return fig


def plotly_config(filename: str) -> dict:
    """Enable editing, movement, drawing, zooming, and high-resolution downloads."""
    return {
        "editable": True,
        "displaylogo": False,
        "responsive": True,
        "scrollZoom": True,
        "showTips": True,
        "edits": {
            "annotationPosition": True,
            "annotationTail": True,
            "axisTitleText": True,
            "colorbarPosition": True,
            "colorbarTitleText": True,
            "legendPosition": True,
            "legendText": True,
            "shapePosition": True,
            "titleText": True,
        },
        "modeBarButtonsToAdd": [
            "drawline",
            "drawopenpath",
            "drawclosedpath",
            "drawcircle",
            "drawrect",
            "eraseshape",
        ],
        "toImageButtonOptions": {
            "format": "png",
            "filename": filename,
            "scale": 3,
        },
    }


def download_chart(fig: go.Figure, data: pd.DataFrame, district: str, graph_key: str) -> None:
    base = f"{safe_name(district)}_{graph_key}"
    c1, c2 = st.columns(2)
    c1.download_button("Download chart HTML", fig.to_html(include_plotlyjs="cdn", full_html=True).encode("utf-8"), f"{base}.html", "text/html", key=f"html_{graph_key}", use_container_width=True)
    c2.download_button("Download chart data CSV", data.to_csv(index=False).encode("utf-8-sig"), f"{base}.csv", "text/csv", key=f"csv_{graph_key}", use_container_width=True)


def make_chart_zip(charts: Dict[str, tuple], district: str) -> bytes:
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for key, (fig, data) in charts.items():
            base = f"{safe_name(district)}_{key}"
            archive.writestr(f"{base}.html", fig.to_html(include_plotlyjs="cdn", full_html=True))
            archive.writestr(f"{base}.csv", data.to_csv(index=False))
    return output.getvalue()


st.markdown('<div class="hero"><h1>Household Fuel Survey Analytics Dashboard</h1><p>ARAI-style fuel ordering, district-wise activity graphs, dynamic filters, and downloads.</p></div>', unsafe_allow_html=True)

with st.sidebar:
    st.subheader("Data Source")
    uploaded = st.file_uploader("Upload survey workbook", type=["xlsx", "xls"])
    income_low = st.number_input("Low-income upper boundary", min_value=0.0, value=DEFAULTS["income_low"], step=1000.0)
    income_high = st.number_input("Middle-income upper boundary", min_value=0.0, value=DEFAULTS["income_high"], step=10000.0)
    if income_high < income_low:
        st.error("Middle-income upper boundary must be at least the low-income boundary.")
        st.stop()

if uploaded is None:
    st.info("Upload the household survey Excel workbook to open the dashboard.")
    st.stop()

file_bytes = uploaded.read()
sheets = sheets_from_excel(file_bytes, uploaded.name)
with st.sidebar:
    selected_sheet = st.selectbox("Data sheet", sheets, index=sheets.index(RAW_SHEET_NAME) if RAW_SHEET_NAME in sheets else 0)

try:
    df = prepare_data(read_excel(file_bytes, uploaded.name, selected_sheet), income_low, income_high)
except ValueError as error:
    st.error(str(error))
    st.stop()

# Filters and graph controls are intentionally placed on their own page/tab.
dashboard_tab, filters_tab, arai_tab, data_tab, map_tab, export_tab = st.tabs(
    ["Six-Graph Dashboard", "Filters & Operations", "ARAI Fuel Data", "Filtered Data", "Map", "Export"]
)

with filters_tab:
    st.header("Filters and Arithmetic Operations")
    st.caption(
        "Choose data filters, select the arithmetic operation for every graph, "
        "and decide independently whether each graph should use the filtered or full dataset."
    )

    st.markdown("### Categorical filters")
    f1, f2, f3 = st.columns(3)
    selected_districts = f1.multiselect("District", sorted(df["District Clean"].unique()))
    selected_landuse = f2.multiselect("Sector / land-use category", ordered_landuse(df))
    selected_houses = f3.multiselect("House type", sorted(df["House Type"].unique()))
    f4, f5, f6 = st.columns(3)
    selected_income_groups = f4.multiselect("Income group", sorted(df["Income Group"].unique()))
    selected_vehicle = f5.multiselect(
        "Vehicle category",
        [x for x in VEHICLE_ORDER if x in df["Vehicle Category"].unique()],
    )
    selected_arai_class = f6.multiselect(
        "ARAI fuel class", ["Gaseous Fuel : LPG , PNG", "Liquid Fuel: kerosene ", "Solid Fuel : Coal , Wood", "Unknown"]
    )

    def range_filter(title, key, series, default_min, default_max, step=1.0):
        st.markdown(f"#### {title}")
        c1, c2 = st.columns(2)
        use_min = c1.checkbox("Enable greater than", key=f"use_{key}_min")
        use_max = c2.checkbox("Enable less than", key=f"use_{key}_max")
        minimum = c1.number_input(
            "Greater than", min_value=0.0, value=float(default_min), step=step,
            disabled=not use_min, key=f"{key}_min",
        )
        valid = safe_numeric(series).dropna()
        maximum_default = max(float(valid.max()) if not valid.empty else 0.0, float(default_max))
        maximum = c2.number_input(
            "Less than", min_value=0.0, value=maximum_default, step=step,
            disabled=not use_max, key=f"{key}_max",
        )
        if use_min and use_max and maximum <= minimum:
            st.error(f"{title}: less-than value must be greater than greater-than value.")
            st.stop()
        return use_min, minimum, use_max, maximum

    st.markdown("### Numeric filters")
    lpg_filter = range_filter(
        "LPG consumption (Kg/Month)", "lpg", df["LPG Kg Per Month"],
        DEFAULTS["lpg_min"], DEFAULTS["lpg_max"], 0.5,
    )
    wood_filter = range_filter(
        "Wood consumption (Kg/Month)", "wood", df["Wood Kg Per Month"],
        DEFAULTS["wood_min"], DEFAULTS["wood_max"],
    )
    coal_filter = range_filter(
        "Coal consumption (Kg/Month)", "coal", df["Coal Kg Per Month"],
        DEFAULTS["coal_min"], DEFAULTS["coal_max"],
    )
    distance_filter = range_filter(
        "Daily distance travelled (Km/Day)", "distance", df["Vehicle Distance Km Per Day"],
        DEFAULTS["distance_min"], DEFAULTS["distance_max"],
    )
    family_filter = range_filter(
        "Family members", "family", df["Family Members"],
        DEFAULTS["family_min"], DEFAULTS["family_max"],
    )
    income_max_default = safe_numeric(df["Family Income"]).max()
    income_max_default = 0.0 if pd.isna(income_max_default) else float(income_max_default)
    income_filter = range_filter(
        "Annual family income", "income", df["Family Income"], 0.0,
        max(DEFAULTS["income_high"], income_max_default), 1000.0,
    )

    st.markdown("### Arithmetic operation for each graph")
    st.caption(
        "Percentage and Exact Count are available for every graph. "
        "Numeric graphs also retain Average, Total, Maximum, and Minimum. "
        "For numeric graphs, Percentage means each land-use category's share of the overall aggregated value."
    )
    o1, o2, o3 = st.columns(3)
    fuel_usage_operation = o1.selectbox(
        "Fuel Usage operation", ["Percentage", "Exact Count"], key="fuel_usage_operation"
    )
    fuel_consumption_operation = o2.selectbox(
        "Fuel Consumption operation",
        ["Average", "Percentage", "Exact Count", "Total", "Maximum", "Minimum"],
        key="fuel_consumption_operation",
    )
    family_operation = o3.selectbox(
        "Family Members operation",
        ["Average", "Percentage", "Exact Count", "Total", "Maximum", "Minimum"],
        key="family_operation",
    )
    o4, o5, o6 = st.columns(3)
    income_operation = o4.selectbox(
        "Annual Income operation", ["Average", "Percentage", "Exact Count", "Total", "Maximum", "Minimum"],
        key="income_operation",
    )
    distance_operation = o5.selectbox(
        "Daily Distance operation", ["Average", "Percentage", "Exact Count", "Total", "Maximum", "Minimum"],
        key="distance_operation",
    )
    vehicle_operation = o6.selectbox(
        "Vehicle Usage operation", ["Percentage", "Exact Count"], key="vehicle_operation"
    )

    st.markdown("### Apply filters to graphs: On / Off")
    st.caption("On uses filtered data. Off uses the complete uploaded sheet for that graph.")
    a1, a2, a3 = st.columns(3)
    apply_filters_usage = a1.toggle("Fuel Usage", value=True, key="apply_filters_usage")
    apply_filters_consumption = a2.toggle("Fuel Consumption", value=True, key="apply_filters_consumption")
    apply_filters_family = a3.toggle("Family Members", value=True, key="apply_filters_family")
    a4, a5, a6 = st.columns(3)
    apply_filters_income = a4.toggle("Annual Income", value=True, key="apply_filters_income")
    apply_filters_distance = a5.toggle("Daily Distance", value=True, key="apply_filters_distance")
    apply_filters_vehicle = a6.toggle("Vehicle Usage", value=True, key="apply_filters_vehicle")

    st.markdown("### Graph label position and visibility")
    st.caption(
        "Move value labels between Outside, Inside, Auto, or Hidden. "
        "Chart titles, axis titles, legends, annotations, and shapes can also be edited or dragged directly on each chart."
    )
    label_options = ["Outside", "Inside", "Auto", "Hidden"]
    l1, l2, l3 = st.columns(3)
    usage_label_position = l1.selectbox("Fuel Usage labels", label_options, index=0, key="usage_label_position")
    consumption_label_position = l2.selectbox("Fuel Consumption labels", label_options, index=0, key="consumption_label_position")
    family_label_position = l3.selectbox("Family Member labels", label_options, index=0, key="family_label_position")
    l4, l5, l6 = st.columns(3)
    income_label_position = l4.selectbox("Annual Income labels", label_options, index=1, key="income_label_position")
    distance_label_position = l5.selectbox("Daily Distance labels", label_options, index=0, key="distance_label_position")
    vehicle_label_position = l6.selectbox("Vehicle Usage labels", label_options, index=1, key="vehicle_label_position")


def plotly_text_position(selection: str, orientation: str = "vertical") -> str:
    if selection == "Hidden":
        return "none"
    if selection == "Auto":
        return "auto"
    if orientation == "horizontal":
        return "outside" if selection == "Outside" else "inside"
    return "outside" if selection == "Outside" else "inside"

# Apply the user-selected filters once. Individual graph switches choose this dataframe or df.
filtered_df = df.copy()
for column, selected in [
    ("District Clean", selected_districts), ("Landuse Category", selected_landuse),
    ("House Type", selected_houses), ("Income Group", selected_income_groups),
    ("Vehicle Category", selected_vehicle), ("ARAI Fuel Class", selected_arai_class),
]:
    if selected:
        filtered_df = filtered_df[filtered_df[column].isin(selected)]

for column, bounds in [
    ("LPG Kg Per Month", lpg_filter), ("Wood Kg Per Month", wood_filter),
    ("Coal Kg Per Month", coal_filter), ("Vehicle Distance Km Per Day", distance_filter),
    ("Family Members", family_filter), ("Family Income", income_filter),
]:
    use_min, minimum, use_max, maximum = bounds
    values = safe_numeric(filtered_df[column])
    if use_min:
        filtered_df = filtered_df[values > minimum]
    if use_max:
        filtered_df = filtered_df[values < maximum]

if filtered_df.empty:
    st.warning("No records match the selected filters. Open Filters & Operations and adjust the limits.")
    st.stop()

# KPI cards always describe the currently filtered household set.
kpi_districts = filtered_df["District Clean"].dropna().unique().tolist()
district_label = kpi_districts[0] if len(kpi_districts) == 1 else "Combined Districts"
dashboard_title = f"{district_label} Activity Data"


def source_for_graph(use_filters: bool) -> pd.DataFrame:
    return filtered_df.copy() if use_filters else df.copy()


def district_for_source(source: pd.DataFrame) -> str:
    values = source["District Clean"].dropna().unique().tolist()
    return values[0] if len(values) == 1 else "Combined Districts"


def aggregate_numeric(source: pd.DataFrame, value_column: str, operation: str) -> pd.DataFrame:
    grouped = source.groupby("Landuse Category", as_index=False)
    if operation == "Average":
        result = grouped[value_column].mean()
    elif operation == "Total":
        result = grouped[value_column].sum()
    elif operation == "Maximum":
        result = grouped[value_column].max()
    elif operation == "Minimum":
        result = grouped[value_column].min()
    elif operation == "Exact Count":
        result = grouped[value_column].count()
    else:
        # Percentage is the land-use category's share of the total numeric value.
        result = grouped[value_column].sum()
        denominator = safe_numeric(result[value_column]).sum()
        result[value_column] = (
            safe_numeric(result[value_column]) / denominator * 100
            if denominator > 0 else 0.0
        )
    result = result.rename(columns={value_column: "Value"})
    result["Label"] = result["Value"].map(
        lambda value: f"{value:.1f}%" if operation == "Percentage" and value > 2
        else (f"{value:.0f}" if operation == "Exact Count" and value > 0
        else (f"{value:.2f}" if operation not in {"Percentage", "Exact Count"} and value > 0 else ""))
    )
    return result


def build_fuel_usage(source: pd.DataFrame, operation: str):
    rows = []
    for category in ordered_landuse(source):
        subset = source[source["Landuse Category"] == category]
        for fuel in ARAI_FUELS:
            count = int(subset[f"Uses {fuel}"].sum())
            value = count / len(subset) * 100 if operation == "Percentage" and len(subset) else count
            rows.append({"Landuse Category": category, "Fuel": fuel, "Value": value})
    result = pd.DataFrame(rows)
    result["Fuel"] = pd.Categorical(result["Fuel"], ARAI_FUELS, ordered=True)
    result["Label"] = result["Value"].map(
        lambda value: f"{value:.1f}%" if operation == "Percentage" and value > 2
        else (f"{value:.0f}" if operation == "Exact Count" and value > 0 else "")
    )
    return result.sort_values(["Landuse Category", "Fuel"])


def build_fuel_consumption(source: pd.DataFrame, operation: str):
    rows = []
    for category in ordered_landuse(source):
        subset = source[source["Landuse Category"] == category]
        for fuel in ARAI_FUELS:
            values = safe_numeric(subset[f"{fuel} Kg Per Month"])
            positive = values[values > 0]
            if operation == "Average":
                value = values.mean() if len(values) else 0
            elif operation == "Total":
                value = values.sum()
            elif operation == "Maximum":
                value = positive.max() if not positive.empty else 0
            elif operation == "Minimum":
                value = positive.min() if not positive.empty else 0
            elif operation == "Exact Count":
                value = int((values > 0).sum())
            else:
                # Temporarily retain totals. They are converted to within-category percentages below.
                value = values.sum()
            rows.append({"Landuse Category": category, "Fuel": fuel, "Value": 0 if pd.isna(value) else value})
    result = pd.DataFrame(rows)
    if operation == "Percentage":
        category_totals = result.groupby("Landuse Category")["Value"].transform("sum")
        result["Value"] = np.where(category_totals > 0, result["Value"] / category_totals * 100, 0.0)
    result["Fuel"] = pd.Categorical(result["Fuel"], ARAI_FUELS, ordered=True)
    result["Label"] = result["Value"].map(
        lambda value: f"{value:.1f}%" if operation == "Percentage" and value > 2
        else (f"{value:.0f}" if operation == "Exact Count" and value > 0
        else (f"{value:.2f}" if operation not in {"Percentage", "Exact Count"} and value > 0 else ""))
    )
    return result.sort_values(["Landuse Category", "Fuel"])


def build_vehicle_usage(source: pd.DataFrame, operation: str):
    if operation == "Percentage":
        wide = pd.crosstab(source["Landuse Category"], source["Vehicle Category"], normalize="index").mul(100).reset_index()
    else:
        wide = pd.crosstab(source["Landuse Category"], source["Vehicle Category"]).reset_index()
    columns = [x for x in VEHICLE_ORDER if x in wide.columns]
    result = wide.melt(id_vars="Landuse Category", value_vars=columns, var_name="Vehicle", value_name="Value")
    result["Label"] = result["Value"].map(
        lambda value: f"{value:.1f}%" if operation == "Percentage" and value > 2
        else (f"{value:.0f}" if operation == "Exact Count" and value > 0 else "")
    )
    return result

usage_source = source_for_graph(apply_filters_usage)
consumption_source = source_for_graph(apply_filters_consumption)
family_source = source_for_graph(apply_filters_family)
income_source = source_for_graph(apply_filters_income)
distance_source = source_for_graph(apply_filters_distance)
vehicle_source = source_for_graph(apply_filters_vehicle)

usage_data = build_fuel_usage(usage_source, fuel_usage_operation)
consumption_data = build_fuel_consumption(consumption_source, fuel_consumption_operation)
family_data = aggregate_numeric(family_source, "Family Members", family_operation)
income_data = aggregate_numeric(income_source, "Family Income", income_operation)
distance_data = aggregate_numeric(distance_source, "Vehicle Distance Km Per Day", distance_operation)
vehicle_long = build_vehicle_usage(vehicle_source, vehicle_operation)

# Convert income values to lakh rupees for all monetary operations except row count.
if income_operation == "Percentage":
    income_data["Display Value"] = income_data["Value"]
    income_unit = "% of Total Income"
elif income_operation == "Exact Count":
    income_data["Display Value"] = income_data["Value"]
    income_unit = "Households"
else:
    income_data["Display Value"] = income_data["Value"] / 100000
    income_unit = "Lakh ₹"

fig_usage = px.bar(
    usage_data, x="Landuse Category", y="Value", color="Fuel", barmode="group",
    text="Label", category_orders={"Fuel": ARAI_FUELS}, color_discrete_map=FUEL_COLORS,
)
fig_usage.update_traces(
    texttemplate="%{text}",
    textposition=plotly_text_position(usage_label_position),
    cliponaxis=False,
)
usage_y_title = "Percentage of Households (%)" if fuel_usage_operation == "Percentage" else "Exact Household Count"
graph_style(
    fig_usage,
    f"{district_for_source(usage_source)} - Fuel Usage ({fuel_usage_operation})",
    usage_y_title,
    category_order=ordered_landuse(usage_source),
)
if fuel_usage_operation == "Percentage":
    fig_usage.update_yaxes(range=[0, max(105, usage_data["Value"].max() * 1.18)])

fig_consumption = px.bar(
    consumption_data, x="Landuse Category", y="Value", color="Fuel", barmode="group",
    text="Label", category_orders={"Fuel": ARAI_FUELS}, color_discrete_map=FUEL_COLORS,
)
fig_consumption.update_traces(
    texttemplate="%{text}",
    textposition=plotly_text_position(consumption_label_position),
    cliponaxis=False,
)
consumption_y_title = (
    "Fuel Consumption Share (%)" if fuel_consumption_operation == "Percentage"
    else "Consuming Household Count" if fuel_consumption_operation == "Exact Count"
    else f"{fuel_consumption_operation} Fuel Consumption (Kg/Month)"
)
graph_style(
    fig_consumption,
    f"{district_for_source(consumption_source)} - Monthly Fuel Consumption ({fuel_consumption_operation})",
    consumption_y_title,
    category_order=ordered_landuse(consumption_source),
)
if fuel_consumption_operation == "Percentage":
    fig_consumption.update_yaxes(range=[0, 105], ticksuffix="%")

fig_family = px.bar(
    family_data, x="Value", y="Landuse Category", orientation="h", text="Label",
    color_discrete_sequence=["#5B9BD5"],
)
fig_family.update_traces(
    texttemplate="%{text}",
    textposition=plotly_text_position(family_label_position, "horizontal"),
    cliponaxis=False,
)
graph_style(
    fig_family,
    f"{district_for_source(family_source)} - Family Members ({family_operation})",
    "Landuse Category",
    "Share of Total Family Members (%)" if family_operation == "Percentage"
    else f"{family_operation} Family Members" if family_operation != "Exact Count"
    else "Household Records",
    ordered_landuse(family_source),
)
if family_operation == "Percentage":
    fig_family.update_xaxes(range=[0, max(105, family_data["Value"].max() * 1.15)], ticksuffix="%")
fig_family.update_yaxes(categoryorder="array", categoryarray=list(reversed(ordered_landuse(family_source))))

fig_income = go.Figure()
for _, row in income_data.iterrows():
    fig_income.add_trace(go.Scatter(
        x=[0, row["Display Value"]], y=[row["Landuse Category"]] * 2,
        mode="lines", line=dict(color="#7f7f7f", width=5), showlegend=False, hoverinfo="skip",
    ))
fig_income.add_trace(go.Scatter(
    x=income_data["Display Value"], y=income_data["Landuse Category"], mode="markers+text",
    marker=dict(size=16, color="#70AD47"),
    textposition=(
        "middle right" if income_label_position == "Outside"
        else "middle center" if income_label_position in {"Inside", "Auto"}
        else "middle center"
    ),
    text=([] if income_label_position == "Hidden" else [
        f"{x:.1f}%" if income_operation == "Percentage" and x > 2
        else f"{x:.0f}" if income_operation == "Exact Count" and x > 0
        else f"{x:.2f}" if income_operation not in {"Percentage", "Exact Count"} and x > 0
        else ""
        for x in income_data["Display Value"]
    ]),
    showlegend=False,
))
graph_style(
    fig_income,
    f"{district_for_source(income_source)} - Annual Family Income ({income_operation})",
    "Landuse Category",
    f"{income_operation} Annual Family Income ({income_unit})",
    ordered_landuse(income_source),
)
if income_operation == "Percentage":
    fig_income.update_xaxes(range=[0, max(105, income_data["Display Value"].max() * 1.15)], ticksuffix="%")
fig_income.update_yaxes(categoryorder="array", categoryarray=list(reversed(ordered_landuse(income_source))))

fig_distance = px.bar(
    distance_data, x="Landuse Category", y="Value", text="Label", color_discrete_sequence=["#ED7D31"],
)
fig_distance.update_traces(
    texttemplate="%{text}",
    textposition=plotly_text_position(distance_label_position),
    cliponaxis=False,
)
distance_y_title = (
    "Share of Total Daily Distance (%)" if distance_operation == "Percentage"
    else "Household Records" if distance_operation == "Exact Count"
    else f"{distance_operation} Daily Distance (Km/Day)"
)
graph_style(
    fig_distance,
    f"{district_for_source(distance_source)} - Daily Distance Travelled ({distance_operation})",
    distance_y_title,
    category_order=ordered_landuse(distance_source),
)
if distance_operation == "Percentage":
    fig_distance.update_yaxes(range=[0, max(105, distance_data["Value"].max() * 1.15)], ticksuffix="%")

fig_vehicle = px.bar(
    vehicle_long, x="Landuse Category", y="Value", color="Vehicle", barmode="stack",
    text="Label", category_orders={"Vehicle": VEHICLE_ORDER}, color_discrete_map=VEHICLE_COLORS,
)
fig_vehicle.update_traces(
    texttemplate="%{text}",
    textposition=plotly_text_position(vehicle_label_position),
    insidetextanchor="middle",
    textfont=dict(color="white" if vehicle_label_position == "Inside" else "#111827", size=11),
    cliponaxis=False,
)
vehicle_y_title = "Vehicle Usage (%)" if vehicle_operation == "Percentage" else "Exact Household Count"
graph_style(
    fig_vehicle,
    f"{district_for_source(vehicle_source)} - Vehicle Usage ({vehicle_operation})",
    vehicle_y_title,
    category_order=ordered_landuse(vehicle_source),
)
if vehicle_operation == "Percentage":
    fig_vehicle.update_yaxes(range=[0, 100])

# Wide tables used by Excel export.
usage_wide = usage_data.pivot(index="Landuse Category", columns="Fuel", values="Value").reindex(columns=ARAI_FUELS).reset_index()
consumption_wide = consumption_data.pivot(index="Landuse Category", columns="Fuel", values="Value").reindex(columns=ARAI_FUELS).reset_index()
vehicle_data = vehicle_long.pivot(index="Landuse Category", columns="Vehicle", values="Value").reset_index()

charts = {
    f"01_Fuel_Usage_{safe_name(fuel_usage_operation)}": (fig_usage, usage_data),
    f"02_Fuel_Consumption_{safe_name(fuel_consumption_operation)}": (fig_consumption, consumption_data),
    f"03_Family_Members_{safe_name(family_operation)}": (fig_family, family_data),
    f"04_Annual_Income_{safe_name(income_operation)}": (fig_income, income_data),
    f"05_Daily_Distance_{safe_name(distance_operation)}": (fig_distance, distance_data),
    f"06_Vehicle_Usage_{safe_name(vehicle_operation)}": (fig_vehicle, vehicle_long),
}

with dashboard_tab:
    st.markdown(f"<h1 style='text-align:center'>{dashboard_title}</h1>", unsafe_allow_html=True)
    st.caption(f"Showing {len(filtered_df):,} households. Fuel series use the fixed ARAI-style order: {' → '.join(ARAI_FUELS)}.")

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Households", f"{len(filtered_df):,}")
    k2.metric("Population", f"{filtered_df['Family Members'].sum():,.0f}")
    k3.metric("Min Family Size", f"{filtered_df['Family Members'].min():,.0f}")
    k4.metric("Max Family Size", f"{filtered_df['Family Members'].max():,.0f}")
    k5.metric("Avg Family Size", f"{filtered_df['Family Members'].mean():,.2f}")
    k6.metric("Avg Income", f"₹{filtered_df['Family Income'].mean():,.0f}")

    st.info(
        "**Editable charts:** click chart titles, axis titles, or legend text to edit. "
        "Drag legends and annotations to reposition them. Use the mode-bar drawing tools for movable lines, circles, and rectangles. "
        "Use Filters & Operations to move value labels inside, outside, automatic, or hidden positions."
    )

    st.caption(
        "Filter status by graph: "
        f"Fuel Usage {'On' if apply_filters_usage else 'Off'} | "
        f"Fuel Consumption {'On' if apply_filters_consumption else 'Off'} | "
        f"Family {'On' if apply_filters_family else 'Off'} | "
        f"Income {'On' if apply_filters_income else 'Off'} | "
        f"Distance {'On' if apply_filters_distance else 'Off'} | "
        f"Vehicle {'On' if apply_filters_vehicle else 'Off'}"
    )
    r1c1, r1c2 = st.columns(2)
    with r1c1:
        st.plotly_chart(
            fig_usage,
            use_container_width=True,
            config=plotly_config(f"{safe_name(district_label)}_Fuel_Usage"),
        )
        download_chart(fig_usage, usage_data, district_for_source(usage_source), f"01_Fuel_Usage_{safe_name(fuel_usage_operation)}")
    with r1c2:
        st.plotly_chart(
            fig_consumption,
            use_container_width=True,
            config=plotly_config(f"{safe_name(district_label)}_Fuel_Consumption"),
        )
        download_chart(fig_consumption, consumption_data, district_for_source(consumption_source), f"02_Fuel_Consumption_{safe_name(fuel_consumption_operation)}")
    r2c1, r2c2 = st.columns(2)
    with r2c1:
        st.plotly_chart(
            fig_family,
            use_container_width=True,
            config=plotly_config(f"{safe_name(district_label)}_Family_Members"),
        )
        download_chart(fig_family, family_data, district_for_source(family_source), f"03_Family_Members_{safe_name(family_operation)}")
    with r2c2:
        st.plotly_chart(
            fig_income,
            use_container_width=True,
            config=plotly_config(f"{safe_name(district_label)}_Annual_Income"),
        )
        download_chart(fig_income, income_data, district_for_source(income_source), f"04_Annual_Income_{safe_name(income_operation)}")
    r3c1, r3c2 = st.columns(2)
    with r3c1:
        st.plotly_chart(
            fig_distance,
            use_container_width=True,
            config=plotly_config(f"{safe_name(district_label)}_Daily_Distance"),
        )
        download_chart(fig_distance, distance_data, district_for_source(distance_source), f"05_Daily_Distance_{safe_name(distance_operation)}")
    with r3c2:
        st.plotly_chart(
            fig_vehicle,
            use_container_width=True,
            config=plotly_config(f"{safe_name(district_label)}_Vehicle_Usage"),
        )
        download_chart(fig_vehicle, vehicle_long, district_for_source(vehicle_source), f"06_Vehicle_Usage_{safe_name(vehicle_operation)}")
    st.download_button("Download all 6 graphs and data as ZIP", make_chart_zip(charts, district_label), f"{safe_name(district_label)}_Six_Graph_Dashboard.zip", "application/zip", use_container_width=True)

with arai_tab:
    st.header(f"{district_label} ARAI Fuel-Wise Data")
    arai_summary = []
    for position, fuel in enumerate(ARAI_FUELS, start=1):
        arai_summary.append({
            "ARAI Sort Order": position,
            "Fuel": fuel,
            "Fuel Class": ARAI_FUEL_CLASS[fuel],
            "Using Households": int(filtered_df[f"Uses {fuel}"].sum()),
            "Usage %": round(filtered_df[f"Uses {fuel}"].mean() * 100, 2),
            "Total Kg/Month": round(filtered_df[f"{fuel} Kg Per Month"].sum(), 2),
            "Average Kg/Month": round(filtered_df[f"{fuel} Kg Per Month"].mean(), 2),
        })
    arai_summary = pd.DataFrame(arai_summary).sort_values("ARAI Sort Order")
    st.dataframe(arai_summary, use_container_width=True, hide_index=True)
    st.download_button("Download ARAI fuel summary CSV", arai_summary.to_csv(index=False).encode("utf-8-sig"), f"{safe_name(district_label)}_ARAI_Fuel_Summary.csv", "text/csv")

with data_tab:
    st.header("Filtered Household Data")
    st.dataframe(filtered_df, use_container_width=True, hide_index=True)

with map_tab:
    mapped = filtered_df[filtered_df["Latitude Numeric"].between(-90, 90) & filtered_df["Longitude Numeric"].between(-180, 180)]
    if mapped.empty:
        st.warning("No valid latitude and longitude values are available after filtering.")
    else:
        map_fig = px.scatter_mapbox(mapped, lat="Latitude Numeric", lon="Longitude Numeric", color="Primary ARAI Fuel", category_orders={"Primary ARAI Fuel": ARAI_FUELS}, color_discrete_map=FUEL_COLORS, hover_data=["District Clean", "Landuse Category", "Family Members", "Family Income"], zoom=8, height=720)
        map_fig.update_layout(mapbox_style="open-street-map", margin=dict(l=0, r=0, t=40, b=0), title=f"{district_label} Household Locations")
        st.plotly_chart(map_fig, use_container_width=True)

with export_tab:
    st.header("Export")
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        filtered_df.to_excel(writer, index=False, sheet_name="Filtered_Data")
        usage_wide.to_excel(writer, index=False, sheet_name="Fuel_Usage")
        consumption_wide.to_excel(writer, index=False, sheet_name="Fuel_Consumption")
        family_data.to_excel(writer, index=False, sheet_name="Family_Members")
        income_data.to_excel(writer, index=False, sheet_name="Annual_Income")
        distance_data.to_excel(writer, index=False, sheet_name="Daily_Distance")
        vehicle_data.to_excel(writer, index=False, sheet_name="Vehicle_Usage")
    st.download_button("Download complete district analysis Excel", output.getvalue(), f"{safe_name(district_label)}_Activity_Data_{stamp}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    st.download_button("Download filtered household CSV", filtered_df.to_csv(index=False).encode("utf-8-sig"), f"{safe_name(district_label)}_Filtered_Households_{stamp}.csv", "text/csv", use_container_width=True)

st.sidebar.divider()
st.sidebar.caption(f"Rows selected: {len(filtered_df):,} of {len(df):,}")
