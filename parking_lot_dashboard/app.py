from __future__ import annotations

import io
import re
from typing import Optional

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Parking Lot Survey Dashboard", page_icon="🚗", layout="wide")

DEFAULT_BASE_YEAR = 2026
AGE_ORDER = ["0-5 years", "6-10 years", "11-15 years", "16-20 years", ">20 years"]
AGE_COLORS = {"0-5 years":"#4472C4","6-10 years":"#ED7D31","11-15 years":"#A5A5A5","16-20 years":"#FFC000",">20 years":"#5B9BD5"}
FUEL_COLORS = {"PETROL":"#4472C4","DIESEL":"#ED7D31","CNG":"#FFC000","ELECTRIC":"#00A65A","HYBRID":"#5B9BD5","LPG":"#70AD47","PETROL-HYBRID":"#8064A2","DIESEL-HYBRID":"#7F6000","OTHER":"#A5A5A5","UNKNOWN":"#D9D9D9"}
REQUIRED_COLUMNS = ["District","Place","Vehicle Number","Commercial/private","Purchase year","Vehicle type","Type_of_fuel","ARAI_Fuel_Type","ARAI_Type","Company Name","Vehicle Model","Vehicle Engine","Mileage (km/liter)","Monthly fuel consumption","Daily_VKT"]
NUMERIC_FIELDS = ["Vehicle Age","Purchase year","Vehicle Engine","Mileage (km/liter)","Monthly fuel consumption","Daily_VKT"]
METRICS = ["Count","Percentage","Sum","Average","Maximum","Minimum","Median"]

st.markdown("""<style>
.block-container{padding-top:1rem;padding-bottom:2rem}
[data-testid="stMetric"]{background:#fff;border:1px solid #e5e7eb;border-radius:12px;padding:13px;box-shadow:0 1px 3px rgba(0,0,0,.06)}
[data-testid="stSidebar"]{background:#f8fafc}.info-strip{padding:10px 12px;border-radius:8px;background:#eff6ff;border:1px solid #bfdbfe;color:#1e3a8a}.small-note{color:#64748b;font-size:.88rem}
</style>""", unsafe_allow_html=True)

# ---------------- Data cleaning ----------------
def normalize_header(value: object) -> str:
    name = re.sub(r"\s+", " ", str(value).replace("\xa0"," ").replace("&nbsp;"," ").replace("\n"," ")).strip()
    key = re.sub(r"\s+", " ", re.sub(r"[_\-()/]+", " ", name.lower())).strip()
    aliases = {"district":"District","place":"Place","vehicle number":"Vehicle Number","vehicle no":"Vehicle Number","vehicle numbe":"Vehicle Number","commercial private":"Commercial/private","commercial priv":"Commercial/private","purchase year":"Purchase year","purchas year":"Purchase year","purchas ye":"Purchase year","vehicle type":"Vehicle type","vehicle typ":"Vehicle type","type of fuel":"Type_of_fuel","arai fuel type":"ARAI_Fuel_Type","arai type":"ARAI_Type","company name":"Company Name","vehicle model":"Vehicle Model","vehile model":"Vehicle Model","vehicle engine":"Vehicle Engine","vehile engine":"Vehicle Engine","mileage km liter":"Mileage (km/liter)","mileage km litre":"Mileage (km/liter)","monthly fuel consumption liters or rs":"Monthly fuel consumption","monthly fuel consumption litres or rs":"Monthly fuel consumption","monthly fuel consumption":"Monthly fuel consumption","daily vkt":"Daily_VKT","daily km":"Daily_VKT","daily km travelled":"Daily_VKT","daily km traveled":"Daily_VKT"}
    return aliases.get(key, name)

def clean_text(series: pd.Series) -> pd.Series:
    result = series.astype("string").str.replace("\xa0"," ",regex=False).str.strip().str.replace(r"\s+"," ",regex=True)
    return result.mask(result.str.lower().isin(["","nan","none","null","na","n/a","-"]))

def clean_number(series: pd.Series) -> pd.Series:
    result = series.astype("string").str.replace(",","",regex=False).str.replace(r"[^0-9.\-]","",regex=True)
    return pd.to_numeric(result.replace({"":pd.NA,".":pd.NA,"-":pd.NA}), errors="coerce")

def standardize_fuel(value: object) -> str:
    if pd.isna(value): return "UNKNOWN"
    fuel = re.sub(r"[-_/+ ]+", "-", str(value).strip().upper())
    return {"GASOLINE":"PETROL","MOTOR-SPIRIT":"PETROL","EV":"ELECTRIC","BATTERY":"ELECTRIC","COMPRESSED-NATURAL-GAS":"CNG","PETROL-CNG":"CNG","CNG-PETROL":"CNG","HYBRID-PETROL":"PETROL-HYBRID","HYBRID-DIESEL":"DIESEL-HYBRID"}.get(fuel, fuel)

def age_group(age: object) -> Optional[str]:
    if pd.isna(age) or float(age) < 0: return None
    age=float(age)
    if age<=5:return "0-5 years"
    if age<=10:return "6-10 years"
    if age<=15:return "11-15 years"
    if age<=20:return "16-20 years"
    return ">20 years"

@st.cache_data(show_spinner=False)
def sheet_names(content: bytes, filename: str) -> list[str]:
    engine="openpyxl" if filename.lower().endswith((".xlsx",".xlsm")) else None
    return pd.ExcelFile(io.BytesIO(content),engine=engine).sheet_names

@st.cache_data(show_spinner=False)
def read_file(content: bytes, filename: str, sheet: Optional[str]) -> pd.DataFrame:
    buffer=io.BytesIO(content); lower=filename.lower()
    if lower.endswith(".csv"):
        try:return pd.read_csv(buffer)
        except UnicodeDecodeError:
            buffer.seek(0);return pd.read_csv(buffer,encoding="latin-1")
    return pd.read_excel(buffer,sheet_name=sheet or 0,engine="openpyxl" if lower.endswith((".xlsx",".xlsm")) else None)

def prepare_data(raw: pd.DataFrame, base_year: int):
    df=raw.dropna(how="all").dropna(axis=1,how="all").copy();df.columns=[normalize_header(c) for c in df.columns];df=df.loc[:,~df.columns.duplicated()]
    missing=[c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:return df,{"missing_headers":missing}
    for c in ["District","Place","Vehicle Number","Commercial/private","Vehicle type","Type_of_fuel","ARAI_Fuel_Type","ARAI_Type","Company Name","Vehicle Model"]:df[c]=clean_text(df[c])
    raw_year=df["Purchase year"].copy()
    for c in [x for x in NUMERIC_FIELDS if x!="Vehicle Age"]:df[c]=clean_number(df[c])
    for c in ["District","Commercial/private","Vehicle type","ARAI_Type"]:df[c]=df[c].str.upper()
    df["Vehicle Number"]=df["Vehicle Number"].str.upper().str.replace(r"\s+","",regex=True);df["ARAI_Fuel_Type"]=df["ARAI_Fuel_Type"].apply(standardize_fuel)
    future=df["Purchase year"]>base_year;old=df["Purchase year"]<1900;df.loc[future|old,"Purchase year"]=np.nan
    df["Vehicle Age"]=base_year-df["Purchase year"];df["Age Group"]=pd.Categorical(df["Vehicle Age"].apply(age_group),AGE_ORDER,ordered=True)
    df["Vehicle Category"]=df["ARAI_Type"].fillna("UNKNOWN");df["Fuel Category"]=df["ARAI_Fuel_Type"].fillna("UNKNOWN");df["_Row_ID"]=np.arange(1,len(df)+1);df["_Vehicle_ID"]=df["Vehicle Number"].fillna("MISSING-"+df["_Row_ID"].astype(str))
    return df,{"missing_headers":[],"rows":len(df),"invalid_years":int((raw_year.notna()&clean_number(raw_year).isna()).sum()),"future_years":int(future.sum()),"duplicate_vehicle_rows":int(df.loc[df["Vehicle Number"].notna(),"Vehicle Number"].duplicated(keep=False).sum())}

# ---------------- Generic graph engine ----------------
def values(series: pd.Series) -> list[str]:return sorted(series.dropna().astype(str).unique().tolist())
def select_all(label, options, key):return st.multiselect(label,options,default=options,key=key)

def district_text(selected: list[str], available: list[str]) -> str:
    if not selected:return "No district selected"
    if len(selected)==1:return selected[0]
    if set(selected)==set(available):return "All selected districts"
    if len(selected)<=3:return ", ".join(selected)
    return f"{len(selected)} selected districts"

def graph_filters(df: pd.DataFrame, prefix: str, sync: bool):
    districts_all=values(df["District"]);categories_all=values(df["Vehicle Category"]);fuels_all=values(df["Fuel Category"]);ages_all=[x for x in AGE_ORDER if x in values(df["Age Group"])]
    with st.expander("Graph-specific filters",expanded=False):
        a,b=st.columns(2)
        if sync:
            districts=districts_all;a.text_input("District",district_text(districts,districts_all),disabled=True,key=f"{prefix}_sync_display_{hash(tuple(districts))}");a.caption("Synced with global district filter")
        else:districts=a.multiselect("District",districts_all,default=districts_all,key=f"{prefix}_district")
        categories=b.multiselect("Vehicle category",categories_all,default=categories_all,key=f"{prefix}_category")
        a,b=st.columns(2);fuels=a.multiselect("Fuel",fuels_all,default=fuels_all,key=f"{prefix}_fuel");ages=b.multiselect("Age group",ages_all,default=ages_all,key=f"{prefix}_age")
    result=df[df["District"].isin(districts)&df["Vehicle Category"].isin(categories)&df["Fuel Category"].isin(fuels)&df["Age Group"].astype("string").isin(ages)].copy()
    return result,districts,districts_all

def metric_controls(prefix, default="Count", field="Daily_VKT"):
    a,b=st.columns(2);metric=a.selectbox("Graph value",METRICS,index=METRICS.index(default),key=f"{prefix}_metric");numeric=b.selectbox("Numeric field",NUMERIC_FIELDS,index=NUMERIC_FIELDS.index(field),disabled=metric in ["Count","Percentage"],key=f"{prefix}_field");return metric,numeric

def aggregate(df, groups, metric, field):
    if metric in ["Count","Percentage"]:
        out=df.groupby(groups,observed=True)["_Vehicle_ID"].nunique().reset_index(name="Value")
        if metric=="Percentage":
            denominator=out["Value"].sum() if len(groups)==1 else out.groupby(groups[:-1],observed=True)["Value"].transform("sum");out["Value"]=np.where(denominator>0,out["Value"]/denominator*100,0)
        return out
    func={"Sum":"sum","Average":"mean","Maximum":"max","Minimum":"min","Median":"median"}[metric]
    return df.groupby(groups,observed=True)[field].agg(func).reset_index(name="Value")

def labels(series, metric):
    if metric=="Percentage":return [f"{v:.1f}%" if v>2 else "" for v in series]
    if metric=="Count":return [f"{v:,.0f}" for v in series]
    return [f"{v:,.1f}" for v in series]

def axis_name(metric,field):return "Number of vehicles" if metric=="Count" else "Percentage of vehicles (%)" if metric=="Percentage" else f"{metric} of {field}"

def edit_controls(prefix, default_title, default_x, default_y):
    with st.expander("Edit chart text and layout"):
        auto=st.checkbox("Automatically update title with selected district",True,key=f"{prefix}_auto_title")
        if auto:
            title=default_title;st.text_input("Chart title",default_title,disabled=True,key=f"{prefix}_auto_{hash(default_title)}")
        else:title=st.text_input("Custom chart title",default_title,key=f"{prefix}_custom_title")
        x=st.text_input("X-axis label",default_x,key=f"{prefix}_x");y=st.text_input("Y-axis label",default_y,key=f"{prefix}_y");pos=st.selectbox("Value-label position",["outside","inside","auto","none"],key=f"{prefix}_pos");height=st.slider("Chart height",350,800,470,10,key=f"{prefix}_height");legend=st.selectbox("Legend position",["Top","Right","Bottom","Hide"],key=f"{prefix}_legend")
    return title,x,y,pos,height,legend

def style(fig,title,x,y,height,legend_position):
    legend=dict(orientation="h",y=1.08,x=0);show=True
    if legend_position=="Right":legend=dict(orientation="v",y=1,x=1.02)
    elif legend_position=="Bottom":legend=dict(orientation="h",y=-.25,x=0)
    elif legend_position=="Hide":show=False
    fig.update_layout(title=title,xaxis_title=x,yaxis_title=y,height=height,showlegend=show,legend=legend,margin=dict(l=20,r=20,t=90,b=55),paper_bgcolor="white",plot_bgcolor="white",dragmode="pan");fig.update_xaxes(showgrid=False,automargin=True);fig.update_yaxes(gridcolor="#e5e7eb",zeroline=False,automargin=True);return fig

def render(fig,data,prefix,districts,available):
    label=district_text(districts,available);fig.add_annotation(text=f"<b>District:</b> {label}",xref="paper",yref="paper",x=0,y=1.16,showarrow=False,bgcolor="rgba(239,246,255,.95)",bordercolor="#bfdbfe",borderwidth=1,borderpad=4)
    st.plotly_chart(fig,use_container_width=True,config={"displaylogo":False,"editable":True,"scrollZoom":True,"edits":{"annotationPosition":True,"annotationText":True,"axisTitleText":True,"legendPosition":True,"legendText":True,"titleText":True},"toImageButtonOptions":{"format":"png","filename":prefix,"scale":2},"modeBarButtonsToAdd":["drawline","drawrect","drawcircle","eraseshape"]},key=f"chart_{prefix}")
    a,b=st.columns(2);a.download_button("Download graph data",data.to_csv(index=False).encode("utf-8-sig"),f"{prefix}_data.csv","text/csv",key=f"csv_{prefix}",use_container_width=True);b.download_button("Download editable graph",fig.to_html(include_plotlyjs=True,config={"editable":True}).encode(),f"{prefix}.html","text/html",key=f"html_{prefix}",use_container_width=True)

def generic_panel(df,prefix,title,groups,color,types,sync,default_metric="Count",default_field="Daily_VKT"):
    chart_df,districts,available=graph_filters(df,prefix,sync)
    if chart_df.empty:st.warning("No data for these graph filters.");return
    metric,field=metric_controls(prefix,default_metric,default_field);graph_type=st.selectbox("Graph type",types,key=f"{prefix}_type");grouped=aggregate(chart_df,groups,metric,field)
    display_metric=metric
    if graph_type=="100% Stacked Bar" and len(groups)>1:
        den=grouped.groupby(groups[:-1],observed=True)["Value"].transform("sum");grouped["Value"]=np.where(den>0,grouped["Value"]/den*100,0);display_metric="Percentage"
    grouped["Label"]=labels(grouped["Value"],display_metric);dlabel=district_text(districts,available);xcol=groups[0];color_col=groups[1] if len(groups)>1 else color
    chart_title,x_title,y_title,pos,height,legend=edit_controls(prefix,f"{title} | {dlabel}",xcol,axis_name(display_metric,field))
    kwargs=dict(x=xcol,y="Value",text="Label");
    if color_col:kwargs["color"]=color_col
    if graph_type in ["Grouped Bar","Vertical Bar"]:fig=px.bar(grouped,barmode="group",**kwargs)
    elif graph_type in ["Stacked Bar","100% Stacked Bar"]:fig=px.bar(grouped,barmode="stack",**kwargs)
    elif graph_type in ["Horizontal Bar","Horizontal Stacked Bar"]:
        kwargs.pop("x");kwargs.pop("y");fig=px.bar(grouped,x="Value",y=xcol,orientation="h",barmode="stack" if "Stacked" in graph_type else "group",**kwargs);x_title,y_title=y_title,x_title
    elif graph_type in ["Line","Spline Line"]:
        fig=px.line(grouped,x=xcol,y="Value",color=color_col,markers=True,text="Label");
        if graph_type=="Spline Line":fig.update_traces(line_shape="spline")
    elif graph_type=="Area":fig=px.area(grouped,x=xcol,y="Value",color=color_col,markers=True)
    elif graph_type=="Heatmap" and len(groups)>1:
        matrix=grouped.pivot(index=groups[1],columns=groups[0],values="Value").fillna(0);fig=px.imshow(matrix,text_auto=".1f",aspect="auto",color_continuous_scale="Blues")
    elif graph_type=="Bubble Chart" and len(groups)>1:fig=px.scatter(grouped,x=groups[0],y=groups[1],size="Value",color="Value",text="Label",size_max=50)
    elif graph_type in ["Pie","Donut"]:fig=px.pie(grouped,names=xcol,values="Value",hole=.4 if graph_type=="Donut" else 0);fig.update_traces(text=grouped["Label"],textinfo="label+text" if pos!="none" else "none")
    elif graph_type=="Treemap":fig=px.treemap(grouped,path=groups,values="Value",color="Value")
    elif graph_type=="Sunburst":fig=px.sunburst(grouped,path=groups,values="Value",color="Value")
    else:fig=px.scatter(grouped,x=xcol,y="Value",color=color_col,size="Value",text="Label",size_max=45)
    if "Bar" in graph_type:fig.update_traces(textposition=pos if pos!="none" else "none")
    if display_metric=="Percentage":fig.update_yaxes(ticksuffix="%")
    render(style(fig,chart_title,x_title,y_title,height,legend),grouped,prefix,districts,available)

# ---------------- Input ----------------
st.title("🚗 Parking Lot Survey Dashboard")
with st.sidebar:
    st.header("Data and calculation");upload=st.file_uploader("Upload survey file",type=["csv","xlsx","xls","xlsm"]);base_year=st.number_input("Base year",1900,2200,DEFAULT_BASE_YEAR,help="Vehicle Age = Base Year - Purchase year")
if upload is None:st.info("Upload the survey CSV or Excel file.");st.dataframe(pd.DataFrame({"Required Header":REQUIRED_COLUMNS}),hide_index=True);st.stop()
content,filename=upload.getvalue(),upload.name;sheet=None
if filename.lower().endswith((".xlsx",".xlsm",".xls")):
    with st.sidebar:sheet=st.selectbox("Worksheet",sheet_names(content,filename))
try:raw=read_file(content,filename,sheet)
except Exception as error:st.error(str(error));st.stop()
df,quality=prepare_data(raw,int(base_year))
if quality["missing_headers"]:st.error("Missing required headers");st.write(quality["missing_headers"]);st.stop()

with st.sidebar:
    st.divider();st.header("Global filters");districts=select_all("District",values(df["District"]),"global_district");sync=st.checkbox("Apply selected district to all graphs",True);place_options=values(df.loc[df["District"].isin(districts),"Place"]);places=select_all("Place",place_options,"global_place");vehicle_types=select_all("Vehicle type",values(df["Vehicle type"]),"global_vehicle");fuels=select_all("Fuel type",values(df["Fuel Category"]),"global_fuel");ages=select_all("Age group",[x for x in AGE_ORDER if x in values(df["Age Group"])],"global_age");ownership=select_all("Commercial / Private",values(df["Commercial/private"]),"global_owner");companies=select_all("Company",values(df["Company Name"]),"global_company");valid=df["Vehicle Age"].dropna();lo=max(0,int(valid.min())) if len(valid) else 0;hi=max(lo,int(valid.max())) if len(valid) else 50;age_range=st.slider("Exact vehicle age",lo,hi,(lo,hi))

data=df[df["District"].isin(districts)&df["Place"].isin(places)&df["Vehicle type"].isin(vehicle_types)&df["Fuel Category"].isin(fuels)&df["Age Group"].astype("string").isin(ages)&df["Commercial/private"].isin(ownership)&df["Company Name"].isin(companies)&df["Vehicle Age"].between(*age_range).fillna(False)].copy()
if data.empty:st.warning("No records match the filters.");st.stop()

st.markdown(f'<div class="info-strip">Showing <b>{len(data):,}</b> rows and <b>{data["_Vehicle_ID"].nunique():,}</b> unique vehicles. Base year: <b>{int(base_year)}</b>.</div>',unsafe_allow_html=True)
a,b,c,d,e=st.columns(5);a.metric("Unique Vehicles",f'{data["_Vehicle_ID"].nunique():,}');b.metric("Average Age",f'{data["Vehicle Age"].mean():.1f} years');c.metric("Average Daily VKT",f'{data["Daily_VKT"].mean():.1f} km');d.metric("Total Daily VKT",f'{data["Daily_VKT"].sum():,.0f} km');e.metric("Average Mileage",f'{data["Mileage (km/liter)"].mean():.1f} km/l')

# ---------------- Single-page layout ----------------
r1,r2=st.columns(2,gap="large")
with r1:
    with st.container(border=True):st.subheader("Daily VKT and Numeric Analysis");generic_panel(data,"vkt","Vehicle Category Numeric Analysis",["Vehicle Category","District"],"District",["Grouped Bar","Stacked Bar","Horizontal Bar","Line","Spline Line","Area","Scatter"],sync,"Average","Daily_VKT")
with r2:
    with st.container(border=True):st.subheader("Vehicle Category Share");generic_panel(data,"share","Vehicle Category Share",["Vehicle Category"],"Vehicle Category",["Pie","Donut","Treemap","Vertical Bar","Horizontal Bar","Sunburst"],sync,"Percentage","Daily_VKT")
r1,r2=st.columns(2,gap="large")
with r1:
    with st.container(border=True):st.subheader("Vehicle Category by Age Group");generic_panel(data,"agecat","Vehicle Category by Age Group",["Vehicle Category","Age Group"],"Age Group",["Stacked Bar","100% Stacked Bar","Grouped Bar","Horizontal Stacked Bar","Line","Spline Line","Area"],sync)
with r2:
    with st.container(border=True):st.subheader("Fuel Mix");generic_panel(data,"fuelmix","Fuel Analysis by Vehicle Category",["Vehicle Category","Fuel Category"],"Fuel Category",["100% Stacked Bar","Stacked Bar","Grouped Bar","Horizontal Stacked Bar","Line","Heatmap","Sunburst"],sync,"Percentage","Daily_VKT")
r1,r2=st.columns(2,gap="large")
with r1:
    with st.container(border=True):st.subheader("District Comparison");generic_panel(data,"districtcmp","District and Vehicle Category Comparison",["District","Vehicle Category"],"Vehicle Category",["Heatmap","Bubble Chart","Grouped Bar","Stacked Bar","Line","Spline Line"],sync)
with r2:
    with st.container(border=True):st.subheader("Company and Model Analysis");generic_panel(data,"company","Company Analysis",["Company Name","Vehicle Category"],"Vehicle Category",["Grouped Bar","Stacked Bar","Horizontal Bar","Line","Treemap","Sunburst"],sync)

with st.expander("Filtered survey data and downloads"):
    display=[c for c in REQUIRED_COLUMNS+["Vehicle Age","Age Group"] if c in data];st.dataframe(data[display],use_container_width=True,hide_index=True,height=500);export=data.drop(columns=["_Row_ID","_Vehicle_ID"],errors="ignore");buffer=io.BytesIO();
    with pd.ExcelWriter(buffer,engine="openpyxl") as writer:export.to_excel(writer,index=False,sheet_name="Filtered Survey")
    a,b=st.columns(2);a.download_button("Download filtered CSV",export.to_csv(index=False).encode("utf-8-sig"),"parking_filtered.csv","text/csv",use_container_width=True);b.download_button("Download filtered Excel",buffer.getvalue(),"parking_filtered.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)

with st.expander("Data quality summary"):
    a,b,c=st.columns(3);a.metric("Rows",quality["rows"]);b.metric("Invalid years",quality["invalid_years"]);c.metric("Duplicate vehicle rows",quality["duplicate_vehicle_rows"]);missing=df[REQUIRED_COLUMNS].isna().sum().reset_index();missing.columns=["Column","Missing Values"];missing["Missing Percentage"]=(missing["Missing Values"]/len(df)*100).round(2);st.dataframe(missing,hide_index=True,use_container_width=True)
