import io,re,json
from pathlib import Path
from typing import Any
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import load_workbook

st.set_page_config(page_title="EFD Professional Emission Analytics",page_icon="🚚",layout="wide")
st.markdown("""<style>.stApp{background:linear-gradient(135deg,#f5f8fb,#edf4f6)}.block-container{max-width:1700px;padding-top:1rem}[data-testid="stSidebar"]{background:#0b2430}[data-testid="stMetric"]{background:white;border:1px solid #d6e2e7;border-left:5px solid #00a88f;border-radius:12px;padding:14px;box-shadow:0 4px 14px rgba(11,36,48,.08)}.efd-hero{background:linear-gradient(120deg,#092531,#124552);color:white;padding:24px 28px;border-radius:18px;margin-bottom:16px;box-shadow:0 8px 24px rgba(9,37,49,.18)}.efd-hero h1{margin:0;font-size:2.1rem}.efd-hero p{margin:.4rem 0 0;color:#c8e2e1}</style>""",unsafe_allow_html=True)


st.markdown("""<style>
:root{--efd-bg:#06121b;--efd-panel:#0b1f2c;--efd-line:rgba(164,220,235,.18);--efd-text:#eefbff;--efd-muted:#8ca8b7;--efd-cyan:#55d6ed}
.stApp{background:radial-gradient(circle at 82% 5%,rgba(31,131,154,.17),transparent 28%),linear-gradient(145deg,#06121b,#081a25);color:var(--efd-text)}
.block-container{max-width:1760px;padding-top:1rem;padding-bottom:4rem}
[data-testid="stSidebar"]{background:linear-gradient(180deg,#071722,#0a2532);border-right:1px solid var(--efd-line)}
[data-testid="stSidebar"] *{color:#d8edf4}
[data-testid="stMetric"]{background:linear-gradient(145deg,rgba(15,44,59,.96),rgba(8,25,36,.96));border:1px solid var(--efd-line);border-left:4px solid var(--efd-cyan);border-radius:16px;padding:15px;box-shadow:0 12px 35px rgba(0,0,0,.2)}
[data-testid="stMetricLabel"]{color:var(--efd-muted)} [data-testid="stMetricValue"]{color:var(--efd-text)}
[data-baseweb="tab-list"]{gap:6px;background:rgba(6,18,27,.62);padding:8px;border:1px solid var(--efd-line);border-radius:16px}
[data-baseweb="tab"]{height:42px;border-radius:11px;padding:0 15px;color:#9fb7c3}
[aria-selected="true"]{background:rgba(85,214,237,.13)!important;color:#bff6ff!important}
.stDataFrame,.stPlotlyChart{border:1px solid var(--efd-line);border-radius:18px;overflow:hidden;background:rgba(8,25,36,.75);padding:6px}
.stButton>button,.stDownloadButton>button{border-radius:12px;border:1px solid rgba(85,214,237,.28);background:#0c2a38;color:#eafaff}
.efd-hero{position:relative;overflow:hidden;background:radial-gradient(circle at 78% 15%,rgba(85,214,237,.19),transparent 30%),linear-gradient(120deg,#071a25,#0d3545)!important;border:1px solid rgba(126,225,241,.2);border-radius:24px!important;box-shadow:0 24px 70px rgba(0,0,0,.28)!important}
.efd-hero:after{content:"EFD";position:absolute;right:24px;top:-26px;font-size:8rem;font-weight:900;letter-spacing:-.08em;color:rgba(168,235,245,.055)}
h1,h2,h3{letter-spacing:-.025em}.stMarkdown p{color:#aec2cc}
</style>""",unsafe_allow_html=True)

def norm(v): return re.sub(r"\s+"," ",str(v or "").strip()).lower()
def n(v):
    if v is None or str(v).strip()=="": return np.nan
    try:return float(str(v).replace(",",""))
    except:return np.nan
def exact_text(v):
    if v is None or pd.isna(v): return "Missing"
    if isinstance(v,(int,np.integer)): return str(int(v))
    if isinstance(v,(float,np.floating)): return np.format_float_positional(float(v),trim="-")
    return str(v)

def format_decimal(v,decimals=None):
    """Format numeric values using the user-selected decimal precision."""
    if v is None or pd.isna(v):return "Missing"
    precision=int(st.session_state.get("decimal_places",5) if decimals is None else decimals)
    if isinstance(v,(int,np.integer)):return str(int(v))
    if isinstance(v,(float,np.floating)):
        return f"{float(v):.{precision}f}"
    try:return f"{float(v):.{precision}f}"
    except:return str(v)

def apply_display_precision(frame,decimals=None):
    """Return a display-only copy with numeric columns rounded; source data is unchanged."""
    if frame is None:return frame
    precision=int(st.session_state.get("decimal_places",5) if decimals is None else decimals)
    out=frame.copy()
    numeric_columns=out.select_dtypes(include=[np.number]).columns
    out.loc[:,numeric_columns]=out.loc[:,numeric_columns].round(precision)
    return out

def apply_plot_precision(fig,decimals=None):
    """Apply precision to Plotly axes, labels, and hover values without changing calculations."""
    precision=int(st.session_state.get("decimal_places",5) if decimals is None else decimals)
    fmt=f".{precision}f"
    fig.update_xaxes(tickformat=fmt)
    fig.update_yaxes(tickformat=fmt)
    fig.update_layout(separators=".,")
    return fig

def canonical_fuel(v):
    """Return one stable fuel category plus a traceable correction mark.

    Project rule: Petrol, Gasoline and every E20 spelling belong to Gasoline E20.
    """
    original="" if v is None else str(v).strip()
    key=re.sub(r"[^a-z0-9]","",original.casefold())

    gasoline_e20_keys={
        "petrol","gasoline","ms","motorspirit",
        "e20","petrole20","gasolinee20","e20petrol","e20gasoline",
        "petrol20","gasoline20","petrolethanol20","gasolineethanol20",
        "20ethanolpetrol","20ethanolgasoline","ethanol20petrol","ethanol20gasoline"
    }
    aliases={
        "diesel":"Diesel","hsd":"Diesel","highspeeddiesel":"Diesel",
        "cng":"CNG","compressednaturalgas":"CNG",
        "lng":"LNG","liquefiednaturalgas":"LNG",
        "lpg":"LPG","autolpg":"LPG",
        "electric":"Electric","ev":"Electric","bev":"Electric",
        "hybrid":"Hybrid","hev":"Hybrid","phev":"Plug-in Hybrid",
        "petrolcng":"Petrol + CNG","cngpetrol":"Petrol + CNG",
        "dieselhybrid":"Diesel Hybrid","petrolhybrid":"Petrol Hybrid",
        "hydrogen":"Hydrogen","h2":"Hydrogen"
    }
    if key in gasoline_e20_keys:
        corrected="Gasoline E20"
    else:
        corrected=aliases.get(key,original or "Unknown")

    if not original: mark="⚠ Missing"
    elif corrected==original: mark="✓ As reported"
    elif corrected.casefold()==original.casefold(): mark="✓ Case standardized"
    else: mark=f"✓ Corrected: {original} → {corrected}"
    return corrected,mark

def canonical_vehicle_type(v):
    """Map reported vehicle descriptions to the approved EFD vehicle classes.

    Approved classes: 2W, Autos, 3WG, Cars-P, MUV, LCV, HCV, Buses.
    The original Excel text is retained separately for traceability.
    """
    original="" if v is None else str(v).strip()
    key=re.sub(r"[^a-z0-9]","",original.casefold())

    exact_aliases={
        # Two-wheelers
        "2w":"2W", "2wheeler":"2W", "twowheeler":"2W",
        "motorcycle":"2W", "motorbike":"2W", "bike":"2W",
        "scooter":"2W", "moped":"2W",

        # Passenger three-wheelers / autos
        "auto":"Autos", "autos":"Autos", "autorickshaw":"Autos",
        "autorick":"Autos", "passengerauto":"Autos",
        "3wpassenger":"Autos", "3wpassengervehicle":"Autos",
        "threewheelerpassenger":"Autos", "passengerthreewheeler":"Autos",

        # Three-wheeler goods vehicles
        "3wg":"3WG", "3wgoods":"3WG", "3wgoodscarrier":"3WG",
        "3wheelergoods":"3WG", "threewheelergoods":"3WG",
        "goodsthreewheeler":"3WG", "cargothreewheeler":"3WG",
        "3wcargo":"3WG", "cargoauto":"3WG", "goodsauto":"3WG",

        # Passenger cars
        "car":"Cars-P", "cars":"Cars-P", "carsp":"Cars-P",
        "pc":"Cars-P", "passengercar":"Cars-P", "passengercars":"Cars-P",
        "sedan":"Cars-P", "hatchback":"Cars-P", "m1":"Cars-P",

        # Multi-utility vehicles
        "muv":"MUV", "mpv":"MUV", "muvmpv":"MUV",
        "multipurposevehicle":"MUV", "multiutilityvehicle":"MUV",
        "utilityvehicle":"MUV", "suv":"MUV", "sportutilityvehicle":"MUV",
        "sportsutilityvehicle":"MUV",

        # Commercial vehicles
        "lcv":"LCV", "lightcommercialvehicle":"LCV",
        "lightdutyvehicle":"LCV", "ldv":"LCV", "minitruck":"LCV",
        "pickup":"LCV", "pickuptruck":"LCV", "van":"LCV", "panelvan":"LCV",
        "mcv":"HCV", "mediumcommercialvehicle":"HCV", "mediumdutyvehicle":"HCV",
        "hcv":"HCV", "heavycommercialvehicle":"HCV",
        "heavydutyvehicle":"HCV", "hdv":"HCV", "truck":"HCV",

        # Buses
        "bus":"Buses", "buses":"Buses", "citybus":"Buses",
        "schoolbus":"Buses", "coach":"Buses", "minibus":"Buses",
        "minibusvehicle":"Buses"
    }

    corrected=exact_aliases.get(key)
    if corrected is None:
        patterns=[
            (r"2w|twowheel|motorcycle|motorbike|scooter|moped", "2W"),
            (r"3w.*(goods|cargo)|(?:goods|cargo).*3w|threewheel.*(?:goods|cargo)", "3WG"),
            (r"auto|rickshaw|3w.*passenger|passenger.*3w|threewheel.*passenger", "Autos"),
            (r"passengercar|hatchback|sedan|^cars?$|^pc$|^m1$", "Cars-P"),
            (r"muv|mpv|utilityvehicle|sportutility|sportsutility|suv", "MUV"),
            (r"lcv|lightcommercial|lightduty|ldv|minitruck|pickup|van", "LCV"),
            (r"hcv|mcv|heavycommercial|mediumcommercial|heavyduty|mediumduty|hdv|truck", "HCV"),
            (r"bus|coach", "Buses")
        ]
        corrected=next((label for pattern,label in patterns if re.search(pattern,key)), "Unmapped")

    if not original:
        mark="⚠ Missing"
    elif corrected=="Unmapped":
        mark=f"⚠ Review required: {original}"
    elif corrected==original:
        mark="✓ As reported"
    elif corrected.casefold()==original.casefold():
        mark="✓ Case standardized"
    else:
        mark=f"✓ Corrected: {original} → {corrected}"
    return corrected,mark

def canonical_bs_norm(v):
    original="" if v is None else str(v).strip()
    key=re.sub(r"[^a-z0-9]","",original.casefold())
    if key in {"bsiv","bs4","bharatstageiv","bharatstage4","iv","4"}: return "BS IV"
    if key in {"bsvi","bs6","bharatstagevi","bharatstage6","vi","6"}: return "BS VI"
    return original or "Unknown"

def explicit_species_unit(species):
    m=re.search(r"\(([^)]*(?:/km|ppm|ppb|mg|µg|ug|g)[^)]*)\)",str(species or ""),re.I)
    return re.sub(r"\s+","",m.group(1)).replace("particles/km","#/km") if m else None

def canonical_filter_media(value):
    key=re.sub(r"[^a-z0-9]","",str(value or "").casefold())
    if key in {"q","quartz","quartzfilter"} or "quartz" in key:return "Quartz"
    if key in {"t","teflon","ptfe","teflonfilter","ptfefilter"} or "teflon" in key or "ptfe" in key:return "Teflon"
    return "Unknown"

def right(ws,r,c):
    for j in range(c+1,min(ws.max_column,c+8)+1):
        if ws.cell(r,j).value not in (None,""):return ws.cell(r,j).value
    return None
def find(ws,*names):
    names={norm(x) for x in names}
    for row in ws.iter_rows():
        for c in row[:5]:
            if norm(c.value) in names:return c.row,c.column,right(ws,c.row,c.column)
    return None,None,None
def header(ws,name):
    for row in ws.iter_rows():
        for c in row[:4]:
            if norm(c.value)==norm(name):return c.row,c.column
    return None,None
def filter_id(v):
    m=re.fullmatch(r"(.+?)_Test(\d+)_(?:(PII|PI)_)?([ASP])_([A-Za-z]+)",str(v or "").strip(),re.I)
    if not m:return {}
    code=m.group(4).upper()
    return {"id_vehicle":m.group(1).strip().upper(),"test_number":int(m.group(2)),"phase":m.group(3).upper() if m.group(3) else None,
        "sample_code":code,"sample_type":{"S":"Sample","A":"Ambient","P":"Primary"}[code],"filter_code":m.group(5).upper()}
LABELS={"test_1_date":["Date of Testing_Test 1"],"test_2_date":["Date of Testing_Test 2"],"vehicle_model":["Vehicle Model"],"vehicle_make":["Vehicle Make"],"bs_norm":["Model Year (BS-IV/BS-VI)","Model Year (BSIV/BSVI)"],"vehicle_type":["Vehicle type"],"engine_capacity":["Engine capacity"],"cycle":["Cycle"],"cycle_duration":["Cycle Duration"],"fuel":["Fuel"],"odometer_km":["Odometer (km)"],"registration_number":["Reg . No"],"chassis_number":["Chassis No","Chassis No. :"],"test_1_filter_details":["Test 1 _Filter and cartridge details"],"test_2_filter_details":["Test 2 _Filter and cartridge details"],"sampling_flow":["Sampling Flow"],"after_treatment":["After treatment device details"],"vehicle_load":["Vehicle Load"],"other_information":["Any other information"]}

def discover_filter_loading_table(ws):
    candidates=[]
    for row in ws.iter_rows():
        for cell in row:
            if norm(cell.value)=="vehicle id":
                for hr in range(max(1,cell.row-2),min(ws.max_row,cell.row+3)+1):
                    for c in range(cell.column+1,min(ws.max_column,cell.column+18)+1):
                        if "loading" in norm(ws.cell(hr,c).value):candidates.append((cell.row,cell.column,hr,c))
    for header_row,id_col,loading_header_row,loading_col in candidates:
        for r in range(max(header_row,loading_header_row)+1,min(ws.max_row,max(header_row,loading_header_row)+18)+1):
            if filter_id(ws.cell(r,id_col).value):return {"header_row":header_row,"id_col":id_col,"loading_header_row":loading_header_row,"loading_col":loading_col}
    return None

def parse_filter_loading_rows(ws):
    t=discover_filter_loading_table(ws)
    if not t:return []
    rows=[];started=False;blank=0
    for r in range(max(t["header_row"],t["loading_header_row"])+1,ws.max_row+1):
        raw=ws.cell(r,t["id_col"]).value;parsed=filter_id(raw)
        if not parsed:
            if started:
                blank+=1
                if blank>=5:break
            continue
        started=True;blank=0
        rows.append({"vehicle_id":ws.title.strip().upper(),"sample_id":str(raw).strip(),"sheet_name":ws.title,"source_row":r,
            "loading_column":ws.cell(r,t["loading_col"]).column_letter,"loading_mg":n(ws.cell(r,t["loading_col"]).value),**parsed})
    return rows

def parse_sheet(ws):
    vid=ws.title.strip().upper(); meta={"vehicle_id":vid,"sheet_name":ws.title}
    for k,a in LABELS.items():meta[k]=find(ws,*a)[2]
    meta["fuel_reported"]=meta.get("fuel")
    meta["fuel"],meta["fuel_correction_mark"]=canonical_fuel(meta.get("fuel"))
    meta["vehicle_type_reported"]=meta.get("vehicle_type")
    meta["vehicle_type"],meta["vehicle_type_correction_mark"]=canonical_vehicle_type(meta.get("vehicle_type"))
    meta["bs_norm_reported"]=meta.get("bs_norm")
    meta["bs_norm"]=canonical_bs_norm(meta.get("bs_norm"))
    for label,prefix in [("Volume (m3)","volume"),("Distance (Km)","distance")]:
        r,c,_=find(ws,label); vals=[n(ws.cell(r,j).value) for j in range(c+1,c+7)] if r else [np.nan]*6
        for key,val in zip(["t1_p1","t1_p2","t1_total","t2_p1","t2_p2","t2_total"],vals):meta[f"{prefix}_{key}"]=val
    tests=[]
    for t in (1,2):tests.append({"vehicle_id":vid,"test_number":t,"test_date":meta.get(f"test_{t}_date"),"filter_details":meta.get(f"test_{t}_filter_details"),"total_volume_m3":meta.get(f"volume_t{t}_total"),"total_distance_km":meta.get(f"distance_t{t}_total")})
    filters=parse_filter_loading_rows(ws)
    m=[]; pr,_=header(ws,"Pollutants"); er,_=header(ws,"Elements")
    if pr:
        # CHANGE: identify each measurement lane by the media label, not by a fixed
        # Test 1/Test 2 position. Quartz (RAW) and Teflon (Dilute) may interchange.
        media_columns=[]
        for hr in range(pr,min(pr+4,ws.max_row)+1):
            for c in range(1,ws.max_column+1):
                label=norm(ws.cell(hr,c).value)
                if "quartz" in label:
                    media_columns.append({"media":"Quartz","code":"Q","raw_col":c})
                elif "teflon" in label or "ptfe" in label:
                    media_columns.append({"media":"Teflon","code":"T","raw_col":c})
        # Remove duplicate detections while retaining the workbook's left-to-right order.
        media_columns=list({(x["media"],x["raw_col"]):(x) for x in media_columns}.values())
        media_columns.sort(key=lambda x:x["raw_col"])
        lane_count=len(media_columns)
        for lane in media_columns:
            raw_col=lane["raw_col"]
            # Read the test number above this media label only as source metadata.
            test_number=np.nan
            for hr in range(pr,raw_col and min(pr+3,ws.max_row)+1):
                mt=re.search(r"Test\s*(\d+)",str(ws.cell(hr,raw_col).value or ""),re.I)
                if mt:
                    test_number=int(mt.group(1));break
            # Match the converted g/km column by the same test heading. This remains
            # correct if Quartz and Teflon swap between Test 1 and Test 2.
            conv_col=None
            if pd.notna(test_number):
                for c in range(max(x["raw_col"] for x in media_columns)+1,ws.max_column+1):
                    if re.search(rf"Test\s*{int(test_number)}\b",str(ws.cell(pr,c).value or ""),re.I):
                        conv_col=c;break
            if conv_col is None:
                conv_col=raw_col+lane_count
            lane["test_number"]=test_number
            lane["conv_col"]=conv_col

        system=None
        for r in range(pr+1,er or ws.max_row+1):
            a=norm(ws.cell(r,1).value); sp=ws.cell(r,2).value
            # CHANGE: AVL has been replaced with the workbook section name Mass Emission.
            if "mass emission" in a or "avl system" in a:system="Mass Emission"
            elif "ftir" in a:system="FTIR"
            if not system or not sp:continue
            sp=str(sp).strip(); clean=re.sub(r"\s*\([^)]*\)","",sp).strip()
            stated_unit=explicit_species_unit(sp)
            raw_unit=stated_unit or ("ppm" if system=="FTIR" else ("g/km" if clean.upper()=="CO2" else "mg/km"))
            if raw_unit=="#/km" and clean.upper() not in {"PN","PARTICLE NUMBER"}: raw_unit="Unit not specified"
            # CHANGE: append by detected media identity; never assume C/E is Quartz
            # or D/F is Teflon.
            for lane in media_columns:
                raw_col,conv_col=lane["raw_col"],lane["conv_col"]
                raw=n(ws.cell(r,raw_col).value);conv=n(ws.cell(r,conv_col).value)
                m.append({"vehicle_id":vid,"test_number":lane["test_number"],
                    "filter_media":lane["media"],"filter_code":lane["code"],
                    "system":system,"category":"Pollutant","species":clean,"sample_type":"Result",
                    "raw_value":raw,"raw_unit":raw_unit,"converted_value":conv,"excel_value_text":exact_text(raw),
                    "unit_source":"Species label" if stated_unit else "Workbook column convention",
                    "source_row":r,"source_raw_column":raw_col,"source_converted_column":conv_col})
    # Robust laboratory-section extraction. Header/sample identifiers may occur
    # on the section row or in the next four rows; species labels may be in A or B.
    starts=[]
    for sec in ["Elements","Ions","Carbon","VOC","Carbonyl"]:
        r,c=header(ws,sec)
        if r:starts.append((r,sec))
    starts.sort()
    skip_labels={"","g/km","mg/km","test","sample","ambient","cation","anion","filter id","pollutants"}
    for i,(section_start,sec) in enumerate(starts):
        section_end=starts[i+1][0] if i+1<len(starts) else ws.max_row+1
        ids={}
        # Locate sample/ambient IDs anywhere near the top of the section.
        for hr in range(section_start,min(section_start+6,section_end)):
            for c in range(1,ws.max_column+1):
                parsed=filter_id(ws.cell(hr,c).value)
                if parsed:ids[c]=parsed
        # CHANGE: detect the workbook-provided Total column for each laboratory section.
        # The column position can differ between BS-IV and BS-VI sheets.
        total_columns=[]
        for hr in range(section_start,min(section_start+6,section_end)):
            for c in range(1,ws.max_column+1):
                if norm(ws.cell(hr,c).value)=="total":
                    unit_text=" ".join(str(ws.cell(ur,c).value or "") for ur in range(hr,min(hr+3,section_end)))
                    if "g/km" in unit_text.casefold() or hr==section_start:
                        total_columns.append(c)
        total_columns=sorted(set(total_columns))

        # Also discover simple Test 1 / Test 2 column headings.
        test_columns={}
        for hr in range(section_start,min(section_start+6,section_end)):
            for c in range(1,ws.max_column+1):
                match=re.search(r"Test\s*(\d+)",str(ws.cell(hr,c).value or ""),re.I)
                if match:test_columns[c]=int(match.group(1))
        for r in range(section_start+1,section_end):
            a=ws.cell(r,1).value;b=ws.cell(r,2).value
            # Prefer B, but support templates where the analyte/Total label is in A.
            species=b if b not in (None,"") else a
            if species in (None,""):continue
            species=str(species).strip()
            if norm(species) in skip_labels or norm(species)==norm(sec):continue
            # Ignore rows that are only IDs or test headings.
            if filter_id(species) or re.fullmatch(r"Test\s*\d+",species,re.I):continue
            emitted=False
            # CHANGE: always capture the reported Total g/km value independently of
            # Test/Sample/Ambient columns. PM composition can select this value basis.
            for total_col in total_columns:
                total_value=n(ws.cell(r,total_col).value)
                m.append({"vehicle_id":vid,"test_number":np.nan,"filter_code":None,
                    "filter_media":"Unknown","system":"Lab","category":sec,"species":species,
                    "sample_type":"Total g/km","raw_value":total_value,"raw_unit":"g/km",
                    "converted_value":total_value,"source_row":r,"source_column":total_col,
                    "value_basis":"Workbook Total g/km"})
                emitted=True
            if ids:
                by_test={}
                for c,parsed in ids.items():
                    value=n(ws.cell(r,c).value)
                    code=parsed.get("filter_code")
                    record={"vehicle_id":vid,"test_number":parsed["test_number"],"filter_code":code,
                        "filter_media":canonical_filter_media(code),"system":"Lab","category":sec,
                        "species":species,"sample_type":parsed["sample_type"],"raw_value":value,"raw_unit":"g/km","converted_value":value,
                        "source_row":r,"source_column":c}
                    m.append(record);emitted=True
                    by_test.setdefault(parsed["test_number"],{})[parsed["sample_type"]]=value
                for test_number,pair in by_test.items():
                    sample,ambient=pair.get("Sample",np.nan),pair.get("Ambient",np.nan)
                    net=sample-ambient if pd.notna(sample) and pd.notna(ambient) else np.nan
                    codes=[p.get("filter_code") for p in ids.values() if p.get("test_number")==test_number]
                    code=codes[0] if codes else None
                    m.append({"vehicle_id":vid,"test_number":test_number,"filter_code":code,
                        "filter_media":canonical_filter_media(code),"system":"Lab","category":sec,"species":species,
                        "sample_type":"Net","raw_value":net,"raw_unit":"g/km","converted_value":net,"source_row":r,"source_column":None})
            elif test_columns:
                for c,test_number in test_columns.items():
                    value=n(ws.cell(r,c).value)
                    if pd.notna(value):
                        m.append({"vehicle_id":vid,"test_number":test_number,"system":"Lab","category":sec,"species":species,
                            "sample_type":"Result","raw_value":value,"raw_unit":"g/km","converted_value":value,"source_row":r,"source_column":c});emitted=True
            if not emitted:
                # Last-resort scan: keep numeric values rather than silently losing Ions/Elements.
                numeric_cells=[(c,n(ws.cell(r,c).value)) for c in range(3,ws.max_column+1)]
                numeric_cells=[(c,v) for c,v in numeric_cells if pd.notna(v)]
                for sequence,(c,value) in enumerate(numeric_cells[:2],1):
                    m.append({"vehicle_id":vid,"test_number":sequence,"system":"Lab","category":sec,"species":species,
                        "sample_type":"Result","raw_value":value,"raw_unit":"g/km","converted_value":value,"source_row":r,"source_column":c})
    return meta,tests,filters,m

def parse_book(blob):
    wb=load_workbook(blob,data_only=True);sheets=[w for w in wb.worksheets if re.match(r"^V\d+$",w.title.strip(),re.I)]
    if not sheets and len(wb.worksheets)==1:sheets=wb.worksheets
    V=[];T=[];F=[];M=[]
    for w in sheets:
        v,t,f,m=parse_sheet(w);V.append(v);T+=t;F+=f;M+=m
    return tuple(map(pd.DataFrame,[V,T,F,M]))
def standardize(M):
    D=M.copy()
    # CHANGE: identify whether a laboratory value came from the workbook Total column.
    if "value_basis" not in D.columns:D["value_basis"]="Test/sample-derived g/km"
    D["value_basis"]=D["value_basis"].fillna("Test/sample-derived g/km")
    if "filter_code" not in D.columns:D["filter_code"]=None
    if "filter_media" not in D.columns:D["filter_media"]=D["filter_code"].map(canonical_filter_media)
    D["filter_media"]=D["filter_media"].fillna("Unknown").map(canonical_filter_media)
    D["value"]=D["raw_value"];D["display_unit"]=D["raw_unit"]
    D["excel_value_text"]=D["raw_value"].map(exact_text)
    invalid=D.display_unit.eq("#/km") & ~D.species.str.upper().isin(["PN","PARTICLE NUMBER"])
    D.loc[invalid,"display_unit"]="Unit not specified"
    return D

def fmt(v,u):
    return "Missing" if pd.isna(v) else f"{format_decimal(v)} {u}".strip()

def _species_key(value):return re.sub(r"[^a-z0-9]","",str(value or "").casefold())

def extract_loading_total_mass(filter_weights,vehicle_ids=None,test_numbers=None):
    """Teflon Loading Sample-Ambient in mg; BS-IV phase differences are summed per test."""
    empty_cols=["vehicle_id","mass_total_mg","mass_total_source_values","mass_total_method"]
    if filter_weights is None or filter_weights.empty:return pd.DataFrame(columns=empty_cols),pd.DataFrame()
    f=filter_weights.copy();f["media"]=f["filter_code"].map(canonical_filter_media)
    f=f[f["media"].eq("Teflon")&f["sample_code"].isin(["S","A"])].copy()
    if vehicle_ids:f=f[f["vehicle_id"].isin(vehicle_ids)]
    if test_numbers:f=f[f["test_number"].isin(test_numbers)]
    f["loading_mg_numeric"]=pd.to_numeric(f["loading_mg"],errors="coerce");f["role"]=f["sample_code"].map({"S":"Sample","A":"Ambient"});f["phase_key"]=f["phase"].fillna("WHOLE_TEST")
    phase=f.pivot_table(index=["vehicle_id","test_number","phase_key"],columns="role",values="loading_mg_numeric",aggfunc="mean").reset_index()
    for role in ["Sample","Ambient"]:
        if role not in phase:phase[role]=np.nan
    phase=phase.rename(columns={"Sample":"sample_loading_mg","Ambient":"ambient_loading_mg"});phase["phase_total_mg"]=phase["sample_loading_mg"]-phase["ambient_loading_mg"]
    phase["status"]=np.select([phase["sample_loading_mg"].isna(),phase["ambient_loading_mg"].isna(),phase["phase_total_mg"].eq(0)],["Missing Sample","Missing Ambient","Zero S-A"],default="Included")
    valid=phase[phase["status"].eq("Included")]
    audit=valid.groupby(["vehicle_id","test_number"],as_index=False).agg(sample_loading_mg=("sample_loading_mg","sum"),ambient_loading_mg=("ambient_loading_mg","sum"),mass_total_mg=("phase_total_mg","sum"),phases=("phase_key",lambda x:", ".join(map(str,x))))
    if audit.empty:return pd.DataFrame(columns=empty_cols),phase
    total=audit.groupby("vehicle_id",as_index=False).agg(mass_total_mg=("mass_total_mg","mean"),mass_total_source_values=("mass_total_mg","count"))
    total["mass_total_method"]="Teflon Loading S-A in mg; BS-IV phases summed per test; vehicle mean across tests"
    return total,audit

def calculate_pm_composition_all_mg(component_source,mass_total_source,test_master,selected_tests=None):
    """Convert every component from g/km to mg before mass balance and normalization."""
    components=["OC","EC","Elements","Ions"]
    d=component_source.copy();d["key"]=d["species"].map(_species_key)
    d["component"]=np.select([d["category"].eq("Carbon")&d["key"].eq("oc"),d["category"].eq("Carbon")&d["key"].eq("ec"),d["category"].eq("Elements"),d["category"].eq("Ions")],["OC","EC","Elements","Ions"],default="Exclude")
    structural={"","total","totalelements","elementstotal","totalions","ionstotal","cation","anion","gkm","mgkm"}
    d=d[d["component"].ne("Exclude")&~d["key"].isin(structural)].copy();d["value_g_km"]=pd.to_numeric(d["raw_value"],errors="coerce")
    d=d[d["value_g_km"].notna()&d["value_g_km"].ne(0)]
    distances=test_master[["vehicle_id","test_number","total_distance_km"]].copy();distances["total_distance_km"]=pd.to_numeric(distances["total_distance_km"],errors="coerce")
    if selected_tests:distances=distances[distances["test_number"].isin(selected_tests)]
    mean_distance=distances.groupby("vehicle_id",as_index=False)["total_distance_km"].mean().rename(columns={"total_distance_km":"vehicle_mean_distance_km"})
    d=d.merge(distances,on=["vehicle_id","test_number"],how="left").merge(mean_distance,on="vehicle_id",how="left")
    d["distance_used_km"]=d["total_distance_km"].fillna(d["vehicle_mean_distance_km"])
    d["component_value_mg"]=d["value_g_km"]*d["distance_used_km"]*1000.0
    # First calculate each test, then mean test mass per vehicle. Elements/Ions sum species within each test.
    carbon=d[d["component"].isin(["OC","EC"])].groupby(["vehicle_id","test_number","component"],dropna=False,as_index=False).agg(test_component_mg=("component_value_mg","mean"))
    bulk=d[d["component"].isin(["Elements","Ions"])].groupby(["vehicle_id","test_number","component"],dropna=False,as_index=False).agg(test_component_mg=("component_value_mg","sum"))
    test_components=pd.concat([carbon,bulk],ignore_index=True)
    vehicle_long=test_components.groupby(["vehicle_id","component"],as_index=False).agg(component_mass_mg=("test_component_mg","mean"),tests_used=("test_component_mg","count"))
    vm=vehicle_long.pivot(index="vehicle_id",columns="component",values="component_mass_mg").reset_index()
    for c in components:
        if c not in vm:vm[c]=np.nan
    vm=vm.merge(mass_total_source,on="vehicle_id",how="outer")
    # CHANGE: missing components are not treated as measured zero. Identified mass is
    # the sum of every available component; Unidentified is Total Mass minus that sum.
    # Build one unambiguous component matrix. This is robust against duplicate
    # labels introduced by workbook merges and newer pandas assignment rules.
    component_matrix=pd.DataFrame(index=vm.index)
    for component in components:
        selected=vm.loc[:,np.asarray(vm.columns,dtype=object)==component]
        if selected.shape[1]==0:
            component_matrix[component]=np.nan
        else:
            # If duplicate component columns exist, use the first non-missing value row-wise.
            component_matrix[component]=selected.bfill(axis=1).iloc[:,0]
            vm[component]=component_matrix[component]
    missing_mask=component_matrix.isna()
    vm["available_component_count"]=component_matrix.notna().sum(axis=1).astype(int)
    vm["missing_component_count"]=missing_mask.sum(axis=1).astype(int)
    # Use positional iteration rather than DataFrame.apply so assignment always
    # receives a one-dimensional Series, including for empty and duplicate-label cases.
    vm["missing_components"]=[
        ", ".join(component for component,is_missing in zip(components,row) if bool(is_missing))
        for row in missing_mask.to_numpy(dtype=bool)
    ]
    vm["identified_mass_mg"]=component_matrix.sum(axis=1,min_count=1)
    vm["Unidentified"]=vm["mass_total_mg"]-vm["identified_mass_mg"]
    vm["status"]=np.select([
        vm["mass_total_mg"].isna(),vm["mass_total_mg"].eq(0),vm["available_component_count"].eq(0),
        vm["missing_component_count"].gt(0)],
        ["Missing Total Mass","Zero Total Mass","No component available","Included with missing component(s)"],
        default="Included - complete")
    valid=vm[vm["status"].isin(["Included - complete","Included with missing component(s)"])].copy()
    if valid.empty:return vm,d,test_components,pd.DataFrame(),pd.DataFrame(index=components+["Unidentified","Sum"]),pd.DataFrame()
    nl=valid.melt(id_vars=["vehicle_id","mass_total_mg","status","missing_components"],
        value_vars=components+["Unidentified"],var_name="component",value_name="component_mass_mg")
    nl["component_was_missing"]=nl["component_mass_mg"].isna()
    # Preserve the missing marker, but use zero contribution for compositional closure.
    # The unmeasured balance is already assigned to Unidentified for that vehicle.
    nl["fraction_mass_mg"]=nl["component_mass_mg"].fillna(0.0)
    nl["vehicle_fraction"]=nl["fraction_mass_mg"]/nl["mass_total_mg"]
    nl["fraction_status"]=np.where(nl["component_was_missing"],
        "Missing component; zero contribution used only for fraction closure","Included")
    summary=nl.groupby("component",as_index=False).agg(
        composite_fraction=("vehicle_fraction","mean"),
        vehicles=("vehicle_id","nunique"),
        selected_vehicles=("vehicle_id","nunique"),
        missing_vehicle_values=("component_was_missing","sum"))
    order={"OC":1,"EC":2,"Elements":3,"Ions":4,"Unidentified":5};summary["o"]=summary["component"].map(order);summary=summary.sort_values("o").drop(columns="o")
    matrix=nl.pivot(index="component",columns="vehicle_id",values="vehicle_fraction").reindex(components+["Unidentified"]);matrix["Composite"]=summary.set_index("component")["composite_fraction"];matrix.loc["Sum"]=matrix.sum(axis=0,min_count=1)
    return vm,d,test_components,nl,matrix,summary

def vehicle_means_from_selected_basis(frame,unit):
    """Mean species values per vehicle, then unweighted mean across vehicles."""
    # CHANGE: Elements/Ions/Carbon use the selected g/km basis, including the
    # workbook-provided Total g/km column. Negative values are retained; zeros are excluded.
    d=frame.copy();d["species_key"]=d["species"].map(_species_key)
    d["component"]=np.select([
        d["category"].eq("Carbon")&d["species_key"].eq("ec"),
        d["category"].eq("Carbon")&d["species_key"].eq("oc"),
        d["category"].eq("Ions"),d["category"].eq("Elements")],
        ["EC","OC","Ions","Elements"],default="Exclude")
    structural={"","total","totalelements","elementstotal","totalions","ionstotal","cation","anion","gkm","mgkm"}
    d=d[d["component"].ne("Exclude") & ~d["species_key"].isin(structural)].copy()
    factor=1000 if unit=="mg/km" else 1
    d["display_value"]=pd.to_numeric(d["raw_value"],errors="coerce")*factor;d["display_unit"]=unit
    d["value_status"]=np.select([d["display_value"].isna(),d["display_value"].eq(0)],
        ["Missing/non-numeric; excluded","Zero; excluded"],default="Included (signed value preserved)")
    included=d[d["display_value"].notna() & d["display_value"].ne(0)].copy()
    vehicle_means=included.groupby(["vehicle_id","component"],as_index=False).agg(
        vehicle_mean=("display_value","mean"),source_values=("display_value","count"),
        minimum=("display_value","min"),maximum=("display_value","max"),
        negative_values=("display_value",lambda x:int((x<0).sum())))
    required=pd.MultiIndex.from_product([sorted(frame["vehicle_id"].dropna().unique()),["EC","OC","Ions","Elements"]],names=["vehicle_id","component"]).to_frame(index=False)
    vehicle_means=required.merge(vehicle_means,on=["vehicle_id","component"],how="left")
    vehicle_means["vehicle_status"]=np.where(vehicle_means["vehicle_mean"].notna(),"Included in category mean","No non-zero numeric values")
    valid=vehicle_means[vehicle_means["vehicle_mean"].notna()]
    summary=valid.groupby("component",as_index=False).agg(category_mean=("vehicle_mean","mean"),
        vehicle_mean_sum=("vehicle_mean","sum"),vehicles_in_mean=("vehicle_id","nunique"),
        minimum_vehicle_mean=("vehicle_mean","min"),maximum_vehicle_mean=("vehicle_mean","max"),
        standard_deviation_vehicle_means=("vehicle_mean","std"))
    if not summary.empty:
        summary["pie_magnitude"]=summary["category_mean"].abs()
        magnitude_total=summary["pie_magnitude"].sum()
        summary["pie_share_percent"]=np.where(magnitude_total>0,summary["pie_magnitude"]/magnitude_total*100,np.nan)
        summary["exact_category_mean"]=summary["category_mean"].map(exact_text)
        summary["mean_formula_text"]=summary.apply(lambda r:f"{exact_text(r['vehicle_mean_sum'])} / {int(r['vehicles_in_mean'])} = {exact_text(r['category_mean'])} {unit}",axis=1)
    return summary,vehicle_means,d

def component_totals(frame):
    """Build one EC/OC/Ions/Elements value per vehicle-test with audit method."""
    rows=[]
    for (vehicle,test),g in frame.groupby(["vehicle_id","test_number"],dropna=False):
        for component,section in [("EC","Carbon"),("OC","Carbon"),("Ions","Ions"),("Elements","Elements")]:
            part=g[g["category"].eq(section)].copy();part["key"]=part["species"].map(_species_key)
            if component in {"EC","OC"}:
                chosen=part[part["key"].eq(component.casefold())];method=f"Reported {component} row under Carbon"
            else:
                total_keys={"total",f"total{section.casefold()}",f"{section.casefold()}total"}
                chosen=part[part["key"].isin(total_keys)];method=f"Reported Total row under {section}"
                if chosen["raw_value"].notna().sum()==0:
                    chosen=part[~part["key"].isin({"total","cation","anion","gkm","mgkm"})]
                    method=f"Fallback sum of {section} species because Total row is absent"
            vals=chosen["raw_value"].dropna()
            value=vals.sum(min_count=1) if len(vals) else np.nan
            rows.append({"vehicle_id":vehicle,"test_number":test,"component":component,"source_value_g_km":value,
                "calculation_method":method if len(vals) else "Missing","source_rows":len(vals)})
    return pd.DataFrame(rows)

def pie_mean_calculation_workbook(summary,coverage,source_records,unit,filters_used):
    """Export workbook Total g/km, vehicle means and category pie calculations."""
    output=io.BytesIO();calculation=summary.copy();detail=coverage.copy()
    if not calculation.empty:
        magnitude_total=calculation["pie_magnitude"].sum()
        calculation["pie_formula_text"]=calculation.apply(
            lambda r:f"ABS({exact_text(r['category_mean'])}) / {exact_text(magnitude_total)} x 100 = {exact_text(r['pie_share_percent'])}%",axis=1)
    method=pd.DataFrame([
        ["Step 1","Select Workbook Total g/km or Calculated Net g/km using the PM value basis filter."],
        ["Step 2","For the Total basis, read values directly from each section's Total column, regardless of its column position."],
        ["Step 3","For each vehicle, Elements = mean of non-zero individual element Total g/km values."],
        ["Step 4","For each vehicle, EC and OC remain separate and use their respective Total g/km values."],
        ["Step 5","For each vehicle, Ions = mean of non-zero individual cation and anion Total g/km values."],
        ["Step 6","Negative values are retained; zero, missing and non-numeric values are excluded."],
        ["Step 7","Category mean = sum of individual vehicle means / number of vehicles with a valid mean."],
        ["Step 8","Pie magnitude share = absolute category mean / sum of absolute category means x 100."],
        ["Display unit",unit]],columns=["Item","Description"])
    flags=detail[detail["vehicle_status"].ne("Included in category mean")].copy()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        calculation.to_excel(writer,sheet_name="Category_Mean_and_Pie",index=False)
        detail.to_excel(writer,sheet_name="Vehicle_Component_Means",index=False)
        flags.to_excel(writer,sheet_name="Missing_Vehicle_Means",index=False)
        source_records.to_excel(writer,sheet_name="Species_Source_Data",index=False)
        pd.DataFrame([filters_used]).to_excel(writer,sheet_name="Filters_Used",index=False)
        method.to_excel(writer,sheet_name="Calculation_Method",index=False)
        for sheet_name in writer.book.sheetnames:
            ws=writer.book[sheet_name];ws.freeze_panes="A2";ws.auto_filter.ref=ws.dimensions
            for cell in ws[1]:
                cell.font=cell.font.copy(bold=True,color="FFFFFF")
                cell.fill=cell.fill.copy(fill_type="solid",fgColor="173F4A")
            for cells in ws.columns:
                ws.column_dimensions[cells[0].column_letter].width=min(60,max(12,max(len(str(c.value or "")) for c in list(cells)[:250])+2))
    return output.getvalue(),calculation

def export_buttons(fig,data,key):
    a,b=st.columns(2)
    with a:st.download_button("Export interactive chart HTML",fig.to_html(full_html=True,include_plotlyjs="cdn").encode(),f"{key}.html","text/html",key=f"h_{key}")
    with b:st.download_button("Export chart data CSV",data.to_csv(index=False).encode(),f"{key}.csv","text/csv",key=f"c_{key}")

MODEL_UID="0a740cd20bfd4107a1e3c9fbcc5fe70b"
MODEL_URL=f"https://sketchfab.com/models/{MODEL_UID}/embed?autostart=1&ui_theme=dark&ui_hint=0&ui_controls=1&ui_infos=0&ui_watermark=1"
MODEL_PAGE=f"https://sketchfab.com/3d-models/engine-exploded-view-{MODEL_UID}"

def render_efd_frontend(payload: dict[str, Any] | None = None, height: int = 3000, decimal_places: int = 5) -> None:
    """Render the website and accept data already calculated by the base dashboard."""
    data = payload or SAMPLE_PAYLOAD
    data["decimal_places"]=int(decimal_places)
    data_json = json.dumps(data, ensure_ascii=True).replace("</", "<\\/")
    model_url = json.dumps(MODEL_URL)
    model_page = json.dumps(MODEL_PAGE)

    html = r'''<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
:root{--ink:#07131d;--navy:#0a2131;--panel:#0d2839;--line:rgba(180,225,238,.15);--muted:#8ba6b5;--white:#f3fbff;--cyan:#58d5ed;--green:#45d6a0;--orange:#ff935c}
*{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:#06121b;color:var(--white);font-family:Inter,Segoe UI,Arial,sans-serif;overflow-x:hidden}.noise{position:fixed;inset:0;pointer-events:none;opacity:.035;background-image:url("data:image/svg+xml,%3Csvg viewBox='0 0 180 180' xmlns='http://www.w3.org/2000/svg'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='.9' numOctaves='3' stitchTiles='stitch'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)' opacity='.5'/%3E%3C/svg%3E")}.nav{position:fixed;z-index:50;top:14px;left:50%;transform:translateX(-50%);width:min(1180px,calc(100% - 28px));display:flex;align-items:center;justify-content:space-between;padding:10px 12px 10px 18px;border:1px solid var(--line);border-radius:18px;background:rgba(6,18,27,.78);backdrop-filter:blur(18px);box-shadow:0 14px 60px rgba(0,0,0,.35)}.mark{display:flex;align-items:center;gap:9px;font-weight:800;letter-spacing:.12em}.miniD{width:24px;height:27px;border:2px solid var(--cyan);border-left-width:7px;border-radius:2px 14px 14px 2px;box-shadow:0 0 18px rgba(88,213,237,.35)}.links{display:flex;gap:8px}.links a,.cta{color:#cfe2eb;text-decoration:none;font-size:12px;padding:9px 12px;border-radius:10px}.links a:hover{background:rgba(255,255,255,.06)}.cta{background:var(--cyan);color:#06202a;font-weight:800;border:0;cursor:pointer}.hero{min-height:100vh;display:grid;place-items:center;padding:110px 24px 60px;position:relative;background:radial-gradient(circle at 70% 42%,rgba(29,141,165,.2),transparent 35%),linear-gradient(135deg,#07151f,#06111a)}.heroGrid{width:min(1220px,100%);display:grid;grid-template-columns:1fr 1.08fr;align-items:center;gap:54px}.eyebrow{color:var(--cyan);font-size:11px;letter-spacing:.24em;font-weight:800;text-transform:uppercase}.hero h1{font-size:clamp(54px,8vw,104px);line-height:.86;letter-spacing:-.07em;margin:18px 0 25px}.hero h1 span{display:block;color:transparent;-webkit-text-stroke:1px #93b8c8}.hero p{color:#9bb1bd;line-height:1.75;max-width:650px;font-size:15px}.heroActions{display:flex;gap:10px;margin-top:28px}.btn{display:inline-flex;align-items:center;gap:8px;text-decoration:none;padding:12px 16px;border-radius:12px;font-size:12px;font-weight:800;border:1px solid var(--line);color:#d7ebf3}.btn.primary{background:var(--cyan);color:#06202a;border-color:var(--cyan)}.logoStage{height:620px;position:relative;display:flex;align-items:center;justify-content:center;perspective:1200px}.efdLogo{display:flex;align-items:center;font-size:clamp(75px,11vw,150px);font-weight:900;letter-spacing:-.08em;text-shadow:0 16px 50px rgba(0,0,0,.48)}.engineD{width:clamp(148px,22vw,270px);height:clamp(205px,30vw,370px);margin-left:12px;border:3px solid rgba(120,225,244,.65);border-left-width:24px;border-radius:4px 50% 50% 4px;overflow:hidden;position:relative;background:#091824;box-shadow:0 0 0 9px rgba(88,213,237,.05),0 40px 100px rgba(0,0,0,.55)}.engineD iframe{position:absolute;inset:-8%;width:116%;height:116%;border:0;filter:saturate(.9) contrast(1.08)}.engineD:after{content:"D";position:absolute;inset:0;display:grid;place-items:end center;padding-bottom:10px;font-size:10px;letter-spacing:.28em;color:#c5f6ff;background:linear-gradient(transparent 72%,rgba(2,12,18,.72));pointer-events:none}.scrollCue{position:absolute;bottom:25px;font-size:10px;letter-spacing:.2em;color:#6f8d9c}.section{padding:110px 24px}.wrap{width:min(1180px,100%);margin:auto}.sectionHead{display:grid;grid-template-columns:1fr 1fr;gap:28px;margin-bottom:48px}.section h2{font-size:clamp(34px,5vw,62px);letter-spacing:-.045em;line-height:1;margin:0}.sectionHead p{color:var(--muted);line-height:1.8;margin:0}.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.card{border:1px solid var(--line);border-radius:22px;background:linear-gradient(145deg,rgba(15,45,62,.92),rgba(7,22,32,.92));box-shadow:0 22px 80px rgba(0,0,0,.22)}.kpi{padding:22px}.kpi small{color:var(--muted);text-transform:uppercase;letter-spacing:.14em;font-size:9px}.kpi strong{display:block;font-size:32px;margin-top:7px}.explodeSection{min-height:135vh;position:relative;background:linear-gradient(#06121b,#081923 55%,#06121b)}.sticky{position:sticky;top:0;height:100vh;display:grid;place-items:center;overflow:hidden}.explodeWrap{width:min(1200px,100%);height:100%;position:relative}.explodeTitle{position:absolute;left:18px;top:95px;z-index:5}.explodeTitle h2{max-width:600px}.explodeTitle p{color:var(--muted);max-width:520px;line-height:1.7}.core{position:absolute;left:50%;top:54%;transform:translate(-50%,-50%);width:138px;height:138px;border-radius:50%;display:grid;place-items:center;background:radial-gradient(circle at 35% 25%,#e9fdff,#34cce8 22%,#0d5265 60%,#07131d);box-shadow:0 0 90px rgba(88,213,237,.36);font-weight:900;font-size:26px;letter-spacing:.08em}.orbit{position:absolute;left:50%;top:54%;width:230px;height:230px;border:1px solid rgba(88,213,237,.12);border-radius:50%;transform:translate(-50%,-50%)}.part{position:absolute;left:50%;top:54%;width:185px;padding:18px;border-radius:22px;border:1px solid var(--line);background:rgba(8,28,40,.89);backdrop-filter:blur(14px);transform:translate(-50%,-50%);transition:box-shadow .25s}.part:hover{box-shadow:0 12px 70px rgba(0,0,0,.5)}.part .ball{width:35px;height:35px;border-radius:50%;margin-bottom:14px}.part b{display:block;font-size:18px}.part small{color:var(--muted)}.part .metric{font-size:28px;font-weight:800;margin-top:9px}.process{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.step{padding:24px}.num{font-size:10px;color:var(--cyan);letter-spacing:.18em}.step h3{font-size:18px;margin:30px 0 10px}.step p{color:var(--muted);font-size:12px;line-height:1.7}.dashboard{background:#07151e}.dashboardGrid{display:grid;grid-template-columns:1.6fr 1fr;gap:14px}.chartCard{padding:22px}.barRow{display:grid;grid-template-columns:70px 1fr 58px;gap:10px;align-items:center;margin:15px 0;font-size:11px}.bar{height:8px;border-radius:999px;background:#132f3f;overflow:hidden}.bar i{display:block;height:100%;background:linear-gradient(90deg,var(--cyan),var(--green));border-radius:inherit}.syncList{padding:22px}.syncItem{padding:14px 0;border-bottom:1px solid var(--line);display:flex;justify-content:space-between;font-size:12px}.syncItem span{color:var(--muted)}.footer{padding:60px 24px;border-top:1px solid var(--line);color:#7893a1;font-size:11px}.attribution{margin-top:22px;font-size:10px;color:#688694}.attribution a{color:#8ddff0}.reveal{opacity:0;transform:translateY(24px);transition:opacity .7s,transform .7s}.reveal.visible{opacity:1;transform:none}@media(max-width:900px){.heroGrid,.sectionHead,.dashboardGrid{grid-template-columns:1fr}.logoStage{height:480px}.kpis,.process{grid-template-columns:1fr 1fr}.links{display:none}.part{width:145px;padding:13px}.part .metric{font-size:22px}}@media(max-width:560px){.kpis,.process{grid-template-columns:1fr}.engineD{width:155px;height:220px}.efdLogo{font-size:72px}.explodeTitle{top:82px}.part{width:118px}.part p{display:none}}
</style>
</head>
<body>
<div class="noise"></div>
<nav class="nav"><div class="mark"><span>E F</span><span class="miniD"></span></div><div class="links"><a href="#story">Project</a><a href="#explode">Composition</a><a href="#platform">Dashboard</a></div><a class="cta" href="#platform">Open analytics</a></nav>
<section class="hero"><div class="heroGrid"><div><div class="eyebrow">Automotive emissions intelligence</div><h1>Emission <span>Factor</span> Development</h1><p>From a controlled driving cycle to a defensible emission factor. EFD links vehicle metadata, test cycles, filter media, mass emissions, FTIR, elemental composition, ions and carbon into one traceable analytical system.</p><div class="heroActions"><a class="btn primary" href="#explode">Explore the model</a><a class="btn" href="#platform">View dashboard architecture</a></div></div><div class="logoStage"><div class="efdLogo"><span>E</span><span>F</span><div class="engineD"><iframe title="Engine exploded view used as the D in EFD" src=__MODEL_URL__ allow="autoplay; fullscreen; xr-spatial-tracking" allowfullscreen></iframe></div></div></div></div><div class="scrollCue">SCROLL TO EXPLODE</div></section>
<section id="story" class="section"><div class="wrap"><div class="sectionHead reveal"><h2>One project. A complete chain of evidence.</h2><p>The visual language moves from vehicle and engine hardware to measurement, interpretation and publication. Every object represents a stage that already exists in the base dashboard and can be linked to the same filtered dataset.</p></div><div class="kpis reveal"><div class="card kpi"><small>Vehicle category</small><strong id="kVehicle">-</strong></div><div class="card kpi"><small>BS norm</small><strong id="kBs">-</strong></div><div class="card kpi"><small>Vehicles</small><strong id="kVehicles">0</strong></div><div class="card kpi"><small>Tests</small><strong id="kTests">0</strong></div></div></div></section>
<section id="explode" class="explodeSection"><div class="sticky"><div class="explodeWrap"><div class="explodeTitle"><div class="eyebrow">Scroll-driven analytical model</div><h2>Disassemble PM into what it is made of.</h2><p>Scroll through the section to separate Ions, Elements, Carbon EC and Carbon OC. Component size and values are supplied by the existing PM Composition calculation.</p></div><div class="orbit"></div><div class="core">PM</div><div id="parts"></div></div></div></section>
<section class="section"><div class="wrap"><div class="sectionHead reveal"><h2>From test cell to decision-ready factor.</h2><p>The frontend is a navigational shell. The current Python workbook parser, Total g/km rules, vehicle means, category means, negative-value treatment and zero exclusion remain the source of truth.</p></div><div class="process reveal"><div class="card step"><div class="num">01 / TEST</div><h3>Vehicle and cycle</h3><p>Vehicle class, BS norm, fuel, test cycle, volume, distance and filter identity.</p></div><div class="card step"><div class="num">02 / MEASURE</div><h3>Mass emission</h3><p>Quartz RAW and Teflon Dilute lanes, FTIR results and test-to-media alignment.</p></div><div class="card step"><div class="num">03 / RESOLVE</div><h3>PM composition</h3><p>Elements, cations, anions, EC and OC resolved using workbook Total g/km data.</p></div><div class="card step"><div class="num">04 / PUBLISH</div><h3>Emission factor</h3><p>Filters, comparisons, calculation audits, export packages and executive views.</p></div></div></div></section>
<section id="platform" class="section dashboard"><div class="wrap"><div class="sectionHead reveal"><h2>A frontend ready to synchronize with the base dashboard.</h2><p>Use this website as a landing and exploration layer. Keep the analytical tabs in Streamlit, or expose the same normalized data through FastAPI when a separate production frontend is required.</p></div><div class="dashboardGrid reveal"><div class="card chartCard"><div class="eyebrow">Current mass emission snapshot</div><div id="bars"></div></div><div class="card syncList"><div class="eyebrow">Connected modules</div><div class="syncItem"><b>Overview</b><span>Ready</span></div><div class="syncItem"><b>Comparative analysis</b><span>Ready</span></div><div class="syncItem"><b>PM composition</b><span>Ready</span></div><div class="syncItem"><b>Mass Emission and FTIR</b><span>Ready</span></div><div class="syncItem"><b>Speciation and exports</b><span>Ready</span></div></div></div><div class="attribution">3D model attribution: <a id="modelCredit" target="_blank" rel="noopener">engine exploded view</a> by rondinellisophia, licensed under CC Attribution 4.0. The model is embedded from Sketchfab and is not redistributed by this application.</div></div></section>
<footer class="footer"><div class="wrap">EFD ANALYTICS / PROFESSIONAL FRONTEND CONCEPT / DATA AND CALCULATION LOGIC REMAIN IN PYTHON</div></footer>
<script>
const DATA=__DATA__;const MODEL_PAGE=__MODEL_PAGE__;
document.getElementById('kVehicle').textContent=DATA.vehicle_category||'All';document.getElementById('kBs').textContent=DATA.bs_norm||'All';document.getElementById('kVehicles').textContent=DATA.vehicles||0;document.getElementById('kTests').textContent=DATA.tests||0;document.getElementById('modelCredit').href=MODEL_PAGE;
const angles=[-145,-35,35,145];const parts=document.getElementById('parts');parts.innerHTML=DATA.components.map((g,i)=>`<article class="part" data-i="${i}" style="--c:${g.color}"><div class="ball" style="background:radial-gradient(circle at 30% 25%,white,${g.color} 28%,#07131d);box-shadow:0 0 30px ${g.color}66"></div><small>${g.short}</small><b>${g.label}</b><div class="metric" style="color:${g.color}">${Number(g.share).toFixed(DATA.decimal_places)}%</div><p style="color:#7896a5;font-size:10px">${Number(g.mean).toFixed(DATA.decimal_places)} g/km / ${g.count} records</p></article>`).join('');
const maxVal=Math.max(...DATA.mass_emission.map(x=>Math.max(Math.abs(x.test_1),Math.abs(x.test_2))),1);document.getElementById('bars').innerHTML=DATA.mass_emission.map(x=>`<div class="barRow"><b>${x.pollutant}</b><div class="bar"><i style="width:${Math.max(2,Math.abs(x.test_1)/maxVal*100)}%"></i></div><span>${x.test_1} ${x.unit}</span></div>`).join('');
function updateExplode(){const sec=document.getElementById('explode');const r=sec.getBoundingClientRect();const range=sec.offsetHeight-innerHeight;const p=Math.max(0,Math.min(1,-r.top/Math.max(range,1)));document.querySelectorAll('.part').forEach((el,i)=>{const a=angles[i]*Math.PI/180;const distance=90+p*Math.min(innerWidth*.31,360);const x=Math.cos(a)*distance;const y=Math.sin(a)*distance*.68;const rz=(i%2?1:-1)*p*10;el.style.transform=`translate(-50%,-50%) translate(${x}px,${y}px) rotate(${rz}deg) scale(${.84+p*.16})`;el.style.opacity=.58+p*.42});}
const observer=new IntersectionObserver(es=>es.forEach(e=>e.target.classList.toggle('visible',e.isIntersecting)),{threshold:.15});document.querySelectorAll('.reveal').forEach(e=>observer.observe(e));addEventListener('scroll',updateExplode,{passive:true});addEventListener('resize',updateExplode);updateExplode();
</script>
</body></html>'''
    html = html.replace("__DATA__", data_json)
    html = html.replace("__MODEL_URL__", model_url)
    html = html.replace("__MODEL_PAGE__", model_page)
    components.html(html, height=height, scrolling=True)


st.markdown('<div class="efd-hero"><h1>Emission Factor Development Analytics</h1><p>Exact workbook values, media-aware Mass Emission, traceable vehicle metadata, FTIR, PM composition and export-ready analytical evidence.</p></div>',unsafe_allow_html=True)
with st.sidebar:
    uploads=st.file_uploader("Upload Excel workbook(s)",type=["xlsx","xlsm"],accept_multiple_files=True)
    neg=st.selectbox("Negative net values",["Preserve signed values","Show negative as zero"])
    theme=st.selectbox("Chart theme",["plotly_white","plotly_dark","seaborn","ggplot2"])
    font_size=st.slider("Chart font size",9,24,13)
    title_size=st.slider("Chart title size",14,34,22)
    show_labels=st.checkbox("Show exact value labels",True)
    # CHANGE: increase/decrease decimal precision from one global control.
    decimal_places=st.number_input(
        "Decimal places",
        min_value=0,
        max_value=12,
        value=5,
        step=1,
        key="decimal_places",
        help="Use the minus/plus controls to decrease or increase displayed decimals. Calculations and source values remain unchanged.",
    )
if not uploads:st.info("Upload workbook(s) containing vehicle sheets such as V13, V16 or V73.");st.stop()
Vs=[];Ts=[];Fs=[];Ms=[]
for f in uploads:
    try:
        v,t,w,m=parse_book(io.BytesIO(f.getvalue()));Vs.append(v);Ts.append(t);Fs.append(w);Ms.append(m)
    except Exception as e:st.error(f"{f.name}: {e}")
if not Vs:st.stop()
V=pd.concat(Vs,ignore_index=True);T=pd.concat(Ts,ignore_index=True);F=pd.concat(Fs,ignore_index=True);D=standardize(pd.concat(Ms,ignore_index=True))
# Enforce the project fuel grouping after all workbooks are combined.
if "fuel_reported" not in V.columns: V["fuel_reported"]=V.get("fuel")
_fuel_fix=V["fuel_reported"].apply(canonical_fuel)
V["fuel"]=_fuel_fix.map(lambda item:item[0])
V["fuel_correction_mark"]=_fuel_fix.map(lambda item:item[1])
if "vehicle_type_reported" not in V.columns: V["vehicle_type_reported"]=V.get("vehicle_type")
_vehicle_type_fix=V["vehicle_type_reported"].apply(canonical_vehicle_type)
V["vehicle_type"]=_vehicle_type_fix.map(lambda item:item[0])
V["vehicle_type_correction_mark"]=_vehicle_type_fix.map(lambda item:item[1])
# Attach corrected fuel and vehicle-type metadata exactly once.
if "bs_norm_reported" not in V.columns: V["bs_norm_reported"]=V.get("bs_norm")
V["bs_norm"]=V["bs_norm_reported"].apply(canonical_bs_norm)
classification_columns=["vehicle_id","fuel_reported","fuel","fuel_correction_mark","vehicle_type_reported","vehicle_type","vehicle_type_correction_mark","bs_norm_reported","bs_norm"]
classification_meta=V[classification_columns].drop_duplicates("vehicle_id")
D=D.drop(columns=[c for c in classification_columns if c!="vehicle_id"],errors="ignore").merge(classification_meta,on="vehicle_id",how="left",validate="many_to_one")
with st.sidebar:
    vids=sorted(V.vehicle_id.unique());selected_v=st.multiselect("Vehicle ID",vids,vids)
    order=["Quartz","Teflon","Unknown"]
    media_available=[x for x in order if x in set(D["filter_media"].dropna())]
    selected_media=st.multiselect("Filter media",media_available,media_available)
Vf=V[V.vehicle_id.isin(selected_v)]
Df=D[D.vehicle_id.isin(selected_v)].copy()
if selected_media:Df=Df[Df["filter_media"].isin(selected_media)]
tabs=st.tabs(["EFD Experience","Overview","Comparative Analysis","PM Composition","Vehicle & Tests","Mass Emission","FTIR","PM Reconstruction","Speciation","Export"])
with tabs[0]:
    pm_seed=Df[(Df["system"]=="Lab")&Df["category"].isin(["Elements","Ions","Carbon"])&Df["sample_type"].isin(["Total g/km","Net"])].copy()
    if not pm_seed.empty:
        preferred="Total g/km" if pm_seed["sample_type"].eq("Total g/km").any() else "Net"
        pm_seed=pm_seed[pm_seed["sample_type"].eq(preferred)]
        seed_summary,_,_=vehicle_means_from_selected_basis(pm_seed,"g/km")
    else: seed_summary=pd.DataFrame()
    styles={"Ions":("ions","ION","#36C5F0",13),"Elements":("elements","ELM","#FF8A4C",41),"EC":("ec","EC","#A78BFA",1),"OC":("oc","OC","#35D39A",1)}
    frontend_components=[]
    for name,(cid,short,color,count) in styles.items():
        row=seed_summary[seed_summary["component"].eq(name)] if not seed_summary.empty else pd.DataFrame()
        frontend_components.append({"id":cid,"label":name if name not in {"EC","OC"} else f"Carbon {name}","short":short,"color":color,"share":float(row.iloc[0]["pie_share_percent"]) if not row.empty else 0.0,"mean":float(row.iloc[0]["category_mean"]) if not row.empty else 0.0,"count":count})
    mass_rows=Df[Df["system"].eq("Mass Emission")].copy()
    mass_snapshot=[]
    for pollutant in ["PM","NOx","CO","CO2"]:
        z=mass_rows[mass_rows["species"].astype(str).str.upper().eq(pollutant.upper())]
        if not z.empty:
            vals=z.groupby("filter_media")["converted_value"].mean()
            mass_snapshot.append({"pollutant":pollutant,"test_1":float(vals.get("Quartz",0) or 0),"test_2":float(vals.get("Teflon",0) or 0),"unit":"g/km"})
    payload={"project":"Emission Factor Development","basis":preferred if not pm_seed.empty else "Available data","vehicle_category":", ".join(sorted(Vf["vehicle_type"].dropna().astype(str).unique())) or "All","bs_norm":", ".join(sorted(Vf["bs_norm"].dropna().astype(str).unique())) or "All","fuel":", ".join(sorted(Vf["fuel"].dropna().astype(str).unique())) or "All","vehicles":int(Vf["vehicle_id"].nunique()),"tests":int(T[T["vehicle_id"].isin(selected_v)][["vehicle_id","test_number"]].drop_duplicates().shape[0]),"components":frontend_components,"mass_emission":mass_snapshot}
    render_efd_frontend(payload,height=3000,decimal_places=decimal_places)

with tabs[1]:
    c=st.columns(5);c[0].metric("Vehicles",Vf.vehicle_id.nunique());c[1].metric("Tests",len(T[T.vehicle_id.isin(selected_v)]));c[2].metric("Measurements",len(Df));c[3].metric("Fuel corrections",int(Vf.fuel_correction_mark.astype(str).str.contains("Corrected|standardized",case=False,regex=True).sum()));c[4].metric("Vehicle-type corrections",int(Vf.vehicle_type_correction_mark.astype(str).str.contains("Corrected|standardized",case=False,regex=True).sum()))
    st.subheader("Fuel-type correction review")
    st.caption("Original fuel text is preserved. Petrol, Gasoline, Petrol E20, Gasoline E20 and equivalent case/spacing variants are grouped as Gasoline E20.")
    st.dataframe(Vf[["vehicle_id","fuel_reported","fuel","fuel_correction_mark","vehicle_type_reported","vehicle_type","vehicle_type_correction_mark"]].drop_duplicates(),use_container_width=True,hide_index=True)
    st.subheader("Vehicle-type correction review")
    st.caption("Original vehicle-type text is preserved. All recognized descriptions are mapped to the approved classes: 2W, Autos, 3WG, Cars-P, MUV, LCV, HCV and Buses. Unrecognized entries are marked Unmapped for review.")
    approved_vehicle_types=["2W","Autos","3WG","Cars-P","MUV","LCV","HCV","Buses"]
    st.code(" | ".join(approved_vehicle_types),language=None)
    st.dataframe(Vf[["vehicle_id","vehicle_type_reported","vehicle_type","vehicle_type_correction_mark"]].drop_duplicates(),use_container_width=True,hide_index=True)
with tabs[2]:
    st.subheader("Comparative Analysis by Quartz / Teflon filter")
    st.caption("Quartz and Teflon are the comparison identity. Test numbers are retained only as source metadata because replicated sheets are not consistently aligned by Test 1/Test 2.")
    metadata_fields=["fuel","fuel_reported","fuel_correction_mark","vehicle_type","vehicle_type_reported","vehicle_type_correction_mark","bs_norm","odometer_km","cycle"]
    # Df already contains corrected fuel metadata. Merge only fields that are absent,
    # preventing pandas from creating fuel_x/fuel_y and removing the expected `fuel` key.
    A=Df.copy()
    missing_metadata=[column for column in metadata_fields if column in Vf.columns and column not in A.columns]
    if missing_metadata:
        vehicle_metadata=Vf[["vehicle_id"]+missing_metadata].drop_duplicates("vehicle_id")
        A=A.merge(vehicle_metadata,on="vehicle_id",how="left",validate="many_to_one")
    # Defensive recovery for workbooks processed by an older cached dashboard version.
    if "fuel" not in A.columns:
        candidate=next((column for column in ["fuel_y","fuel_x","fuel_reported"] if column in A.columns),None)
        if candidate is not None:A["fuel"]=A[candidate].apply(lambda value:canonical_fuel(value)[0])
        else:A["fuel"]="Unknown"
    A["fuel"]=A["fuel"].apply(lambda value:canonical_fuel(value)[0])
    if "vehicle_type" not in A.columns:
        candidate=next((column for column in ["vehicle_type_y","vehicle_type_x","vehicle_type_reported"] if column in A.columns),None)
        A["vehicle_type"]=A[candidate].apply(lambda value:canonical_vehicle_type(value)[0]) if candidate else "Unknown"
    A["vehicle_type"]=A["vehicle_type"].apply(lambda value:canonical_vehicle_type(value)[0])
    A["odometer_numeric"]=pd.to_numeric(A.get("odometer_km"),errors="coerce")
    fc=st.columns(4)
    for box,col,label in zip(fc,["fuel","vehicle_type","bs_norm","cycle"],["Fuel type","Vehicle type","BS norm","Cycle"]):
        vals=sorted(A[col].dropna().astype(str).unique()) if col in A else []
        with box:chosen=st.multiselect(label,vals,vals,key=f"f_{col}")
        if vals:A=A[A[col].astype(str).isin(chosen)]
    if A.odometer_numeric.notna().any():
        lo,hi=float(A.odometer_numeric.min()),float(A.odometer_numeric.max());rg=st.slider("Odometer range (km)",lo,hi,(lo,hi));A=A[A.odometer_numeric.between(*rg)|A.odometer_numeric.isna()]
    c=st.columns(4);mapping={"Fuel type":"fuel","Vehicle type":"vehicle_type","BS norm":"bs_norm","Odometer":"odometer_numeric","Vehicle":"vehicle_id","Filter media":"filter_media","Cycle":"cycle"}
    with c[0]:label=st.selectbox("Compare by",list(mapping));dim=mapping[label]
    with c[1]:system=st.selectbox("System",["Mass Emission","FTIR","Lab"])
    cats=sorted(A[A.system==system].category.dropna().unique())
    with c[2]:cat=st.selectbox("Category",cats or ["No data"])
    bases=sorted(A[(A.system==system)&(A.category==cat)].sample_type.dropna().unique())
    with c[3]:basis=st.selectbox("Result basis",bases or ["Result"])
    X=A[(A.system==system)&(A.category==cat)&(A.sample_type==basis)].copy()
    media_options=[x for x in ["Quartz","Teflon","Unknown"] if x in set(X["filter_media"].dropna())]
    comparison_media=st.multiselect("Filter media used for comparison",media_options,default=media_options,key="comparison_media")
    if comparison_media:X=X[X["filter_media"].isin(comparison_media)]
    value_mode=st.radio("Value basis",["Exact reported Excel value","Excel supplied converted g/km"],horizontal=True)
    if value_mode=="Exact reported Excel value":
        X["value"]=X.raw_value;X["display_unit"]=X.raw_unit;X["exact_label"]=X.raw_value.map(format_decimal)
    else:
        X=X[X.converted_value.notna()].copy();X["value"]=X.converted_value;X["display_unit"]="g/km";X["exact_label"]=X.converted_value.map(format_decimal)
    units=sorted(X.display_unit.dropna().unique());unit=st.selectbox("Exact unit to plot",units or ["No unit"])
    X=X[X.display_unit==unit];species=sorted(X.species.dropna().unique());sel=st.multiselect("Pollutants / species",species,species[:8]);X=X[X.species.isin(sel)]
    if neg=="Show negative as zero" and system=="Lab":X["value"]=X.value.clip(lower=0)
    c=st.columns(3)
    with c[0]:measure=st.selectbox("Aggregation / measure",["Mean","Median","Minimum","Maximum","Sum","Actual count","Percentage of records"])
    with c[1]:chart=st.selectbox("Graph type",["Grouped bar","Stacked bar","Line","Area","Box plot","Violin","Strip plot","Scatter","Bubble","Histogram","ECDF","Heatmap","Radar","Pie chart"])
    with c[2]:scale=st.selectbox("Y-axis scale",["Linear","Logarithmic"])
    if dim not in X.columns:
        st.error(f"The comparison field '{dim}' is unavailable after workbook normalization. Available fields: {', '.join(map(str,X.columns))}")
        st.stop()
    G=X.groupby([dim,"species"],dropna=False,as_index=False).agg(actual_count=("value","count"),unique_vehicles=("vehicle_id","nunique"),mean=("value","mean"),median=("value","median"),minimum=("value","min"),maximum=("value","max"),sum=("value","sum"),std_dev=("value","std"))
    if G.empty:st.info("No matching records.")
    else:
        G["record_percentage"]=G.actual_count/G.groupby("species").actual_count.transform("sum").replace(0,pd.NA)*100;G["vehicle_percentage"]=G.unique_vehicles/G.groupby("species").unique_vehicles.transform("sum").replace(0,pd.NA)*100
        col={"Mean":"mean","Median":"median","Minimum":"minimum","Maximum":"maximum","Sum":"sum","Actual count":"actual_count","Percentage of records":"record_percentage"}[measure];G["chart_value"]=G[col];chart_unit={"Actual count":"records","Percentage of records":"%"}.get(measure,unit);G["bar_label"]=[fmt(v,chart_unit) for v in G.chart_value]
        title=f"{measure} {cat} by {label} [{chart_unit}]"
        if chart in ["Grouped bar","Stacked bar"]:fig=px.bar(G,x=dim,y="chart_value",color="species",barmode="group" if chart=="Grouped bar" else "stack",text="bar_label" if show_labels else None,hover_data={"bar_label":True,"actual_count":True,"record_percentage":":.1f","unique_vehicles":True});fig.update_traces(textposition="outside" if chart=="Grouped bar" else "inside")
        elif chart=="Line":fig=px.line(G,x=dim,y="chart_value",color="species",markers=True,text="bar_label" if show_labels else None)
        elif chart=="Area":fig=px.area(G,x=dim,y="chart_value",color="species",markers=True)
        elif chart=="Box plot":fig=px.box(X,x=dim,y="value",color="species",points="all")
        elif chart=="Violin":fig=px.violin(X,x=dim,y="value",color="species",box=True,points="all")
        elif chart=="Strip plot":fig=px.strip(X,x=dim,y="value",color="species",hover_data=["vehicle_id","filter_media","filter_code"])
        elif chart=="Scatter":fig=px.scatter(X,x=dim,y="value",color="species",symbol="filter_media",hover_data=["vehicle_id","filter_code"])
        elif chart=="Bubble":fig=px.scatter(G,x=dim,y="chart_value",color="species",size="actual_count",hover_name="bar_label",size_max=50)
        elif chart=="Histogram":fig=px.histogram(X,x="value",color="species",marginal="box",barmode="overlay")
        elif chart=="ECDF":fig=px.ecdf(X,x="value",color="species",markers=True)
        elif chart=="Heatmap":fig=px.imshow(G.pivot(index="species",columns=dim,values="chart_value"),aspect="auto",labels={"color":chart_unit})
        elif chart=="Pie chart":
            pie_data=G[G["chart_value"].gt(0)].copy()
            if pie_data.empty:st.warning("Pie charts require positive values.");st.stop()
            pie_data["slice_label"]=pie_data[dim].astype(str)+" | "+pie_data["species"].astype(str)
            fig=px.pie(pie_data,names="slice_label",values="chart_value",color="species",hole=.4)
        else:
            fig=go.Figure()
            for sp,g in G.groupby("species"):fig.add_trace(go.Scatterpolar(r=g.chart_value,theta=g[dim].astype(str),fill="toself",name=sp,text=g.bar_label,hovertemplate="%{theta}<br>%{text}<extra>%{fullData.name}</extra>"))
            fig.update_layout(polar=dict(radialaxis=dict(visible=True)))
        fig.update_layout(title={"text":title,"font":{"size":title_size}},legend_title="Species",template=theme,font={"size":font_size},height=650,colorway=["#00796B","#1565C0","#7B1FA2","#EF6C00","#455A64","#C62828","#2E7D32"],margin=dict(l=45,r=25,t=80,b=80),hoverlabel=dict(font_size=max(12,font_size)))
        fig.update_xaxes(showgrid=False,linecolor="#9fb4bd");fig.update_yaxes(gridcolor="#dfe8eb",linecolor="#9fb4bd",tickformat="")
        if chart not in ["Heatmap","Radar","Histogram","ECDF","Pie chart"]:fig.update_yaxes(title=f"Value ({chart_unit})")
        if chart in ["Histogram","ECDF"]:fig.update_xaxes(title=f"Value ({unit})")
        if scale=="Logarithmic" and chart not in ["Heatmap","Radar"]:fig.update_yaxes(type="log")
        apply_plot_precision(fig,decimal_places)
        st.plotly_chart(fig,use_container_width=True,config={"toImageButtonOptions":{"format":"png","filename":"comparison_chart","scale":2}});export_buttons(fig,apply_display_precision(G,decimal_places),"comparison_chart")
        m=st.columns(3);m[0].metric("Actual valid records",int(X.value.notna().sum()));m[1].metric("Vehicles represented",X[X.value.notna()].vehicle_id.nunique());m[2].metric("Actual unit",unit)
        with st.expander("Exact records used in this graph"):
            requested_cols=["vehicle_id","filter_media","filter_code","test_number",dim,"system","species","sample_type","raw_value","raw_unit","converted_value","value","display_unit","fuel_reported","fuel","fuel_correction_mark"]
            # When the selected comparison dimension is Fuel, `dim` equals `fuel`.
            # De-duplicate the requested names before passing the DataFrame to PyArrow.
            cols=list(dict.fromkeys(c for c in requested_cols if c in X.columns))
            exact_records=X.loc[:,cols].copy()
            # Defensive protection if an uploaded workbook or future merge creates
            # duplicate DataFrame column labels.
            exact_records=exact_records.loc[:,~exact_records.columns.duplicated()]
            st.dataframe(apply_display_precision(exact_records,decimal_places),use_container_width=True,hide_index=True)

        # CHANGE: detailed Comparative Analysis summary and export package.
        st.markdown("### Comparative Analysis detailed summary")
        valid_values=pd.to_numeric(X["value"],errors="coerce")
        summary_overview=pd.DataFrame([
            {"Metric":"System","Value":system},
            {"Metric":"Comparison dimension","Value":label},
            {"Metric":"Selected aggregation","Value":measure},
            {"Metric":"Chart type","Value":chart},
            {"Metric":"Y-axis scale","Value":scale},
            {"Metric":"Value basis","Value":value_mode},
            {"Metric":"Selected unit","Value":unit},
            {"Metric":"Filter media","Value":", ".join(map(str,comparison_media)) if comparison_media else "All available"},
            {"Metric":"Selected species","Value":", ".join(map(str,sel)) if sel else "None"},
            {"Metric":"Valid records","Value":int(valid_values.notna().sum())},
            {"Metric":"Missing/non-numeric records","Value":int(valid_values.isna().sum())},
            {"Metric":"Negative records","Value":int((valid_values<0).sum())},
            {"Metric":"Zero records","Value":int((valid_values==0).sum())},
            {"Metric":"Unique vehicles","Value":int(X.loc[valid_values.notna(),"vehicle_id"].nunique())},
            {"Metric":"Minimum","Value":valid_values.min()},
            {"Metric":"Maximum","Value":valid_values.max()},
            {"Metric":"Mean","Value":valid_values.mean()},
            {"Metric":"Median","Value":valid_values.median()},
            {"Metric":"Standard deviation","Value":valid_values.std()},
        ])

        # Statistics by the exact chart grouping, including spread and completeness.
        detailed_group_summary=X.groupby([dim,"species"],dropna=False,as_index=False).agg(
            valid_records=("value","count"),
            unique_vehicles=("vehicle_id","nunique"),
            mean=("value","mean"),
            median=("value","median"),
            minimum=("value","min"),
            maximum=("value","max"),
            standard_deviation=("value","std"),
            sum=("value","sum"),
            negative_records=("value",lambda values:int((pd.to_numeric(values,errors="coerce")<0).sum())),
            zero_records=("value",lambda values:int((pd.to_numeric(values,errors="coerce")==0).sum())),
        )
        detailed_group_summary["selected_measure"]=measure
        detailed_group_summary["selected_chart_value"]=G["chart_value"].values if len(G)==len(detailed_group_summary) else np.nan
        detailed_group_summary["unit"]=unit

        media_summary=X.groupby(["filter_media","species"],dropna=False,as_index=False).agg(
            valid_records=("value","count"),unique_vehicles=("vehicle_id","nunique"),
            mean=("value","mean"),median=("value","median"),minimum=("value","min"),
            maximum=("value","max"),standard_deviation=("value","std"),sum=("value","sum"))
        media_summary["unit"]=unit

        vehicle_summary=X.groupby(["vehicle_id","filter_media","species"],dropna=False,as_index=False).agg(
            valid_records=("value","count"),mean=("value","mean"),median=("value","median"),
            minimum=("value","min"),maximum=("value","max"),standard_deviation=("value","std"),sum=("value","sum"))
        vehicle_summary["unit"]=unit

        record_audit=exact_records.copy()
        record_audit["numeric_value"]=pd.to_numeric(record_audit.get("value"),errors="coerce")
        record_audit["record_status"]=np.select([
            record_audit["numeric_value"].isna(),record_audit["numeric_value"].lt(0),record_audit["numeric_value"].eq(0)],
            ["Missing/non-numeric","Negative","Zero"],default="Positive")

        d1,d2,d3,d4=st.columns(4)
        d1.metric("Groups",len(detailed_group_summary))
        d2.metric("Valid records",int(valid_values.notna().sum()))
        d3.metric("Negative records",int((valid_values<0).sum()))
        d4.metric("Missing values",int(valid_values.isna().sum()))

        with st.expander("Grouped statistical summary",expanded=True):
            st.dataframe(apply_display_precision(detailed_group_summary,decimal_places),use_container_width=True,hide_index=True)
        with st.expander("Filter-media summary"):
            st.dataframe(apply_display_precision(media_summary,decimal_places),use_container_width=True,hide_index=True)
        with st.expander("Vehicle-level summary"):
            st.dataframe(apply_display_precision(vehicle_summary,decimal_places),use_container_width=True,hide_index=True)

        # CSV provides a direct grouped summary. Excel provides the complete audit package.
        summary_csv=apply_display_precision(detailed_group_summary,decimal_places).to_csv(index=False).encode("utf-8-sig")
        records_csv=apply_display_precision(record_audit,decimal_places).to_csv(index=False).encode("utf-8-sig")
        excel_output=io.BytesIO()
        with pd.ExcelWriter(excel_output,engine="openpyxl") as writer:
            summary_overview.to_excel(writer,sheet_name="Analysis_Overview",index=False)
            apply_display_precision(detailed_group_summary,decimal_places).to_excel(writer,sheet_name="Grouped_Summary",index=False)
            apply_display_precision(media_summary,decimal_places).to_excel(writer,sheet_name="Media_Summary",index=False)
            apply_display_precision(vehicle_summary,decimal_places).to_excel(writer,sheet_name="Vehicle_Summary",index=False)
            apply_display_precision(G,decimal_places).to_excel(writer,sheet_name="Chart_Data",index=False)
            apply_display_precision(record_audit,decimal_places).to_excel(writer,sheet_name="Exact_Record_Audit",index=False)
            method_sheet=pd.DataFrame([
                ["Value basis",value_mode],
                ["Aggregation",measure],
                ["Grouping",f"{label} and species"],
                ["Negative rule",neg],
                ["Unit",unit],
                ["Record percentage","Group valid-record count / total valid records x 100"],
                ["Summary statistics","Count, unique vehicles, mean, median, minimum, maximum, standard deviation and sum"],
            ],columns=["Item","Method"])
            method_sheet.to_excel(writer,sheet_name="Calculation_Method",index=False)
            for sheet_name in writer.book.sheetnames:
                ws=writer.book[sheet_name]
                ws.freeze_panes="A2"
                ws.auto_filter.ref=ws.dimensions
                for cell in ws[1]:
                    cell.font=cell.font.copy(bold=True,color="FFFFFF")
                    cell.fill=cell.fill.copy(fill_type="solid",fgColor="173F4A")
                for column_cells in ws.columns:
                    width=min(max(len(str(c.value)) if c.value is not None else 0 for c in column_cells)+2,45)
                    ws.column_dimensions[column_cells[0].column_letter].width=max(width,12)

        e1,e2,e3=st.columns(3)
        with e1:
            st.download_button("Download detailed summary Excel",excel_output.getvalue(),
                "Comparative_Analysis_Detailed_Summary.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="comparison_detailed_excel",use_container_width=True)
        with e2:
            st.download_button("Download grouped summary CSV",summary_csv,
                "Comparative_Analysis_Grouped_Summary.csv","text/csv",
                key="comparison_grouped_csv",use_container_width=True)
        with e3:
            st.download_button("Download exact records CSV",records_csv,
                "Comparative_Analysis_Exact_Records.csv","text/csv",
                key="comparison_records_csv",use_container_width=True)

        st.dataframe(apply_display_precision(G,decimal_places),use_container_width=True,hide_index=True)
with tabs[3]:
    st.subheader("Vehicle-category PM composition using mean values")
    st.caption("The PM composition can use the Total g/km values reported in the workbook for Elements, Carbon (EC and OC separately), and Ions. Each vehicle mean is calculated first, followed by an unweighted mean across selected vehicles. Zeros are excluded and negative values are retained.")

    # CHANGE: keep both workbook Total g/km and calculated Net g/km records until
    # the user chooses the value basis below.
    lab=Df[(Df["system"]=="Lab") & Df["category"].isin(["Elements","Ions","Carbon"])
        & Df["sample_type"].isin(["Total g/km","Net"])].copy()

    # Attach only missing metadata. This avoids bs_norm_x/bs_norm_y and fuel_x/fuel_y.
    required_meta=["vehicle_type","fuel","bs_norm"]
    missing_meta=[c for c in required_meta if c not in lab.columns and c in Vf.columns]
    if missing_meta:
        lab=lab.merge(Vf[["vehicle_id"]+missing_meta].drop_duplicates("vehicle_id"),on="vehicle_id",how="left",validate="many_to_one")

    # Defensive recovery for data created by an older cached version.
    for target,candidates,normalizer in [
        ("bs_norm",["bs_norm_y","bs_norm_x","bs_norm_reported"],canonical_bs_norm),
        ("fuel",["fuel_y","fuel_x","fuel_reported"],lambda v:canonical_fuel(v)[0]),
        ("vehicle_type",["vehicle_type_y","vehicle_type_x","vehicle_type_reported"],lambda v:canonical_vehicle_type(v)[0])]:
        if target not in lab.columns:
            candidate=next((c for c in candidates if c in lab.columns),None)
            lab[target]=lab[candidate].apply(normalizer) if candidate else "Unknown"
    lab["bs_norm"]=lab["bs_norm"].apply(canonical_bs_norm)
    lab["fuel"]=lab["fuel"].apply(lambda v:canonical_fuel(v)[0])
    lab["vehicle_type"]=lab["vehicle_type"].apply(lambda v:canonical_vehicle_type(v)[0])

    if lab.empty:
        st.warning("No net EC, OC, Ions or Elements records are available for the active filters.")
    else:
        lab["component"]=lab["category"]
        lab.loc[(lab["category"]=="Carbon") & lab["species"].str.upper().eq("OC"),"component"]="OC"
        lab.loc[(lab["category"]=="Carbon") & lab["species"].str.upper().eq("EC"),"component"]="EC"
        lab=lab[lab["component"].isin(["EC","OC","Ions","Elements"])].copy()

        approved=["2W","Autos","3WG","Cars-P","MUV","LCV","HCV","Buses"]
        categories=[x for x in approved if x in set(lab["vehicle_type"].dropna())]
        c1,c2,c3,c4=st.columns(4)
        with c1: selected_category=st.selectbox("Vehicle category",categories or ["No category available"],key="mp_category")
        filtered=lab[lab["vehicle_type"].eq(selected_category)].copy()
        bs_options=sorted(filtered["bs_norm"].dropna().astype(str).unique())
        fuel_options=sorted(filtered["fuel"].dropna().astype(str).unique())
        with c2: selected_bs=st.multiselect("BS norm",bs_options,default=bs_options,key="mp_bs")
        with c3: selected_fuel=st.multiselect("Fuel type",fuel_options,default=fuel_options,key="mp_fuel")
        with c4: unit=st.selectbox("Display unit",["g/km","mg/km"],key="mp_unit")
        # CHANGE: filter PM composition by the source value basis. Workbook Total g/km is default.
        basis_options=[x for x in ["Workbook Total g/km","Calculated Net g/km"] if
            ((lab["sample_type"].eq("Total g/km") if x=="Workbook Total g/km" else lab["sample_type"].eq("Net")).any())]
        selected_basis=st.selectbox("PM value basis",basis_options or ["Workbook Total g/km"],key="mp_total_gkm_basis")
        basis_sample_type="Total g/km" if selected_basis=="Workbook Total g/km" else "Net"
        filtered=filtered[filtered["sample_type"].eq(basis_sample_type)]
        if selected_bs: filtered=filtered[filtered["bs_norm"].astype(str).isin(selected_bs)]
        if selected_fuel: filtered=filtered[filtered["fuel"].astype(str).isin(selected_fuel)]

        vehicle_options=sorted(filtered["vehicle_id"].dropna().unique())
        selected_vehicles=st.multiselect("Vehicles included",vehicle_options,default=vehicle_options,key="mp_vehicles")
        if selected_vehicles: filtered=filtered[filtered["vehicle_id"].isin(selected_vehicles)]
        test_options=sorted(filtered["test_number"].dropna().unique())
        selected_tests=st.multiselect("Tests included",test_options,default=test_options,key="mp_tests")
        if selected_tests: filtered=filtered[filtered["test_number"].isin(selected_tests)]

        mass_total_source,loading_audit=extract_loading_total_mass(F,selected_vehicles,selected_tests)
        vehicle_mass,component_conversion_audit,test_component_mass,normalized_long,fraction_matrix,summary=calculate_pm_composition_all_mg(filtered,mass_total_source,T,selected_tests)
        flags=vehicle_mass[~vehicle_mass["status"].isin(["Included - complete","Included with missing component(s)"])].copy()
        missing_component_audit=vehicle_mass[vehicle_mass["status"].eq("Included with missing component(s)")].copy()
        valid_count=int(vehicle_mass["status"].isin(["Included - complete","Included with missing component(s)"]).sum())
        k1,k2,k3,k4=st.columns(4);k1.metric("Selected vehicles",len(selected_vehicles));k2.metric("Vehicles in composite",valid_count);k3.metric("Excluded",len(flags));k4.metric("Calculation unit","mg")
        if summary.empty:st.error("No vehicle has a valid Total Mass and at least one available PM component.")
        else:
            st.caption("All component values are converted before calculation: mass (mg) = value (g/km) × test distance (km) × 1000.")
            st.markdown("#### Teflon Loading Total Mass (mg)");st.dataframe(apply_display_precision(loading_audit,decimal_places),use_container_width=True,hide_index=True)
            st.markdown("#### Vehicle component mass (mg)");st.dataframe(apply_display_precision(vehicle_mass,decimal_places),use_container_width=True,hide_index=True)
            if not missing_component_audit.empty:
                st.warning("Some vehicles have missing PM components. Identified Mass uses the available components only; Unidentified = Total Mass - available Identified Mass. Missing components remain blank and are excluded from their own composite mean.")
                st.dataframe(apply_display_precision(missing_component_audit,decimal_places),use_container_width=True,hide_index=True)
            st.markdown("#### Vehicle fractions and Composite");st.dataframe(apply_display_precision(fraction_matrix,decimal_places),use_container_width=True)
            # A pie sector cannot have a negative angular size. Keep the signed composite
            # fraction unchanged for calculations and exports, but use its absolute magnitude
            # only for sector area so Unidentified is always represented in the pie.
            pie_data=summary.copy()
            pie_data["pie_magnitude"]=pie_data["composite_fraction"].abs()
            pie_total=pie_data["pie_magnitude"].sum()
            pie_data["pie_magnitude_share"]=np.where(
                pie_total>0,pie_data["pie_magnitude"]/pie_total,np.nan)
            pie_data["signed_fraction_text"]=pie_data["composite_fraction"].map(
                lambda value:f"{value:.{int(decimal_places)}f}")
            pie_data["component_label"]=np.where(
                pie_data["composite_fraction"].lt(0),
                pie_data["component"]+" (negative)",pie_data["component"])
            if (pie_data["composite_fraction"]<0).any():
                st.info("Unidentified is included in the pie using the magnitude of its signed composite fraction. Its original negative value is retained in the calculation tables, hover information and exports.")
            if pie_total<=0:
                st.error("The PM Composition pie cannot be drawn because all composite magnitudes are zero.")
                fig=None
            else:
                fig=px.pie(pie_data,names="component_label",values="pie_magnitude",hole=.42,color="component",
                    template=theme,color_discrete_map={"EC":"#263238","OC":"#00796B","Ions":"#1565C0","Elements":"#EF6C00","Unidentified":"#C62828"},
                    custom_data=["component","signed_fraction_text","composite_fraction","pie_magnitude_share","vehicles"])
                fig.update_traces(
                    textposition="inside",
                    textinfo="label+percent" if show_labels else "percent",
                    hovertemplate="<b>%{customdata[0]}</b><br>Signed composite fraction: %{customdata[1]}<br>Pie magnitude share: %{percent}<br>Vehicles: %{customdata[4]}<extra></extra>")
                fig.update_layout(title={"text":f"PM Composition: {selected_category}","font":{"size":title_size}},height=680,legend_title="Component")
                st.plotly_chart(fig,use_container_width=True)
                export_buttons(fig,pie_data,"pm_composition")
            st.dataframe(apply_display_precision(summary,decimal_places),use_container_width=True,hide_index=True)

            pie_filters={
                "vehicle_category":selected_category,
                "bs_norms":", ".join(map(str,selected_bs)) if selected_bs else "All",
                "fuel_types":", ".join(map(str,selected_fuel)) if selected_fuel else "All",
                "vehicles":", ".join(map(str,selected_vehicles)) if selected_vehicles else "All available",
                "tests":", ".join(map(str,selected_tests)) if selected_tests else "All available",
                "display_unit":unit,
                "pm_value_basis":selected_basis,
                "negative_value_rule":"Negative included; zero excluded",
                "calculation_unit":"mg",
                "conversion_formula":"mg = g/km × test distance km × 1000",
                "total_mass_method":"Teflon Loading Sample - Ambient in mg",
                "pie_unidentified_rule":"Unidentified included using absolute magnitude for sector area; signed fraction retained",
                "missing_component_rule":"Identified sums available components; Unidentified is Total minus available Identified; missing is flagged and uses zero contribution only for fraction closure",
            }
            source_export_columns=[c for c in ["vehicle_id","test_number","vehicle_type","bs_norm","fuel","category","component","species","sample_type","raw_value","raw_unit","source_row","source_column"] if c in filtered.columns]
            source_export=filtered.loc[:,list(dict.fromkeys(source_export_columns))].copy()
            output=io.BytesIO()
            with pd.ExcelWriter(output,engine="openpyxl") as writer:
                loading_audit.to_excel(writer,sheet_name="Teflon_Loading_SA_mg",index=False)
                component_conversion_audit.to_excel(writer,sheet_name="Component_Conversion_mg",index=False)
                test_component_mass.to_excel(writer,sheet_name="Test_Component_Mass_mg",index=False)
                vehicle_mass.to_excel(writer,sheet_name="Vehicle_Component_Mass_mg",index=False)
                fraction_matrix.to_excel(writer,sheet_name="Vehicle_Fractions")
                summary.to_excel(writer,sheet_name="Composite_Fractions",index=False)
                pie_data.to_excel(writer,sheet_name="Pie_Visual_Data",index=False)
                pd.DataFrame([
                    ["Identified Mass","Sum all available OC, EC, Elements and Ions masses in mg. Missing components are not converted to zero."],
                    ["Unidentified","Total Mass minus Identified Mass calculated from available components."],
                    ["Vehicle fraction","Available component mass divided by that vehicle Total Mass."],
                    ["Missing component composite","Missing remains flagged; zero contribution is used only in the fraction matrix so each vehicle and composite sum to 1. The missing balance is included in Unidentified."],
                    ["Unidentified composite","All vehicles with valid Total Mass and at least one component are included."]],
                    columns=["Rule","Method"]).to_excel(writer,sheet_name="Missing_Value_Method",index=False)
                source_export.to_excel(writer,sheet_name="Species_Source_Data",index=False)
                pd.DataFrame([pie_filters]).to_excel(writer,sheet_name="Filters_Used",index=False)
            pie_report=output.getvalue();pie_calculation=summary
            st.download_button(
                "Download detailed pie mean calculation",
                pie_report,
                "PM_Pie_Mean_Detailed_Calculation.xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_pie_mean_calculation",
                use_container_width=True,
            )
            with st.expander("Mean and pie-share calculation preview"):
                st.dataframe(apply_display_precision(pie_calculation,decimal_places),use_container_width=True,hide_index=True)

        st.markdown("#### Vehicle calculation validity")
        if flags.empty:st.success("All selected vehicles have a valid Total Mass and at least one available component. Missing individual components remain blank and are not treated as zero.")
        else:st.dataframe(apply_display_precision(flags,decimal_places),use_container_width=True,hide_index=True)
        with st.expander("Component g/km to mg conversion audit"):
            st.dataframe(apply_display_precision(component_conversion_audit,decimal_places),use_container_width=True,hide_index=True)
        with st.expander("Normalized vehicle records"):
            st.dataframe(apply_display_precision(normalized_long,decimal_places),use_container_width=True,hide_index=True)
        with st.expander("Species-level source records"):
            cols=["vehicle_id","test_number","vehicle_type","bs_norm","fuel","category","component","species","raw_value","raw_unit"]
            cols=list(dict.fromkeys(c for c in cols if c in filtered.columns))
            st.dataframe(filtered.loc[:,cols].loc[:,lambda d:~d.columns.duplicated()],use_container_width=True,hide_index=True)

with tabs[4]:
    st.subheader("Filter-media alignment audit")
    st.dataframe(Vf,use_container_width=True)
    st.caption("Test number is shown only for traceability. Comparative analysis uses Quartz/Teflon.")
    audit_cols=[c for c in ["vehicle_id","test_number","filter_code","filter_media","system","category","species","source_row","source_column","source_raw_column","source_converted_column"] if c in Df.columns]
    st.dataframe(Df[audit_cols].drop_duplicates(),use_container_width=True,hide_index=True)
    st.dataframe(F[F.vehicle_id.isin(selected_v)],use_container_width=True)
with tabs[5]:st.dataframe(apply_display_precision(Df[Df.system=="Mass Emission"],decimal_places),use_container_width=True)
with tabs[6]:st.dataframe(apply_display_precision(Df[Df.system=="FTIR"],decimal_places),use_container_width=True)
with tabs[7]:
    st.subheader("PM reconstruction graphical analysis")
    pm=Df[(Df["system"]=="Lab")&Df["category"].isin(["Carbon","Ions","Elements"])&Df["sample_type"].isin(["Net","Result"])].copy()
    pv=component_totals(pm)
    if pv.empty:st.info("No PM component data available.")
    else:
        c1,c2=st.columns(2)
        with c1:chosen=st.multiselect("Components",["EC","OC","Ions","Elements"],default=["EC","OC","Ions","Elements"])
        with c2:kind=st.selectbox("Graph type",["Stacked bar","Grouped bar","Line","Pie chart"])
        pv=pv[pv["component"].isin(chosen)]
        if kind=="Pie chart":
            z=pv.groupby("component",as_index=False).source_value_g_km.mean();z=z[z.source_value_g_km.gt(0)];fig_pm=px.pie(z,names="component",values="source_value_g_km",hole=.4)
        elif kind=="Line":fig_pm=px.line(pv,x="vehicle_id",y="source_value_g_km",color="component",line_dash="test_number",markers=True)
        else:fig_pm=px.bar(pv,x="vehicle_id",y="source_value_g_km",color="component",facet_col="test_number",barmode="stack" if kind=="Stacked bar" else "group")
        apply_plot_precision(fig_pm,decimal_places)
        st.plotly_chart(fig_pm,use_container_width=True);st.dataframe(apply_display_precision(pv,decimal_places),use_container_width=True,hide_index=True)
with tabs[8]:st.dataframe(apply_display_precision(Df[Df.system=="Lab"],decimal_places),use_container_width=True)
with tabs[9]:
    st.subheader("All combined data export")
    all_pm=component_totals(D[(D["system"]=="Lab")&D["category"].isin(["Carbon","Ions","Elements"])&D["sample_type"].isin(["Net","Result"])])
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        V.to_excel(writer,sheet_name="Vehicle_Master",index=False);T.to_excel(writer,sheet_name="Test_Master",index=False)
        F.to_excel(writer,sheet_name="Filter_Weights",index=False);D.to_excel(writer,sheet_name="All_Combined_Data",index=False)
        all_pm.to_excel(writer,sheet_name="PM_Component_Audit",index=False)
    st.download_button("Download all combined data",output.getvalue(),"EFD_All_Combined_Data.xlsx","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)

