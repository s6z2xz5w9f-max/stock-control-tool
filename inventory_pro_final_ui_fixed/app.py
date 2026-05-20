import os
import re
import sqlite3
from io import BytesIO
from datetime import datetime, date

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(APP_DIR, "data")
DB_PATH = os.path.join(APP_DIR, "inventory_pro.db")

DEFAULT_FILES = {
    "items": os.path.join(DATA_DIR, "items_master.xlsx"),
    "purchases": os.path.join(DATA_DIR, "purchases.xlsx"),
    "sales": os.path.join(DATA_DIR, "sales.xlsx"),
    "opening": os.path.join(DATA_DIR, "opening_balance.xlsx"),
    "current": os.path.join(DATA_DIR, "current_stock_movements_waste.xlsx"),
}

WASTE_WAREHOUSES = {106, 306}

st.set_page_config(page_title="InventoryPro | Supply Chain Control", page_icon="📦", layout="wide")

CSS = """
<style>
:root{
  --bg:#f5f7fb; --card:#ffffff; --ink:#172033; --muted:#667085;
  --blue:#2563eb; --teal:#0f766e; --line:#e4e7ec; --amber:#b45309; --red:#b42318; --green:#067647;
}
html, body, [data-testid="stAppViewContainer"] { background: var(--bg); color: var(--ink); }
[data-testid="stHeader"] { background: rgba(245,247,251,.92); }
.block-container { padding-top: 1rem; padding-bottom: 2rem; }
.hero {
  background: linear-gradient(135deg,#ffffff 0%,#eef6ff 60%,#ecfdf3 100%);
  border:1px solid var(--line); border-radius:22px; padding:22px 24px; margin-bottom:16px;
  box-shadow:0 12px 30px rgba(20,35,70,.06);
}
.hero h1 { margin:0; font-size:30px; letter-spacing:-.5px; }
.hero p { margin:8px 0 0; color:var(--muted); font-size:15px; }
.kpi-card { background:var(--card); border:1px solid var(--line); border-radius:18px; padding:17px; min-height:112px;
  box-shadow:0 6px 18px rgba(20,35,70,.05); }
.kpi-label { color:var(--muted); font-size:13px; margin-bottom:7px; }
.kpi-value { font-size:27px; font-weight:800; color:var(--ink); }
.kpi-foot { color:var(--muted); font-size:12px; margin-top:6px; }
.section-card { background:var(--card); border:1px solid var(--line); border-radius:18px; padding:18px; margin:10px 0 16px;
  box-shadow:0 8px 22px rgba(20,35,70,.05); }
.stTabs [data-baseweb="tab-list"] { gap:8px; background:#fff; padding:10px; border-radius:18px; border:1px solid var(--line); box-shadow:0 8px 20px rgba(20,35,70,.05); }
.stTabs [data-baseweb="tab"] { height:48px; background:#f8fafc; border-radius:14px; padding:0 16px; border:1px solid #eef2f7; color:#344054; font-weight:700; }
.stTabs [aria-selected="true"] { background:#e8f0ff !important; border-color:#bfd3ff !important; color:#1d4ed8 !important; }
[data-testid="stDataFrame"] { border:1px solid var(--line); border-radius:14px; }
.small-note {font-size:12px;color:#667085;}
.badge {display:inline-block; padding:4px 9px; border-radius:999px; font-size:12px; font-weight:700; background:#eef2ff; color:#3730a3; margin-right:6px;}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

# ------------------------- Utilities -------------------------

def clean_col(c):
    return str(c).replace("\xa0", " ").strip()


def parse_num(x):
    if pd.isna(x):
        return 0.0
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = str(x)
    s = s.replace("\xa0", " ").replace(",", "").replace("–", "-").strip()
    s = re.sub(r"[^0-9.\-]", "", s)
    if s in ("", ".", "-", "-." ):
        return 0.0
    try:
        return float(s)
    except Exception:
        return 0.0


def parse_date_series(s):
    return pd.to_datetime(s, errors="coerce", dayfirst=True)


def norm_code(s):
    if pd.isna(s):
        return None
    try:
        f = float(str(s).replace(",", ""))
        if f.is_integer():
            return str(int(f))
    except Exception:
        pass
    return str(s).strip()


def safe_div(a, b, default=0.0):
    try:
        if b is None or b == 0 or pd.isna(b):
            return default
        return a / b
    except Exception:
        return default


def selected_factor(row, unit_choice):
    f1 = parse_num(row.get("unit1_factor", 1)) or 1
    f2 = parse_num(row.get("unit2_factor", 0))
    f3 = parse_num(row.get("unit3_factor", 0))
    if unit_choice == "Unit 3":
        return f3 if f3 > 0 else (f2 if f2 > 0 else f1)
    if unit_choice == "Unit 2":
        return f2 if f2 > 0 else f1
    return f1


def convert_qty(qty, factor):
    try:
        return qty / factor if factor else qty
    except Exception:
        return qty


def category_from_name(name, fallback="Reagents"):
    s = str(name).lower()
    device_words = ["analyzer", "analysers", "machine", "loader", "cabinet", "mixer", "auto", "automated", "monitor", "printer", "microscope"]
    consum_words = ["pipette", "tube", "dish", "vacuum", "stick", "container", "cap", "tips", "tip", "swab", "swap", "plate", "slides", "slide", "rack"]
    if any(w in s for w in device_words):
        return "Devices"
    if any(w in s for w in consum_words):
        return "Consumables"
    return fallback if fallback not in [None, "", "nan"] else "Reagents"


def shelf_life_flag(months):
    if pd.isna(months) or months == 0:
        return "No Expiry Data"
    if months < 6:
        return "Short Expiry Risk"
    if months < 12:
        return "Acceptable Shelf Life"
    return "Good Shelf Life"


def shelf_life_stability(avg, std):
    if pd.isna(avg) or avg == 0:
        return "No Expiry Data"
    cov = std / avg if avg else 0
    if cov <= 0.15:
        return "Stable Shelf-Life"
    if cov <= 0.35:
        return "Moderately Variable"
    return "Highly Variable Shelf-Life"


def demand_pattern(active_months, observed_months, cov, category):
    if category == "Devices":
        if active_months <= 1:
            return "Project-Based Device"
        if active_months <= 3:
            return "Low Frequency Device"
        return "Recurring Device Demand"
    freq = safe_div(active_months, observed_months, 0)
    if active_months == 0:
        return "No Demand"
    if freq >= 0.80:
        return "Continuous Demand"
    if freq >= 0.50:
        return "Moderate Batch Demand"
    if freq >= 0.25:
        return "Planned Bulk Demand"
    return "Project / Tender Demand"


def recommended_coverage_months(row):
    """Scientific coverage policy by demand nature and shelf-life.
    Returns recommended months and a readable reason.
    """
    category = str(row.get("category", ""))
    pattern = str(row.get("demand_pattern", ""))
    active_months = float(row.get("active_months", 0) or 0)
    avg_shelf = float(row.get("avg_shelf_life_months", 0) or 0)
    min_shelf = float(row.get("min_shelf_life_months", 0) or 0)
    cov = float(row.get("demand_cov", 0) or 0)

    if category == "Devices":
        return 0.0, "Devices are project-based: manual planning, no auto coverage target"
    if active_months <= 0 or pattern == "No Demand":
        return 0.0, "No reliable demand history"

    base_map = {
        "Continuous Demand": 3.0,
        "Moderate Batch Demand": 4.0,
        "Planned Bulk Demand": 6.0,
        "Project / Tender Demand": 8.0,
    }
    rec = base_map.get(pattern, 4.0)
    reason = f"Base {rec:g}m from {pattern}"

    if cov >= 2.5:
        rec += 1.0
        reason += " +1m for high volatility"
    elif cov <= 0.5 and rec > 2:
        rec -= 0.5
        reason += " -0.5m for stable demand"

    # Expiry cap: do not recommend coverage close to available shelf life.
    shelf_candidates = [x for x in [avg_shelf, min_shelf] if x and x > 0]
    if shelf_candidates:
        shelf_cap = max(1.0, min(shelf_candidates) * 0.70)
        if rec > shelf_cap:
            rec = shelf_cap
            reason += f"; capped at 70% of shortest shelf-life ({min(shelf_candidates):.1f}m)"
    return round(max(0.0, rec), 1), reason


def round_up_to_pack(qty, pack_factor):
    qty = float(qty or 0)
    pack = float(pack_factor or 0)
    if qty <= 0:
        return 0.0
    if pack <= 1:
        return float(np.ceil(qty))
    return float(np.ceil(qty / pack) * pack)


def largest_unit_factor(row):
    f1 = parse_num(row.get("unit1_factor", 1)) or 1
    f2 = parse_num(row.get("unit2_factor", 0))
    f3 = parse_num(row.get("unit3_factor", 0))
    return max([x for x in [f1, f2, f3] if x and x > 0] or [1])


def risk_score(row):
    score = 0
    if row.get("waste_ratio", 0) >= 0.15:
        score += 30
    if row.get("coverage_months", 0) < 1 and row.get("monthly_demand", 0) > 0:
        score += 25
    if row.get("expiry_risk_qty", 0) > 0:
        score += 20
    if row.get("demand_cov", 0) > 2:
        score += 15
    if row.get("purchase_with_enough_stock_count", 0) > 0:
        score += 10
    return min(100, score)

# ------------------------- Data Loaders -------------------------

def read_excel_any(file_or_path):
    return pd.read_excel(file_or_path, sheet_name=0)


def load_items(file_or_path=DEFAULT_FILES["items"]):
    df = read_excel_any(file_or_path)
    df.columns = [clean_col(c) for c in df.columns]
    # Expected: ItemNo, Name, Type, UnitName1.. Unit quantities
    cols = {c.lower(): c for c in df.columns}
    item_col = cols.get("itemno", df.columns[0])
    name_col = cols.get("name", df.columns[1])
    type_col = cols.get("type", df.columns[2] if len(df.columns)>2 else df.columns[1])
    df["item_code"] = df[item_col].apply(norm_code)
    df["item_name"] = df[name_col].astype(str).str.strip()
    df["raw_type"] = df[type_col].astype(str).str.strip()
    # determine brand from top-level headers (code ending 000)
    brand = None
    group = None
    brands, groups = [], []
    for _, r in df.iterrows():
        code = norm_code(r["item_code"])
        t = str(r["raw_type"]).lower()
        name = str(r["item_name"]).strip()
        try:
            ci = int(float(code)) if code else None
        except Exception:
            ci = None
        if t == "header":
            group = name
            if ci is not None and ci % 1000 == 0:
                brand = name
        brands.append(brand or "Unmapped")
        groups.append(group or "Unmapped")
    df["brand"] = brands
    df["item_group"] = groups
    df = df[df["raw_type"].str.lower() != "header"].copy()
    df["category"] = [category_from_name(n, t) for n, t in zip(df["item_name"], df["raw_type"])]
    for source, target in [("UnitName1", "unit1"), ("UnitName2", "unit2"), ("UnitName3", "unit3")]:
        df[target] = df[source].astype(str).replace({"nan":"", "0":""}).str.strip() if source in df.columns else ""
    for source, target in [("Unit1Quantity", "unit1_factor"), ("Unit2Quantity", "unit2_factor"), ("Unit3Quantity", "unit3_factor")]:
        df[target] = df[source].apply(parse_num) if source in df.columns else 0
    df["unit1_factor"] = df["unit1_factor"].replace(0, 1)
    return df[["item_code","item_name","brand","item_group","category","unit1","unit2","unit3","unit1_factor","unit2_factor","unit3_factor"]].drop_duplicates("item_code")


def load_opening(file_or_path=DEFAULT_FILES["opening"]):
    df = read_excel_any(file_or_path)
    df.columns = [clean_col(c) for c in df.columns]
    col_code = "ItemNo" if "ItemNo" in df.columns else df.columns[0]
    col_qty = "InitialBalance" if "InitialBalance" in df.columns else df.columns[-1]
    out = pd.DataFrame({
        "item_code": df[col_code].apply(norm_code),
        "opening_qty": df[col_qty].apply(parse_num),
        "opening_name": df.get("CleanName", pd.Series([None]*len(df))).astype(str)
    })
    return out.groupby("item_code", as_index=False).agg(opening_qty=("opening_qty","sum"), opening_name=("opening_name","first"))


def load_purchases(file_or_path=DEFAULT_FILES["purchases"]):
    df = read_excel_any(file_or_path)
    df.columns = [clean_col(c) for c in df.columns]
    out = pd.DataFrame({
        "purchase_date": parse_date_series(df.get("تاريخ الشراء", df.iloc[:,0])),
        "item_code": df.get("رقم الصنف", df.iloc[:,1]).apply(norm_code),
        "item_name_purchase": df.get("الصنف", df.iloc[:,2]).astype(str).str.strip(),
        "expiry_date": parse_date_series(df.get("تاريخ الانتهاء", df.iloc[:,3])),
        "purchase_qty": df.get("كمية واردة", df.iloc[:,4]).apply(parse_num)
    })
    out = out.dropna(subset=["item_code"])
    out["shelf_life_days"] = (out["expiry_date"] - out["purchase_date"]).dt.days
    out["shelf_life_months"] = out["shelf_life_days"] / 30.4375
    return out


def load_sales(file_or_path=DEFAULT_FILES["sales"]):
    df = read_excel_any(file_or_path)
    df.columns = [clean_col(c) for c in df.columns]
    out = pd.DataFrame({
        "sale_date": parse_date_series(df.get("التاريخ", df.iloc[:,8])),
        "item_code": df.get("رقم الصنف", df.iloc[:,0]).apply(norm_code),
        "item_name_sales": df.get("اسم الصنف", df.iloc[:,1]).astype(str).str.strip(),
        "customer": df.get("اسم العميل", pd.Series([None]*len(df))).astype(str).str.strip(),
        "region": df.get("المحافظة", pd.Series([None]*len(df))).astype(str).str.strip(),
        "sales_qty": df.get("الكمية", df.iloc[:,5]).apply(parse_num),
        "sales_value": df.get("القيمة", df.get("القيمة ", df.iloc[:,6])).apply(parse_num) if len(df.columns)>6 else 0,
    })
    out = out.dropna(subset=["item_code"])
    return out


def load_current(file_or_path=DEFAULT_FILES["current"]):
    df = read_excel_any(file_or_path)
    df.columns = [clean_col(c) for c in df.columns]
    # resolve cols after NBSP cleaning
    code_col = "رقم الصنف"
    name_col = "إسم الصنف"
    wh_col = "رقم المخزن"
    wh_name_col = "اسم المخزن"
    exp_col = "تاريخالإنتهاء"
    in_col = next((c for c in df.columns if "in" in c.lower()), None)
    out_col = next((c for c in df.columns if "out" in c.lower()), None)
    bal_col = next((c for c in df.columns if "الرصيد" in c), None)
    out = pd.DataFrame({
        "item_code": df[code_col].apply(norm_code),
        "item_name_current": df[name_col].astype(str).str.strip(),
        "unit_current": df.get("الوحدة", df.iloc[:,2]).astype(str).str.strip(),
        "warehouse_no": df[wh_col].apply(lambda x: int(x) if pd.notna(x) else None),
        "warehouse_name": df[wh_name_col].astype(str).str.strip(),
        "expiry_date": parse_date_series(df[exp_col]),
        "in_qty": df[in_col].apply(parse_num) if in_col else 0,
        "out_qty": df[out_col].apply(parse_num) if out_col else 0,
        "balance_qty": df[bal_col].apply(parse_num) if bal_col else 0,
    })
    # if balance blank, derive in-out. If balance exists use it.
    out["derived_balance"] = np.where(out["balance_qty"].abs() > 0, out["balance_qty"], out["in_qty"] - out["out_qty"])
    out["is_waste"] = out["warehouse_no"].isin(WASTE_WAREHOUSES)
    return out

# ------------------------- Database -------------------------

def conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def write_table(name, df):
    with conn() as c:
        df.to_sql(name, c, if_exists="replace", index=False)


def read_table(name):
    with conn() as c:
        try:
            return pd.read_sql(f"SELECT * FROM {name}", c)
        except Exception:
            return pd.DataFrame()


def init_db(force=False):
    if force or not os.path.exists(DB_PATH):
        items = load_items()
        opening = load_opening()
        purchases = load_purchases()
        sales = load_sales()
        current = load_current()
        write_table("items", items)
        write_table("opening", opening)
        write_table("purchases", purchases)
        write_table("sales", sales)
        write_table("current_stock", current)
        meta = pd.DataFrame([{"loaded_at": datetime.now().isoformat(timespec="seconds"), "source":"bundled files"}])
        write_table("meta", meta)


def db_empty():
    return read_table("items").empty

# ------------------------- Calculations -------------------------

@st.cache_data(show_spinner=False)
def calc_all(db_mtime, analysis_from, analysis_to, coverage_months, lead_time_days, service_level_z, expiry_horizon_days, seasonal_uplift, use_recommended_coverage=False, seasonal_event_name="", seasonal_scope=""):
    items = read_table("items")
    opening = read_table("opening")
    purchases = read_table("purchases")
    sales = read_table("sales")
    current = read_table("current_stock")
    for df, cols in [(purchases,["purchase_date","expiry_date"]),(sales,["sale_date"]),(current,["expiry_date"] )]:
        for col in cols:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors="coerce")
    analysis_from = pd.to_datetime(analysis_from)
    analysis_to = pd.to_datetime(analysis_to)
    observed_months = max(1, (analysis_to.year-analysis_from.year)*12 + analysis_to.month-analysis_from.month + 1)

    # Sales summary
    sales_period = sales[(sales["sale_date"] >= analysis_from) & (sales["sale_date"] <= analysis_to)].copy() if not sales.empty else sales
    if not sales_period.empty:
        sales_period["month"] = sales_period["sale_date"].dt.to_period("M").astype(str)
        sales_summary = sales_period.groupby("item_code", as_index=False).agg(
            total_sales_qty=("sales_qty","sum"),
            total_sales_value=("sales_value","sum"),
            first_sale=("sale_date","min"),
            last_sale=("sale_date","max"),
            movement_days=("sale_date", lambda x: x.dt.normalize().nunique()),
            active_months=("month","nunique"),
            sales_order_count=("sales_qty","count"),
            avg_sale_qty=("sales_qty","mean"),
            max_sale_qty=("sales_qty","max")
        )
        monthly = sales_period.groupby(["item_code","month"], as_index=False).agg(monthly_sales=("sales_qty","sum"))
        mon_stats = monthly.groupby("item_code", as_index=False).agg(
            monthly_demand=("monthly_sales","mean"),
            demand_sigma=("monthly_sales","std"),
            peak_monthly_demand=("monthly_sales","max")
        )
        mon_stats["demand_sigma"] = mon_stats["demand_sigma"].fillna(0)
    else:
        sales_summary = pd.DataFrame(columns=["item_code","total_sales_qty","total_sales_value","first_sale","last_sale","movement_days","active_months","sales_order_count","avg_sale_qty","max_sale_qty"])
        mon_stats = pd.DataFrame(columns=["item_code","monthly_demand","demand_sigma","peak_monthly_demand"])

    # Purchase summary
    purchases_period = purchases[(purchases["purchase_date"] >= analysis_from) & (purchases["purchase_date"] <= analysis_to)].copy() if not purchases.empty else purchases
    if not purchases_period.empty:
        purchases_period["shelf_life_flag"] = purchases_period["shelf_life_months"].apply(shelf_life_flag)
        p_summary = purchases_period.groupby("item_code", as_index=False).agg(
            purchase_count=("purchase_qty","count"),
            total_purchase_qty=("purchase_qty","sum"),
            avg_purchase_qty=("purchase_qty","mean"),
            median_purchase_qty=("purchase_qty","median"),
            max_purchase_qty=("purchase_qty","max"),
            first_purchase=("purchase_date","min"),
            last_purchase=("purchase_date","max"),
            last_purchase_qty=("purchase_qty", lambda x: x.iloc[-1] if len(x) else 0),
            avg_shelf_life_months=("shelf_life_months","mean"),
            min_shelf_life_months=("shelf_life_months","min"),
            max_shelf_life_months=("shelf_life_months","max"),
            shelf_life_std=("shelf_life_months","std"),
            short_expiry_purchases=("shelf_life_months", lambda x: (x < 6).sum())
        )
        p_summary["shelf_life_std"] = p_summary["shelf_life_std"].fillna(0)
        p_summary["purchase_frequency_days"] = ((p_summary["last_purchase"] - p_summary["first_purchase"]).dt.days / (p_summary["purchase_count"]-1).replace(0, np.nan)).fillna(0)
        p_summary["short_expiry_pct"] = p_summary["short_expiry_purchases"] / p_summary["purchase_count"].replace(0, np.nan)
        p_summary["shelf_life_stability"] = [shelf_life_stability(a, s) for a,s in zip(p_summary["avg_shelf_life_months"], p_summary["shelf_life_std"])]
        p_summary["expiry_risk_at_purchase"] = p_summary["min_shelf_life_months"].apply(shelf_life_flag)
    else:
        p_summary = pd.DataFrame(columns=["item_code","purchase_count","total_purchase_qty","avg_purchase_qty","median_purchase_qty","max_purchase_qty","first_purchase","last_purchase","last_purchase_qty","avg_shelf_life_months","min_shelf_life_months","max_shelf_life_months","shelf_life_std","short_expiry_purchases","purchase_frequency_days","short_expiry_pct","shelf_life_stability","expiry_risk_at_purchase"])

    # Current/waste summary
    if not current.empty:
        current["expiry_date"] = pd.to_datetime(current["expiry_date"], errors="coerce")
        current["derived_balance"] = pd.to_numeric(current["derived_balance"], errors="coerce").fillna(0)

        # SQLite stores booleans as 0/1. Using ~ directly on an integer Series turns
        # 0/1 into -1/-2 and pandas treats those as column labels. Always force bool.
        if "is_waste" not in current.columns:
            current["is_waste"] = current.get("warehouse_no", pd.Series(index=current.index)).isin(WASTE_WAREHOUSES)
        waste_mask = current["is_waste"].fillna(False).astype(bool)

        usable = current.loc[~waste_mask].groupby("item_code", as_index=False).agg(
            current_stock=("derived_balance","sum"),
            nearest_expiry=("expiry_date","min")
        )
        waste = current.loc[waste_mask].groupby("item_code", as_index=False).agg(
            waste_qty=("derived_balance","sum"),
            waste_batches=("derived_balance","count"),
            waste_nearest_expiry=("expiry_date","min")
        )
        exp_window = current.loc[(~waste_mask) & (current["expiry_date"].notna()) & (current["expiry_date"] <= analysis_to + pd.Timedelta(days=int(expiry_horizon_days)))]
        expiry_risk = exp_window.groupby("item_code", as_index=False).agg(expiry_risk_qty=("derived_balance","sum"), expiry_risk_batches=("derived_balance","count"))
    else:
        usable = pd.DataFrame(columns=["item_code","current_stock","nearest_expiry"])
        waste = pd.DataFrame(columns=["item_code","waste_qty","waste_batches","waste_nearest_expiry"])
        expiry_risk = pd.DataFrame(columns=["item_code","expiry_risk_qty","expiry_risk_batches"])

    # Merge all
    base = items.merge(opening[["item_code","opening_qty"]], on="item_code", how="left")
    for d in [usable, waste, expiry_risk, sales_summary, mon_stats, p_summary]:
        base = base.merge(d, on="item_code", how="left")
    numeric_cols = [c for c in base.columns if c not in ["item_code","item_name","brand","item_group","category","unit1","unit2","unit3","nearest_expiry","waste_nearest_expiry","first_sale","last_sale","first_purchase","last_purchase","shelf_life_stability","expiry_risk_at_purchase"]]
    for c in numeric_cols:
        base[c] = pd.to_numeric(base[c], errors="coerce").fillna(0)
    base["opening_qty"] = base["opening_qty"].fillna(0)
    base["current_stock"] = base["current_stock"].fillna(0)
    base["waste_qty"] = base["waste_qty"].fillna(0)
    base["monthly_demand"] = base["monthly_demand"].fillna(base["total_sales_qty"] / observed_months).fillna(0)
    base["demand_sigma"] = base["demand_sigma"].fillna(0)
    base["demand_cov"] = base.apply(lambda r: safe_div(r["demand_sigma"], r["monthly_demand"], 0), axis=1)
    base["movement_frequency"] = base["active_months"].apply(lambda x: safe_div(x, observed_months, 0))
    base["demand_pattern"] = base.apply(lambda r: demand_pattern(r["active_months"], observed_months, r["demand_cov"], r["category"]), axis=1)

    # Recommended coverage by item, using demand pattern + volatility + received shelf-life.
    rec_pairs = base.apply(recommended_coverage_months, axis=1)
    base["recommended_coverage_months"] = [x[0] for x in rec_pairs]
    base["coverage_recommendation_reason"] = [x[1] for x in rec_pairs]
    base["planning_coverage_months"] = np.where(use_recommended_coverage, base["recommended_coverage_months"], coverage_months)

    # Seasonal uplift can be global or scoped by brand / item keyword.
    scope = str(seasonal_scope or "").strip().lower()
    if seasonal_uplift and scope:
        season_mask = base["brand"].astype(str).str.lower().str.contains(scope, na=False) | base["item_name"].astype(str).str.lower().str.contains(scope, na=False)
    elif seasonal_uplift:
        season_mask = pd.Series(True, index=base.index)
    else:
        season_mask = pd.Series(False, index=base.index)
    base["seasonal_uplift_pct"] = np.where(season_mask, seasonal_uplift, 0)
    base["seasonal_event"] = np.where(season_mask, seasonal_event_name or "Manual Season", "")
    base["season_signal"] = np.where(season_mask, "Seasonal uplift applied", "No seasonal adjustment")
    base["monthly_demand_adj"] = base["monthly_demand"] * (1 + base["seasonal_uplift_pct"]/100)

    base["coverage_months"] = base.apply(lambda r: safe_div(r["current_stock"], r["monthly_demand_adj"], 999 if r["current_stock"]>0 else 0), axis=1)
    base["safety_stock"] = base["demand_sigma"] * service_level_z * np.sqrt(max(1, lead_time_days/30))
    base["reorder_point"] = (base["monthly_demand_adj"] * (lead_time_days/30)) + base["safety_stock"]
    base["target_stock"] = (base["monthly_demand_adj"] * base["planning_coverage_months"]) + base["safety_stock"]
    base["base_suggested_po_qty"] = (base["target_stock"] - base["current_stock"]).clip(lower=0)
    base["order_round_factor"] = base.apply(largest_unit_factor, axis=1)
    base["suggested_po_qty"] = base.apply(lambda r: round_up_to_pack(r["base_suggested_po_qty"], r["order_round_factor"]), axis=1)
    base["rounding_note"] = base.apply(lambda r: f"Rounded to largest unit factor {r['order_round_factor']:g}", axis=1)
    base["waste_ratio"] = base.apply(lambda r: safe_div(r["waste_qty"], r["current_stock"] + r["waste_qty"], 0), axis=1)
    base["expiry_risk_qty"] = base["expiry_risk_qty"].fillna(0)
    base["stock_risk"] = np.select(
        [base["current_stock"] <= 0, base["coverage_months"] < 1, base["coverage_months"] > coverage_months*1.5, base["waste_ratio"] >= 0.15],
        ["Out of Stock", "Understock Risk", "Overstock Risk", "Waste Impact"],
        default="Normal"
    )
    base["po_decision"] = np.select(
        [base["category"].eq("Devices"), base["suggested_po_qty"].le(0), base["waste_ratio"].ge(0.15), base["expiry_risk_qty"].gt(0)],
        ["Manual Review - Device", "No Need", "Blocked - Waste Issue", "Review Expiry Before PO"],
        default="Suggested Order"
    )
    base["movement_signal"] = np.select(
        [base["active_months"].le(0), base["movement_frequency"].ge(.8), base["movement_frequency"].ge(.5), base["movement_frequency"].ge(.25)],
        ["No sales movement", "Frequent monthly movement", "Repeated batch movement", "Planned/bulk movement"],
        default="Project/tender or rare movement"
    )
    base["waste_signal"] = np.select(
        [base["waste_qty"].le(0), base["waste_ratio"].ge(.25), base["waste_ratio"].ge(.10)],
        ["No waste record", "High waste impact", "Moderate waste impact"],
        default="Low waste impact"
    )
    # Purchase while enough stock indicator
    enough_counts = []
    if not purchases_period.empty:
        # Precomputed cumulative logic per purchase using opening and prior sales/purchases
        op_map = opening.set_index("item_code")["opening_qty"].to_dict() if not opening.empty else {}
        for code, grp in purchases_period.groupby("item_code"):
            grp = grp.sort_values("purchase_date")
            cnt = 0
            md = float(base.loc[base["item_code"]==code, "monthly_demand"].iloc[0]) if (base["item_code"]==code).any() else 0
            for _, pr in grp.iterrows():
                d = pr["purchase_date"]
                prior_p = purchases[(purchases["item_code"]==code) & (purchases["purchase_date"] < d)]["purchase_qty"].sum() if not purchases.empty else 0
                prior_s = sales[(sales["item_code"]==code) & (sales["sale_date"] < d)]["sales_qty"].sum() if not sales.empty else 0
                stock_at_purchase = op_map.get(code, 0) + prior_p - prior_s
                if md > 0 and stock_at_purchase / md >= coverage_months:
                    cnt += 1
            enough_counts.append({"item_code": code, "purchase_with_enough_stock_count": cnt})
        enough_df = pd.DataFrame(enough_counts)
        base = base.merge(enough_df, on="item_code", how="left")
    base["purchase_with_enough_stock_count"] = base.get("purchase_with_enough_stock_count", 0)
    base["purchase_with_enough_stock_count"] = base["purchase_with_enough_stock_count"].fillna(0)
    base["inventory_risk_score"] = base.apply(risk_score, axis=1)
    base["waste_reason_signal"] = np.select(
        [base["waste_qty"].le(0), base["monthly_demand"].le(0), base["waste_qty"].gt(base["monthly_demand"]*coverage_months), base["short_expiry_purchases"].gt(0), base["purchase_with_enough_stock_count"].gt(0)],
        ["No Waste", "No Demand / Dormant", "Overbuy vs Demand", "Short Expiry Supply", "Purchased While Covered"],
        default="Mixed / Review"
    )

    # Open customer orders impact: add open customer demand to PO engine.
    try:
        cust_lines = read_table("customer_order_lines")
        cust_orders = read_table("customer_orders")
        if not cust_lines.empty and not cust_orders.empty:
            cust_open = cust_orders[cust_orders.get("status", "Open").astype(str).str.lower().eq("open")].copy()
            if not cust_open.empty:
                open_lines = cust_lines.merge(cust_open[["order_id","serial_no"]], on="order_id", how="inner")
                co_sum = open_lines.groupby("item_code", as_index=False).agg(
                    customer_special_orders_qty=("qty_base_unit","sum"),
                    customer_order_count=("order_id","nunique"),
                    customer_order_refs=("serial_no", lambda x: ", ".join(sorted(set(map(str,x)))))
                )
                base = base.merge(co_sum, on="item_code", how="left")
            else:
                base["customer_special_orders_qty"] = 0
                base["customer_order_count"] = 0
                base["customer_order_refs"] = ""
        else:
            base["customer_special_orders_qty"] = 0
            base["customer_order_count"] = 0
            base["customer_order_refs"] = ""
    except Exception:
        base["customer_special_orders_qty"] = 0
        base["customer_order_count"] = 0
        base["customer_order_refs"] = ""
    base["customer_special_orders_qty"] = pd.to_numeric(base.get("customer_special_orders_qty", 0), errors="coerce").fillna(0)
    base["customer_order_count"] = pd.to_numeric(base.get("customer_order_count", 0), errors="coerce").fillna(0)
    base["customer_order_refs"] = base.get("customer_order_refs", "").fillna("") if hasattr(base.get("customer_order_refs", ""), "fillna") else base.get("customer_order_refs", "")
    base["customer_order_impact"] = base["customer_special_orders_qty"]
    base["final_suggested_po_qty"] = base["suggested_po_qty"] + base["customer_special_orders_qty"]

    return base, purchases_period, sales_period, current, observed_months


def to_excel_bytes(dfs):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        for name, df in dfs.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.sheets[name[:31]]
            wb = writer.book
            header_fmt = wb.add_format({"bold": True, "bg_color": "#1f4e78", "font_color": "white", "border": 1})
            for col_num, value in enumerate(df.columns.values):
                ws.write(0, col_num, value, header_fmt)
                width = min(max(12, len(str(value))+2), 34)
                ws.set_column(col_num, col_num, width)
    output.seek(0)
    return output.getvalue()


# ------------------------- Users / Orders Helpers -------------------------

PAGES = ["Dashboard", "Database", "Customer Orders", "Purchase Analysis", "Stock Analysis", "Waste & Expiry", "Auto PO", "Data Quality", "Users", "Export"]
PAGE_AR = {
    "Dashboard":"لوحة التحكم", "Database":"قاعدة البيانات", "Customer Orders":"طلبات العملاء",
    "Purchase Analysis":"تحليل المشتريات", "Stock Analysis":"تحليل المخزون", "Waste & Expiry":"التالف والصلاحية",
    "Auto PO":"Auto PO", "Data Quality":"جودة البيانات", "Users":"المستخدمين", "Export":"التصدير"
}

def ensure_app_tables():
    with conn() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS users (
            username TEXT PRIMARY KEY,
            role TEXT DEFAULT 'Viewer',
            can_dashboard INTEGER DEFAULT 1,
            can_database INTEGER DEFAULT 0,
            can_customer_orders INTEGER DEFAULT 0,
            can_purchase_analysis INTEGER DEFAULT 1,
            can_stock_analysis INTEGER DEFAULT 1,
            can_waste_expiry INTEGER DEFAULT 1,
            can_auto_po INTEGER DEFAULT 1,
            can_data_quality INTEGER DEFAULT 1,
            can_users INTEGER DEFAULT 0,
            can_export INTEGER DEFAULT 0,
            can_upload INTEGER DEFAULT 0,
            can_edit_orders INTEGER DEFAULT 0
        )""")
        c.execute("""CREATE TABLE IF NOT EXISTS customer_orders (
            order_id INTEGER PRIMARY KEY AUTOINCREMENT,
            serial_no TEXT,
            post_date TEXT,
            customer_name TEXT,
            customer_no TEXT,
            has_po INTEGER,
            po_number TEXT,
            notes TEXT,
            status TEXT DEFAULT 'Open',
            created_by TEXT
        )""")
        c.execute("""CREATE TABLE IF NOT EXISTS customer_order_lines (
            line_id INTEGER PRIMARY KEY AUTOINCREMENT,
            order_id INTEGER,
            item_code TEXT,
            item_name TEXT,
            selected_unit TEXT,
            factor REAL,
            qty_entered REAL,
            qty_base_unit REAL,
            FOREIGN KEY(order_id) REFERENCES customer_orders(order_id)
        )""")
        cur=c.execute("SELECT COUNT(*) FROM users")
        if cur.fetchone()[0] == 0:
            c.execute("""INSERT INTO users VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                ('admin','Admin',1,1,1,1,1,1,1,1,1,1,1,1))
            c.execute("""INSERT INTO users VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                ('sales_user','Sales',0,0,1,0,0,0,0,0,0,0,0,1))
            c.execute("""INSERT INTO users VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                ('viewer','Viewer',1,0,0,1,1,1,1,1,0,1,0,0))
        c.commit()

def page_key(page):
    return 'can_' + page.lower().replace(' & ','_').replace(' ','_')

def get_users_df():
    return read_table('users')

def accessible_pages(user_row):
    pages=[]
    for p in PAGES:
        key=page_key(p)
        if key in user_row and int(user_row.get(key,0) or 0)==1:
            pages.append(p)
    return pages or ["Customer Orders"]

def create_customer_order(header, lines):
    with conn() as c:
        cur=c.execute("SELECT COALESCE(MAX(order_id),0)+1 FROM customer_orders")
        next_id=int(cur.fetchone()[0])
        serial=f"CO-{next_id:05d}"
        c.execute("""INSERT INTO customer_orders
            (serial_no,post_date,customer_name,customer_no,has_po,po_number,notes,status,created_by)
            VALUES (?,?,?,?,?,?,?,?,?)""", (
                serial, datetime.now().strftime('%Y-%m-%d %H:%M:%S'), header['customer_name'], header['customer_no'],
                int(header['has_po']), header.get('po_number',''), header.get('notes',''), 'Open', header.get('created_by','')
            ))
        oid=c.lastrowid
        for _,r in lines.iterrows():
            c.execute("""INSERT INTO customer_order_lines
                (order_id,item_code,item_name,selected_unit,factor,qty_entered,qty_base_unit)
                VALUES (?,?,?,?,?,?,?)""",(
                    oid, str(r['item_code']), str(r['item_name']), str(r['selected_unit']), float(r['factor']),
                    float(r['qty_entered']), float(r['qty_base_unit'])
                ))
        c.commit()
    st.cache_data.clear()
    return serial

def get_orders():
    o=read_table('customer_orders')
    l=read_table('customer_order_lines')
    return o,l

def style_table(df):
    # Pandas Styler for blue headers and soft cyan data background.
    return (df.style
            .set_table_styles([
                {'selector':'th','props':[('background-color','#1f4e78'),('color','white'),('font-weight','700'),('border','1px solid #d0d7e2'),('text-align','center')]},
                {'selector':'td','props':[('background-color','#f5fbff'),('color','#122033'),('border','1px solid #e5edf5')]},
            ])
            .format(precision=2, thousands=','))

# ------------------------- UI -------------------------

init_db(force=False)
if db_empty():
    init_db(force=True)
ensure_app_tables()

# Professional light UI theme
CSS2 = """
<style>
:root{
  --bg:#f4f8fb; --panel:#ffffff; --ink:#102033; --muted:#64748b; --blue:#1f4e78; --blue2:#2f75b5;
  --cyan:#f1fbff; --line:#dbe6f1; --green:#0f766e; --red:#b42318; --amber:#b45309;
}
html, body, [data-testid="stAppViewContainer"]{background:linear-gradient(180deg,#f6fbff,#eef6fb); color:var(--ink);}
[data-testid="stHeader"]{background:rgba(246,251,255,.92)}
.block-container{padding-top:1rem; max-width:1540px;}
.hero{background:linear-gradient(135deg,#ffffff 0%,#eef7ff 58%,#edfdf5 100%);border:1px solid var(--line);border-radius:24px;padding:22px 26px;box-shadow:0 14px 38px rgba(31,78,120,.09);margin-bottom:14px}
.hero h1{margin:0;font-size:31px;letter-spacing:-.7px;color:#0f172a}.hero p{margin:8px 0 0;color:#5b6b80;font-size:15px}
.page-title{background:#ffffff;border:1px solid var(--line);border-left:8px solid var(--blue);border-radius:18px;padding:16px 20px;margin:12px 0 14px;box-shadow:0 10px 26px rgba(31,78,120,.07)}
.page-title h2{margin:0;color:#0f172a;font-size:27px}.page-title p{margin:5px 0 0;color:#64748b;font-size:14px}
.nav-card{background:#fff;border:1px solid var(--line);border-radius:22px;padding:12px 14px;box-shadow:0 10px 28px rgba(31,78,120,.07);margin-bottom:12px}
.nav-card [data-testid="stRadio"] > label{display:block!important;font-weight:900!important;color:#1f4e78!important;font-size:15px!important;margin-bottom:8px!important}
.nav-card [data-baseweb="radio"]{background:#f7fbff;border:1px solid #cfe0f1;border-radius:16px;padding:9px 14px;margin:4px;box-shadow:0 5px 12px rgba(31,78,120,.06);min-height:42px}
.nav-card [aria-checked="true"]{background:#e8f2ff!important;border-color:#1f4e78!important;box-shadow:0 7px 18px rgba(31,78,120,.16)!important}
.nav-card p,.nav-card span{color:#102033!important;font-weight:800!important}
.kpi-card{background:#fff;border:1px solid var(--line);border-radius:18px;padding:16px;min-height:112px;box-shadow:0 9px 24px rgba(31,78,120,.07)}
.kpi-label{font-size:13px;color:#64748b;margin-bottom:7px;font-weight:700}.kpi-value{font-size:27px;font-weight:900;color:#102033}.kpi-foot{font-size:12px;color:#64748b;margin-top:5px}
.section-card{background:#fff;border:1px solid var(--line);border-radius:18px;padding:18px;margin:12px 0;box-shadow:0 10px 26px rgba(31,78,120,.06)}
.policy-card{background:#ffffff;border:1px solid #cfe0f1;border-radius:18px;padding:14px 16px;margin:8px 0 14px;box-shadow:0 8px 20px rgba(31,78,120,.05)}
.policy-card b{color:#1f4e78}.filter-label{font-size:13px;font-weight:900;color:#1f4e78;margin-bottom:5px}.small-note{font-size:12px;color:#64748b}.badge{display:inline-block;padding:4px 10px;border-radius:999px;background:#e8f2ff;color:#1f4e78;font-weight:800;font-size:12px;margin-right:5px}
[data-testid="stTextInput"] label,[data-testid="stTextArea"] label,[data-testid="stSelectbox"] label,[data-testid="stCheckbox"] label,[data-testid="stNumberInput"] label,[data-testid="stDateInput"] label{color:#1f4e78!important;font-weight:900!important;font-size:13px!important;opacity:1!important}
[data-baseweb="input"], [data-baseweb="textarea"], [data-baseweb="select"]{background:#ffffff!important;color:#102033!important;border:1px solid #bcd4ea!important;border-radius:12px!important}
[data-baseweb="input"] input, textarea, input{color:#102033!important;background:#ffffff!important;caret-color:#1f4e78!important}
[data-baseweb="select"] div{color:#102033!important;background:#ffffff!important}.stCheckbox span{color:#102033!important;font-weight:800!important}
[data-testid="stDataFrame"]{border:1px solid var(--line);border-radius:14px;overflow:hidden;box-shadow:0 7px 18px rgba(31,78,120,.05)}
</style>
"""
st.markdown(CSS2, unsafe_allow_html=True)

users = get_users_df()
with st.sidebar:
    st.markdown("### User & Planning")
    active_user = st.selectbox("Active User", users['username'].tolist() if not users.empty else ['admin'], index=0)
    user_row = users[users['username']==active_user].iloc[0].to_dict() if not users.empty else {}
    can_upload = bool(int(user_row.get('can_upload',0) or 0))
    can_edit_orders = bool(int(user_row.get('can_edit_orders',0) or 0))
    st.caption(f"Role: {user_row.get('role','')}")
    if st.button("Reload bundled Excel files", use_container_width=True, disabled=not can_upload):
        init_db(force=True); ensure_app_tables(); st.cache_data.clear(); st.success("Reloaded from bundled files.")
    today = date.today()
    analysis_from = st.date_input("Analysis From", value=date(2026,1,1))
    analysis_to = st.date_input("Analysis To", value=today)
    display_unit = st.selectbox("Display Unit", ["Unit 1", "Unit 2", "Unit 3"], index=0)
    coverage_months = st.number_input("Manual Coverage Target Months", 0.0, 24.0, 6.0, 0.5)
    use_recommended_coverage = st.checkbox("Use Recommended Coverage by Item", value=True, help="If checked, PO uses scientific coverage by demand pattern and shelf-life. If unchecked, manual coverage is used.")
    lead_time_days = st.number_input("Lead Time Days", 0, 365, 90, 5)
    service_level_z = st.selectbox("Service Level Z", [1.28, 1.65, 1.88, 2.33], index=1)
    expiry_horizon_days = st.number_input("Expiry Horizon Days", 0, 730, 180, 30)
    seasonal_event_name = st.text_input("Seasonal Event Name", value="", placeholder="Hajj / Influenza / Tender")
    seasonal_scope = st.text_input("Affected Brand or Item Keyword", value="", placeholder="All Test / Influenza / AFCO")
    seasonal_uplift = st.number_input("Seasonal Uplift %", 0.0, 300.0, 0.0, 5.0)

mtime = os.path.getmtime(DB_PATH) if os.path.exists(DB_PATH) else 0
analysis, purchases_period, sales_period, current_raw, observed_months = calc_all(
    mtime, analysis_from, analysis_to, coverage_months, lead_time_days, service_level_z, expiry_horizon_days, seasonal_uplift, use_recommended_coverage, seasonal_event_name, seasonal_scope
)

if not analysis.empty:
    factors = analysis.apply(lambda r: selected_factor(r, display_unit), axis=1)
    qty_cols = ["opening_qty","current_stock","waste_qty","expiry_risk_qty","total_sales_qty","monthly_demand","monthly_demand_adj","demand_sigma","safety_stock","reorder_point","target_stock","base_suggested_po_qty","suggested_po_qty","final_suggested_po_qty","customer_special_orders_qty","total_purchase_qty","avg_purchase_qty","last_purchase_qty","peak_monthly_demand","order_round_factor"]
    for c in qty_cols:
        if c in analysis.columns:
            analysis[c + "_display"] = analysis[c] / factors.replace(0, 1)

st.markdown("""
<div class="hero">
<h1>InventoryPro — Supply Chain & Stock Control Engine</h1>
<p>Database → Customer Orders → Purchases → Sales → Current/Waste Stock → Expiry → Auto PO. Medical distribution planning with 106/306 waste tracking, seasonal demand, expiry policy and role permissions.</p>
</div>
""", unsafe_allow_html=True)

allowed = accessible_pages(user_row)
if "current_page" not in st.session_state or st.session_state["current_page"] not in allowed:
    st.session_state["current_page"] = allowed[0]
st.markdown('<div class="nav-card">', unsafe_allow_html=True)
page = st.radio("Pages", allowed, horizontal=True, format_func=lambda x: PAGE_AR.get(x,x), key="current_page")
st.markdown('</div>', unsafe_allow_html=True)

PAGE_DESC = {
    "Dashboard":"Executive overview for stock, demand, expiry, waste and PO priorities.",
    "Database":"Item master, units, conversion factors and item classification.",
    "Customer Orders":"Capture customer demand and push open orders into Auto PO.",
    "Purchase Analysis":"Supplier purchasing behavior, shelf-life at purchase and purchase regularity.",
    "Stock Analysis":"Coverage, demand pattern, safety stock and stock-control indicators.",
    "Waste & Expiry":"Warehouse 106/306 waste, expiry risk and impact indicators.",
    "Auto PO":"Recommended purchase quantities, coverage policy and manual adjustment controls.",
    "Data Quality":"Missing data, movement gaps and master-data control checks.",
    "Users":"Page permissions and user access control.",
    "Export":"Download Excel reports from the current system state."
}
st.markdown(f"""<div class='page-title'><h2>{PAGE_AR.get(page,page)} <span style='font-size:16px;color:#64748b'>/ {page}</span></h2><p>{PAGE_DESC.get(page,'')}</p></div>""", unsafe_allow_html=True)

brands = ["All"] + sorted([x for x in analysis["brand"].dropna().unique().tolist() if str(x).strip()]) if not analysis.empty else ["All"]
categories = ["All"] + sorted([x for x in analysis["category"].dropna().unique().tolist() if str(x).strip()]) if not analysis.empty else ["All"]
colf1, colf2, colf3, colf4 = st.columns([1.4,1.2,1.2,1.2])
with colf1:
    st.markdown('<div class="filter-label">Supplier / Brand</div>', unsafe_allow_html=True)
    brand_filter = st.selectbox("Supplier / Brand", brands, label_visibility="collapsed")
with colf2:
    st.markdown('<div class="filter-label">Category</div>', unsafe_allow_html=True)
    cat_filter = st.selectbox("Category", categories, label_visibility="collapsed")
with colf3:
    st.markdown('<div class="filter-label">Stock Risk</div>', unsafe_allow_html=True)
    risk_filter = st.selectbox("Stock Risk", ["All"] + sorted(analysis["stock_risk"].dropna().unique().tolist()), label_visibility="collapsed")
with colf4:
    st.markdown('<div class="filter-label">PO Decision</div>', unsafe_allow_html=True)
    po_filter = st.selectbox("PO Decision", ["All"] + sorted(analysis["po_decision"].dropna().unique().tolist()), label_visibility="collapsed")

filtered = analysis.copy()
if brand_filter != "All": filtered = filtered[filtered["brand"] == brand_filter]
if cat_filter != "All": filtered = filtered[filtered["category"] == cat_filter]
if risk_filter != "All": filtered = filtered[filtered["stock_risk"] == risk_filter]
if po_filter != "All": filtered = filtered[filtered["po_decision"] == po_filter]

policy_text = "Recommended Coverage by Item" if use_recommended_coverage else "Manual Coverage Target"
st.markdown(f"""
<div class='policy-card'>
  <b>Coverage Policy:</b> {policy_text} &nbsp; | &nbsp;
  <b>Manual Coverage:</b> {coverage_months:g} months &nbsp; | &nbsp;
  <b>Lead Time:</b> {lead_time_days:g} days &nbsp; | &nbsp;
  <b>Display Unit:</b> {display_unit}<br>
  <span class='small-note'>Recommended Coverage Months appears in Stock Analysis and Auto PO. It is calculated from demand pattern, active months, volatility and shelf-life at purchase. If the checkbox is off, PO uses the manual coverage value.</span>
</div>
""", unsafe_allow_html=True)

def kpi(label, value, foot=""):
    st.markdown(f"""<div class="kpi-card"><div class="kpi-label">{label}</div><div class="kpi-value">{value}</div><div class="kpi-foot">{foot}</div></div>""", unsafe_allow_html=True)

c1,c2,c3,c4,c5 = st.columns(5)
with c1: kpi("Items", f"{len(filtered):,.0f}", "filtered items")
with c2: kpi("Current Stock", f"{filtered.get('current_stock_display', pd.Series(dtype=float)).sum():,.0f}", display_unit)
with c3: kpi("Waste Stock 106/306", f"{filtered.get('waste_qty_display', pd.Series(dtype=float)).sum():,.0f}", "expired / damaged warehouses")
with c4: kpi("Customer Orders", f"{filtered.get('customer_special_orders_qty_display', pd.Series(dtype=float)).sum():,.0f}", "open special orders")
with c5: kpi("Final Suggested PO", f"{filtered.get('final_suggested_po_qty_display', pd.Series(dtype=float)).sum():,.0f}", display_unit)

# ------------------------- Pages -------------------------
if page == "Dashboard":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Executive Dashboard")
    cc1, cc2 = st.columns([1.15, 1])
    with cc1:
        top_risk = filtered.sort_values("inventory_risk_score", ascending=False).head(15)
        if not top_risk.empty:
            fig = px.bar(top_risk, x="inventory_risk_score", y="item_name", color="stock_risk", orientation="h", title="Top Inventory Risk Items")
            fig.update_layout(height=520, yaxis={"categoryorder":"total ascending"}, paper_bgcolor='#ffffff', plot_bgcolor='#ffffff')
            st.plotly_chart(fig, use_container_width=True)
    with cc2:
        if not filtered.empty:
            risk_counts = filtered.groupby("stock_risk", as_index=False).size()
            st.plotly_chart(px.pie(risk_counts, values="size", names="stock_risk", title="Stock Risk Distribution", hole=.45), use_container_width=True)
            po_counts = filtered.groupby("po_decision", as_index=False).size()
            st.plotly_chart(px.bar(po_counts, x="po_decision", y="size", title="PO Decision Mix"), use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Database":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Database / Item Master")
    st.caption("هذه صفحة قاعدة الأصناف الرئيسية. الأصناف والوحدات ومعاملات التحويل تُحفظ هنا وتُستخدم في كل التحليلات.")
    new_items = st.file_uploader("Upload new Item Master / Chart Item", type=["xlsx"], key="upload_items", disabled=not can_upload)
    if new_items is not None and st.button("Import Item Master", use_container_width=True, disabled=not can_upload):
        write_table("items", load_items(new_items)); st.cache_data.clear(); st.success("Item master imported.")
    tree_cols = ["brand","item_group","item_code","item_name","category","unit1","unit2","unit3","unit1_factor","unit2_factor","unit3_factor"]
    st.dataframe(style_table(filtered[tree_cols].sort_values(["brand","item_group","item_code"])), use_container_width=True, height=580)
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Customer Orders":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("طلبات العملاء")
    st.caption("أدخل بيانات رأس الطلب أولًا، ثم اختر الأصناف والكميات. كل الحقول أدناه محفوظة بوضوح داخل قاعدة البيانات بعد الضغط على Post.")
    st.markdown('<div class="small-note">Header fields: Customer Name, Customer Number, PO status, PO number and notes. Then enter item quantities below.</div>', unsafe_allow_html=True)
    h1,h2,h3,h4 = st.columns([1.4,1,1,1])
    with h1: customer_name = st.text_input("اسم العميل", placeholder="مثال: مستشفى / مختبر ...")
    with h2: customer_no = st.text_input("رقم العميل", placeholder="Customer ID / account no.")
    with h3: has_po = st.checkbox("بأمر شراء؟")
    with h4: po_number = st.text_input("رقم أمر الشراء", disabled=not has_po, placeholder="PO Number")
    notes = st.text_area("ملاحظات", height=90, placeholder="أي شروط تسليم، موسم، ملاحظة عميل، أو سبب خاص...")
    order_brand = st.selectbox("اختر المورد/البرند لعرض الأصناف", brands, key="order_brand")
    order_unit = st.selectbox("وحدة الطلب", ["Unit 1", "Unit 2", "Unit 3"], index=["Unit 1","Unit 2","Unit 3"].index(display_unit) if display_unit in ["Unit 1","Unit 2","Unit 3"] else 0)
    item_tree = analysis.copy()
    if order_brand != "All": item_tree = item_tree[item_tree["brand"]==order_brand]
    item_tree = item_tree[["brand","item_group","item_code","item_name","category","unit1","unit2","unit3","unit1_factor","unit2_factor","unit3_factor","current_stock_display"]].sort_values(["brand","item_group","item_code"]).copy()
    item_tree["selected_unit"] = order_unit
    item_tree["factor"] = item_tree.apply(lambda r: selected_factor(r, order_unit), axis=1)
    item_tree["qty_entered"] = 0.0
    st.caption("أدخل الكميات المطلوبة فقط أمام الأصناف. كل كمية تتحول تلقائيًا إلى Unit 1 داخل قاعدة البيانات.")
    edit_cols = ["brand","item_group","item_code","item_name","category","selected_unit","factor","current_stock_display","qty_entered"]
    order_edit = st.data_editor(
        item_tree[edit_cols],
        use_container_width=True,
        height=540,
        disabled=[c for c in edit_cols if c not in ["qty_entered"]],
        column_config={"qty_entered": st.column_config.NumberColumn("Qty", min_value=0, step=1)},
        key="customer_order_editor"
    )
    lines = order_edit[pd.to_numeric(order_edit["qty_entered"], errors="coerce").fillna(0) > 0].copy()
    lines["qty_base_unit"] = lines["qty_entered"].astype(float) * lines["factor"].astype(float)
    bpost1,bpost2,bpost3 = st.columns([1,1,3])
    with bpost1:
        post_clicked = st.button("Post Customer Order", use_container_width=True, disabled=not can_edit_orders)
    if post_clicked:
        if not customer_name.strip():
            st.error("أدخل اسم العميل أولًا.")
        elif lines.empty:
            st.error("لا توجد كميات مدخلة.")
        else:
            st.session_state["pending_order"] = {"header":{"customer_name":customer_name,"customer_no":customer_no,"has_po":has_po,"po_number":po_number,"notes":notes,"created_by":active_user}, "lines": lines}
    if "pending_order" in st.session_state:
        st.warning("هل أنت متأكد من إضافة طلب العميل؟")
        y,n = st.columns([1,1])
        with y:
            if st.button("Yes - Confirm Post", use_container_width=True):
                p=st.session_state.pop("pending_order")
                serial=create_customer_order(p["header"], p["lines"])
                st.success(f"تم حفظ الطلب: {serial}")
        with n:
            if st.button("No - Cancel", use_container_width=True):
                st.session_state.pop("pending_order", None); st.info("تم إلغاء العملية.")
    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("View Customer Orders")
    orders, lines_db = get_orders()
    if orders.empty:
        st.info("لا توجد طلبات عملاء محفوظة بعد.")
    else:
        summary = orders.copy()
        if not lines_db.empty:
            agg = lines_db.groupby('order_id', as_index=False).agg(total_lines=('line_id','count'), total_base_qty=('qty_base_unit','sum'))
            summary = summary.merge(agg, on='order_id', how='left')
        st.dataframe(style_table(summary.sort_values('order_id', ascending=False)), use_container_width=True, height=260)
        serials = summary.sort_values('order_id', ascending=False)['serial_no'].astype(str).tolist()
        sel = st.selectbox("افتح تفاصيل طلب", [""] + serials)
        if sel:
            oid = int(summary.loc[summary['serial_no'].astype(str)==sel, 'order_id'].iloc[0])
            det = lines_db[lines_db['order_id']==oid]
            st.dataframe(style_table(det), use_container_width=True, height=300)
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Purchase Analysis":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Purchase Analysis")
    up = st.file_uploader("Upload Purchases File", type=["xlsx"], key="upload_purchases", disabled=not can_upload)
    if up is not None and st.button("Import Purchases", use_container_width=True, disabled=not can_upload):
        write_table("purchases", load_purchases(up)); st.cache_data.clear(); st.success("Purchases imported.")
    purchase_cols = ["brand","item_code","item_name","category","purchase_count","total_purchase_qty_display","avg_purchase_qty_display","last_purchase_qty_display","first_purchase","last_purchase","purchase_frequency_days","avg_shelf_life_months","min_shelf_life_months","max_shelf_life_months","shelf_life_stability","expiry_risk_at_purchase","short_expiry_pct"]
    pview = filtered[[c for c in purchase_cols if c in filtered.columns]].copy()
    if "purchase_count" in pview: pview = pview[pview["purchase_count"]>0].sort_values(["brand","purchase_count"], ascending=[True,False])
    st.dataframe(style_table(pview), use_container_width=True, height=620)
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Stock Analysis":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Stock Analysis")
    c_a,c_b,c_c = st.columns(3)
    with c_a:
        uo = st.file_uploader("Upload Opening Balance", type=["xlsx"], key="upload_opening", disabled=not can_upload)
        if uo is not None and st.button("Import Opening", use_container_width=True, disabled=not can_upload): write_table("opening", load_opening(uo)); st.cache_data.clear(); st.success("Opening imported.")
    with c_b:
        us = st.file_uploader("Upload Sales File", type=["xlsx"], key="upload_sales", disabled=not can_upload)
        if us is not None and st.button("Import Sales", use_container_width=True, disabled=not can_upload): write_table("sales", load_sales(us)); st.cache_data.clear(); st.success("Sales imported.")
    with c_c:
        uc = st.file_uploader("Upload Current / Movement / Waste File", type=["xlsx"], key="upload_current", disabled=not can_upload)
        if uc is not None and st.button("Import Current/Waste", use_container_width=True, disabled=not can_upload): write_table("current_stock", load_current(uc)); st.cache_data.clear(); st.success("Current imported.")
    stock_cols = ["brand","item_code","item_name","category","opening_qty_display","current_stock_display","monthly_demand_adj_display","planning_coverage_months","recommended_coverage_months","coverage_months","demand_sigma_display","demand_cov","active_months","movement_frequency","demand_pattern","movement_signal","waste_signal","stock_risk","inventory_risk_score"]
    st.dataframe(style_table(filtered[[c for c in stock_cols if c in filtered.columns]].sort_values("inventory_risk_score", ascending=False)), use_container_width=True, height=650)
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Waste & Expiry":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Waste & Expiry Control")
    waste_cols = ["brand","item_code","item_name","category","current_stock_display","waste_qty_display","waste_ratio","waste_batches","nearest_expiry","waste_nearest_expiry","expiry_risk_qty_display","expiry_risk_batches","waste_reason_signal","purchase_with_enough_stock_count"]
    wview = filtered[[c for c in waste_cols if c in filtered.columns]].copy()
    if "waste_qty_display" in wview and "expiry_risk_qty_display" in wview:
        wview = wview[(wview["waste_qty_display"]>0) | (wview["expiry_risk_qty_display"]>0)].sort_values(["waste_qty_display","expiry_risk_qty_display"], ascending=False)
    st.dataframe(style_table(wview), use_container_width=True, height=620)
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Auto PO":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Auto PO — Suggested Coverage, Customer Orders & Manual Adjustments")
    po_cols = [
        "brand","item_code","item_name","category","current_stock_display","monthly_demand_adj_display","avg_sale_qty","sales_order_count","active_months","movement_signal",
        "customer_special_orders_qty_display","customer_order_count","customer_order_refs","customer_order_impact_display",
        "waste_qty_display","waste_signal","seasonal_event","seasonal_uplift_pct","season_signal","planning_coverage_months","recommended_coverage_months","coverage_recommendation_reason",
        "coverage_months","safety_stock_display","reorder_point_display","target_stock_display","base_suggested_po_qty_display","suggested_po_qty_display","final_suggested_po_qty_display","rounding_note","po_decision","demand_pattern","stock_risk"
    ]
    poview = filtered[[c for c in po_cols if c in filtered.columns]].sort_values(["po_decision","final_suggested_po_qty_display"], ascending=[True,False]).copy()
    poview["Adjusted Order Qty"] = np.nan
    poview["Change Reason"] = ""
    poview["Change Note"] = ""
    edited_po = st.data_editor(
        poview, use_container_width=True, height=680,
        disabled=[c for c in poview.columns if c not in ["Adjusted Order Qty","Change Reason","Change Note"]],
        column_config={
            "customer_order_refs": st.column_config.TextColumn("Customer Order Refs"),
            "Change Reason": st.column_config.SelectboxColumn("Change Reason", options=["", "طلب عميل محدد", "فترة موسمية", "أخرى"]),
            "Adjusted Order Qty": st.column_config.NumberColumn("Adjusted Order Qty", min_value=0, step=1),
            "Change Note": st.column_config.TextColumn("Change Note")
        }, key="po_editor_final")
    st.session_state["edited_po"] = edited_po
    st.caption("Customer Special Orders are automatically added to Final Suggested PO while order status remains Open.")
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Data Quality":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Data Quality")
    q = analysis.copy()
    q["missing_unit_factor"] = ((q["unit1_factor"].fillna(0)<=0) | ((q["unit2"].fillna("")!="") & (q["unit2_factor"].fillna(0)<=0)) | ((q["unit3"].fillna("")!="") & (q["unit3_factor"].fillna(0)<=0)))
    q["no_purchase_history"] = q["purchase_count"].fillna(0).eq(0)
    q["no_sales_history"] = q["total_sales_qty"].fillna(0).eq(0)
    q["no_current_stock_record"] = q["current_stock"].fillna(0).eq(0)
    dq_cols = ["brand","item_code","item_name","category","missing_unit_factor","no_purchase_history","no_sales_history","no_current_stock_record","opening_qty","current_stock","purchase_count","total_sales_qty"]
    st.dataframe(style_table(q[dq_cols].sort_values(["missing_unit_factor","no_purchase_history","no_sales_history"], ascending=False)), use_container_width=True, height=650)
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Users":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Users & Page Permissions")
    st.caption("حدد صلاحيات كل مستخدم حسب الصفحة. مثال: sales_user يستطيع إدخال طلبات العملاء فقط ولا يستطيع رفع ملفات.")
    users_df = get_users_df().copy()
    edit_users = st.data_editor(users_df, use_container_width=True, height=420, num_rows="dynamic", key="users_editor")
    if st.button("Save User Permissions", use_container_width=True):
        with conn() as c:
            edit_users.to_sql('users', c, if_exists='replace', index=False)
        st.success("Permissions saved.")
    st.markdown('</div>', unsafe_allow_html=True)

elif page == "Export":
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("Export Reports")
    auto_po_export = st.session_state.get("edited_po")
    if auto_po_export is None:
        auto_po_export = filtered[[c for c in ["brand","item_code","item_name","category","current_stock_display","monthly_demand_adj_display","planning_coverage_months","recommended_coverage_months","coverage_months","safety_stock_display","reorder_point_display","target_stock_display","base_suggested_po_qty_display","suggested_po_qty_display","final_suggested_po_qty_display","customer_order_refs","po_decision","movement_signal","waste_signal","season_signal"] if c in filtered.columns]]
    orders, lines_db = get_orders()
    export_dfs = {"Stock Analysis": filtered, "Auto PO": auto_po_export, "Customer Orders": orders, "Customer Order Lines": lines_db,
                  "Waste Expiry": filtered[[c for c in ["brand","item_code","item_name","category","waste_qty_display","waste_ratio","expiry_risk_qty_display","waste_reason_signal"] if c in filtered.columns]],
                  "Purchase Analysis": filtered[[c for c in ["brand","item_code","item_name","purchase_count","total_purchase_qty_display","avg_shelf_life_months","shelf_life_stability","expiry_risk_at_purchase"] if c in filtered.columns]]}
    st.download_button("Download Excel Report", data=to_excel_bytes(export_dfs), file_name="InventoryPro_Final_Report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    st.markdown('</div>', unsafe_allow_html=True)
