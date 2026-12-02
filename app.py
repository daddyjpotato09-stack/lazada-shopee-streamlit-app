import io
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="UGM - Lazada & Shopee Combined Report",
    page_icon="🌿",
    layout="wide",
)

# Light Green Theme Styling
st.markdown(
    """
    <style>
    .stApp {
        background-color: #F0FDF4;
    }
    .main-header {
        background-color: #DCFCE7;
        padding: 20px;
        border-radius: 10px;
        border-left: 6px solid #15803D;
        margin-bottom: 20px;
    }
    .main-header h1 {
        color: #14532D;
        margin: 0;
        font-size: 26px;
    }
    .main-header p {
        color: #166534;
        margin: 5px 0 0 0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="main-header">
        <h1>🌿 Lazada & Shopee Combined Settlement Report</h1>
        <p>Chronological Multi-Channel Cleared & Escrow Funds Report Ready for Checking</p>
    </div>
    """,
    unsafe_allow_html=True,
)

REQUIRED_COLS = [
    "Order ID",
    "Customer Name",
    "Username",
    "Customer Address",
    "City / Province",
    "Customer Contact Number",
    "Customer Email Address",
    "Gross Sales",
    "Discounts & Platform Charges",
    "Funds Release",
    "Platform",
    "Transaction Date",
]


def _clean_text(val, default="N/A"):
    if pd.isna(val):
        return default
    s = str(val).strip()
    return default if s == "" or s.lower() in ("nan", "none", "null") else s


def read_platform_report(uploaded_file, default_platform):
    """Reads cleared settlements and escrow sheets from a cleaned Lazada or Shopee report."""
    xls = pd.ExcelFile(uploaded_file)
    sheet_names = xls.sheet_names

    cleared_sheet = next(
        (
            s
            for s in sheet_names
            if any(k in s.lower() for k in ["cleared", "released", "payout", "settlement"])
        ),
        sheet_names[0],
    )
    escrow_sheet = next(
        (s for s in sheet_names if "escrow" in s.lower() or "pending" in s.lower()),
        sheet_names[1] if len(sheet_names) > 1 else None,
    )

    df_cleared = pd.read_excel(xls, sheet_name=cleared_sheet, dtype={"Order ID": str})
    if escrow_sheet:
        df_escrow = pd.read_excel(xls, sheet_name=escrow_sheet, dtype={"Order ID": str})
    else:
        df_escrow = pd.DataFrame(columns=REQUIRED_COLS)

    return df_cleared, df_escrow, default_platform


def normalize_table(df, platform_label, is_escrow=False):
    """Normalizes columns, formats values, and prepares timestamps for chronological sorting."""
    if df is None or df.empty:
        return pd.DataFrame(columns=REQUIRED_COLS + ["_sort_dt"])

    out = df.copy()
    out.columns = [str(c).strip() for c in out.columns]

    # Remove any prior summary total rows if re-uploading an exported sheet
    out = out[out["Order ID"].notna()].copy()
    out["Order ID"] = out["Order ID"].astype(str).str.strip()
    out = out[~out["Order ID"].str.upper().str.startswith("TOTAL")].copy()
    out = out[out["Order ID"] != ""].copy()

    alias_map = {
        "Date": "Transaction Date",
        "Customer Contact": "Customer Contact Number",
        "Customer Email": "Customer Email Address",
        "Discounts and Platform Charges": "Discounts & Platform Charges",
        "Username (Buyer)": "Username",
    }
    for src, dst in alias_map.items():
        if src in out.columns and dst not in out.columns:
            out[dst] = out[src]

    for col in REQUIRED_COLS:
        if col not in out.columns:
            if col in ["Gross Sales", "Discounts & Platform Charges", "Funds Release"]:
                out[col] = 0.0
            elif col == "Platform":
                out[col] = platform_label
            elif col == "Username":
                out[col] = out["Customer Name"] if "Customer Name" in out.columns else "Customer"
            elif col == "City / Province":
                city_s = out["City"] if "City" in out.columns else pd.Series([""] * len(out), index=out.index)
                prov_s = out["Province"] if "Province" in out.columns else pd.Series([""] * len(out), index=out.index)
                out[col] = [
                    f"{_clean_text(c, '')}, {_clean_text(p, '')}".strip(", ") or "N/A"
                    for c, p in zip(city_s, prov_s)
                ]
            else:
                out[col] = "N/A"

    for text_col in [
        "Customer Name",
        "Username",
        "Customer Address",
        "City / Province",
        "Customer Contact Number",
        "Customer Email Address",
        "Platform",
    ]:
        default_val = "Customer" if text_col in ["Customer Name", "Username"] else "N/A"
        out[text_col] = out[text_col].apply(lambda v: _clean_text(v, default_val))

    out.loc[out["Platform"] == "", "Platform"] = platform_label

    for num_col in ["Gross Sales", "Discounts & Platform Charges", "Funds Release"]:
        out[num_col] = pd.to_numeric(out[num_col], errors="coerce").fillna(0.0).round(2)

    if is_escrow:
        out["Funds Release"] = 0.00
        out["Discounts & Platform Charges"] = 0.00
    else:
        out["Discounts & Platform Charges"] = (out["Gross Sales"] - out["Funds Release"]).round(2)

    out["_sort_dt"] = pd.to_datetime(out["Transaction Date"], errors="coerce")
    out["Transaction Date"] = (
        out["_sort_dt"].dt.strftime("%Y-%m-%d %H:%M").fillna(out["Transaction Date"].astype(str))
    )

    return out[REQUIRED_COLS + ["_sort_dt"]]


def build_excel_export(cleared_df, escrow_df):
    """Creates a clean Excel file with totals rows and formatted currency columns."""
    buffer = io.BytesIO()

    def with_totals(df, label):
        display_df = df[REQUIRED_COLS].copy()
        if display_df.empty:
            return display_df
        totals_row = {col: "" for col in REQUIRED_COLS}
        totals_row["Order ID"] = f"TOTAL ({label}: {len(display_df)} orders)"
        totals_row["
