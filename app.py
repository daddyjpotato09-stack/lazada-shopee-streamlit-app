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
                city_s = (
                    out["City"]
                    if "City" in out.columns
                    else pd.Series([""] * len(out), index=out.index)
                )
                prov_s = (
                    out["Province"]
                    if "Province" in out.columns
                    else pd.Series([""] * len(out), index=out.index)
                )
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
        totals_row["Gross Sales"] = round(float(display_df["Gross Sales"].sum()), 2)
        totals_row["Discounts & Platform Charges"] = round(
            float(display_df["Discounts & Platform Charges"].sum()), 2
        )
        totals_row["Funds Release"] = round(float(display_df["Funds Release"].sum()), 2)
        return pd.concat([display_df, pd.DataFrame([totals_row])], ignore_index=True)

    cleared_out = with_totals(cleared_df, "CLEARED")
    escrow_out = with_totals(escrow_df, "ESCROW FUNDS")

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        cleared_out.to_excel(writer, sheet_name="Combined Cleared Settlements", index=False)
        escrow_out.to_excel(writer, sheet_name="Escrow Funds", index=False)

        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            for col_cells in ws.columns:
                col_letter = col_cells[0].column_letter
                header_val = str(col_cells[0].value or "")
                max_len = max(len(str(c.value or "")) for c in col_cells)
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 45)
                if header_val in ["Gross Sales", "Discounts & Platform Charges", "Funds Release"]:
                    for cell in col_cells[1:]:
                        if isinstance(cell.value, (int, float)):
                            cell.number_format = "#,##0.00"

    return buffer.getvalue()


# Sidebar Controls
st.sidebar.header("📁 Upload Cleaned Platform Reports")
lazada_file = st.sidebar.file_uploader(
    "1. Upload Cleaned Lazada Report (.xlsx)",
    type=["xlsx"],
    key="laz_comb_green",
)
shopee_file = st.sidebar.file_uploader(
    "2. Upload Cleaned Shopee Report (.xlsx)",
    type=["xlsx"],
    key="shp_comb_green",
)

st.sidebar.markdown("---")
st.sidebar.header("🕒 Chronological Order")

sort_choice = st.sidebar.radio(
    "Sort Transactions Chronologically",
    options=["Oldest to Newest", "Newest to Oldest"],
    index=0,
)
is_ascending = sort_choice == "Oldest to Newest"

if lazada_file and shopee_file:
    laz_c_raw, laz_e_raw, _ = read_platform_report(lazada_file, "Lazada")
    shp_c_raw, shp_e_raw, _ = read_platform_report(shopee_file, "Shopee")

    laz_c = normalize_table(laz_c_raw, "Lazada", is_escrow=False)
    shp_c = normalize_table(shp_c_raw, "Shopee", is_escrow=False)

    laz_e = normalize_table(laz_e_raw, "Lazada", is_escrow=True)
    shp_e = normalize_table(shp_e_raw, "Shopee", is_escrow=True)

    raw_cleared = pd.concat([laz_c, shp_c], ignore_index=True)
    raw_escrow = pd.concat([laz_e, shp_e], ignore_index=True)

    all_dates = pd.concat([raw_cleared["_sort_dt"], raw_escrow["_sort_dt"]]).dropna()

    st.sidebar.markdown("---")
    st.sidebar.header("📅 Date Range & Output Label")

    if not all_dates.empty:
        min_d = all_dates.min().date()
        max_d = all_dates.max().date()

        selected_range = st.sidebar.date_input(
            "Select Date Range to Include",
            value=(min_d, max_d),
            min_value=min_d,
            max_value=max_d,
        )

        if isinstance(selected_range, tuple) and len(selected_range) == 2:
            s_date, e_date = selected_range
        elif isinstance(selected_range, tuple) and len(selected_range) == 1:
            s_date = e_date = selected_range[0]
        else:
            s_date, e_date = min_d, max_d

        start_ts = pd.Timestamp(s_date)
        end_ts = pd.Timestamp(e_date).replace(hour=23, minute=59, second=59)

        def filter_by_date(df):
            has_dt = df["_sort_dt"].notna()
            in_range = (df["_sort_dt"] >= start_ts) & (df["_sort_dt"] <= end_ts)
            return df[(~has_dt) | in_range].copy()

        filtered_cleared = filter_by_date(raw_cleared)
        filtered_escrow = filter_by_date(raw_escrow)

        start_str = s_date.strftime("%b%d").lower()
        end_str = e_date.strftime("%b%d-%Y").lower()
        auto_date_tag = f"{start_str}-{end_str}"
    else:
        filtered_cleared = raw_cleared.copy()
        filtered_escrow = raw_escrow.copy()
        auto_date_tag = "undated"

    date_range_input = (
        st.sidebar.text_input("Output File Date Range", value=auto_date_tag).strip()
        or auto_date_tag
    )

    combined_cleared = (
        filtered_cleared.sort_values(
            by=["_sort_dt", "Platform", "Order ID"],
            ascending=[is_ascending, True, True],
            na_position="last",
        )
        .reset_index(drop=True)
    )

    combined_escrow = (
        filtered_escrow.sort_values(
            by=["_sort_dt", "Platform", "Order ID"],
            ascending=[is_ascending, True, True],
            na_position="last",
        )
        .reset_index(drop=True)
    )

    # Summary Metrics
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Cleared Orders", len(combined_cleared))
    m2.metric("Cleared Gross Sales", f"₱{combined_cleared['Gross Sales'].sum():,.2f}")
    m3.metric("Discounts & Charges", f"₱{combined_cleared['Discounts & Platform Charges'].sum():,.2f}")
    m4.metric("Funds Release", f"₱{combined_cleared['Funds Release'].sum():,.2f}")

    e1, e2 = st.columns(2)
    e1.metric("Escrow Orders (On Hold)", len(combined_escrow))
    e2.metric("Escrow Gross Sales (On Hold)", f"₱{combined_escrow['Gross Sales'].sum():,.2f}")

    st.markdown("---")

    tab1, tab2 = st.tabs(
        [
            f"📋 Combined Cleared Report ({len(combined_cleared)})",
            f"🔒 Escrow Funds ({len(combined_escrow)})",
        ]
    )

    with tab1:
        st.subheader("Combined Cleared Transactions (Chronological)")
        st.dataframe(combined_cleared[REQUIRED_COLS], use_container_width=True, hide_index=True)
        st.success(
            f"**Cleared Totals:** Orders: **{len(combined_cleared)}** | "
            f"Gross Sales: **₱{combined_cleared['Gross Sales'].sum():,.2f}** | "
            f"Discounts & Platform Charges: **₱{combined_cleared['Discounts & Platform Charges'].sum():,.2f}** | "
            f"Funds Release: **₱{combined_cleared['Funds Release'].sum():,.2f}**"
        )

    with tab2:
        st.subheader("Escrow Funds — Transactions Still on Hold (Chronological)")
        st.dataframe(combined_escrow[REQUIRED_COLS], use_container_width=True, hide_index=True)
        st.warning(
            f"**Escrow Totals:** Orders on Hold: **{len(combined_escrow)}** | "
            f"Escrow Gross Sales: **₱{combined_escrow['Gross Sales'].sum():,.2f}**"
        )

    output_filename = f"UGM-LAZADA-SHOPEE-combined-{date_range_input}.xlsx"
    excel_data = build_excel_export(combined_cleared, combined_escrow)

    st.sidebar.markdown("---")
    st.sidebar.download_button(
        label=f"📥 Download {output_filename}",
        data=excel_data,
        file_name=output_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("👈 Upload both cleaned Lazada and Shopee reports in the sidebar to generate the combined report.")
```[cite: 4]

Tip: if you use the **Copy** button in the top-right corner of the code block rather than dragging with your mouse, it's much less likely to drop characters or split a string mid-line.
