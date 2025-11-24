import streamlit as st
import pandas as pd
import re
from io import BytesIO
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

# Page configuration
st.set_page_config(page_title="RIS Analysis Tool", page_icon="📊", layout="wide")
st.title("📊 RIS Analysis Tool")
st.markdown("Upload your Excel files to analyze RIS vs Non-RIS distribution by brand, cluster and state.")

# helper funcs
def normalize(s):
    return s.astype(str).str.strip().str.upper().replace({"": pd.NA})

def normalize_text(s):
    if pd.isna(s):
        return ""
    s = str(s).replace("\xa0", " ")
    s = s.lower().strip()
    s = re.sub(r"[^\w\s]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s.replace(" ", "")

def safe_correct(raw, canon_map):
    norm = normalize_text(raw)
    return canon_map.get(norm, raw)

# Sidebar - file uploaders
st.sidebar.header("📁 Upload Files")
original_file = st.sidebar.file_uploader("Upload Original.xlsx", type=["xlsx"])
fc_file = st.sidebar.file_uploader("Upload FC Stat.xlsx", type=["xlsx"])
pm_file = st.sidebar.file_uploader("Upload PM.xlsx", type=["xlsx"])

# Build the cluster display DataFrame to mimic Excel pivot layout with percentages & grand total
def build_cluster_display_with_pct(cluster_df):
    """
    Input: cluster_df index=(State Cluster, Brand), columns include ['Non RIS', 'RIS', 'Grand Total']
    Output: display DataFrame with rows:
      - Cluster header row (Brand empty)
      - Brand rows (Non RIS, RIS, Grand Total, Non RIS %, RIS %)
      - Cluster Total row (label '<Cluster> Cluster Total')
      - Final Overall Grand Total row at bottom
    """
    if cluster_df is None or cluster_df.empty:
        return pd.DataFrame()

    cols = [c for c in ["Non RIS", "RIS", "Grand Total"] if c in cluster_df.columns]
    rows = []
    idx = []

    # preserve cluster order as in index
    clusters = []
    for t in cluster_df.index:
        if t[0] not in clusters:
            clusters.append(t[0])

    for cl in clusters:
        # slice
        try:
            sub = cluster_df.loc[cl]
        except KeyError:
            continue
        # coerce
        if isinstance(sub, pd.Series):
            sub_df = pd.DataFrame([sub])
            sub_df.index = [sub.name]
        else:
            sub_df = sub.copy()

        # add cluster header (brand empty)
        rows.append([pd.NA]* (len(cols)+2))  # +2 for Non RIS% and RIS%
        idx.append((cl, "", ""))

        # brand rows
        for brand in sub_df.index:
            nonris = float(sub_df.at[brand, "Non RIS"]) if "Non RIS" in sub_df.columns else 0.0
            ris = float(sub_df.at[brand, "RIS"]) if "RIS" in sub_df.columns else 0.0
            grand = nonris + ris
            nonris_pct = (nonris / grand) if grand != 0 else 0.0
            ris_pct = (ris / grand) if grand != 0 else 0.0
            rows.append([nonris, ris, grand, nonris_pct, ris_pct])
            idx.append((cl, brand, ""))

        # cluster total row (sum)
        sc_total = sub_df[cols].sum(axis=0)
        sc_non = float(sc_total.get("Non RIS", 0.0))
        sc_ris = float(sc_total.get("RIS", 0.0))
        sc_grand = sc_non + sc_ris
        sc_non_pct = (sc_non / sc_grand) if sc_grand != 0 else 0.0
        sc_ris_pct = (sc_ris / sc_grand) if sc_grand != 0 else 0.0
        rows.append([sc_non, sc_ris, sc_grand, sc_non_pct, sc_ris_pct])
        idx.append((cl, f"{cl} Cluster Total", ""))

    # overall grand total
    try:
        grand = cluster_df[[c for c in ["Non RIS", "RIS"] if c in cluster_df.columns]].sum(axis=0)
        g_non = float(grand.get("Non RIS", 0.0))
        g_ris = float(grand.get("RIS", 0.0))
        g_grand = g_non + g_ris
        g_non_pct = (g_non / g_grand) if g_grand != 0 else 0.0
        g_ris_pct = (g_ris / g_grand) if g_grand != 0 else 0.0
        rows.append([g_non, g_ris, g_grand, g_non_pct, g_ris_pct])
        idx.append(("Grand Total", "Grand Total", ""))
    except Exception:
        pass

    display_cols = cols + ["Non RIS %", "RIS %"]
    df = pd.DataFrame(rows, columns=display_cols, index=pd.MultiIndex.from_tuples(idx, names=["State Cluster", "Brand", ""]))
    return df

# Excel sheet styling for cluster sheet (openpyxl)
def style_cluster_sheet_openpyxl(writer, sheet_name):
    ws = writer.sheets[sheet_name]
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    max_row = ws.max_row
    max_col = ws.max_column

    # apply borders + basic alignment
    for r in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
        for cell in r:
            cell.border = border
            # center numbers, left align labels
            if isinstance(cell.value, (int, float)):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # style rows
    for row in range(2, max_row+1):
        brand_val = ws.cell(row=row, column=2).value  # Brand is in col B
        try:
            if brand_val is None or str(brand_val).strip() == "":
                # cluster header row: darker band across first column (cluster name is in column A)
                for col in range(1, max_col+1):
                    cell = ws.cell(row=row, column=col)
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="B7CDE6", end_color="B7CDE6", fill_type="solid")
                a_cell = ws.cell(row=row, column=1)
                a_cell.alignment = Alignment(horizontal="left", indent=0)
            elif "Cluster Total" in str(brand_val):
                for col in range(1, max_col+1):
                    cell = ws.cell(row=row, column=col)
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")
            elif "Grand Total" in str(brand_val):
                for col in range(1, max_col+1):
                    cell = ws.cell(row=row, column=col)
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="9FB3C8", end_color="9FB3C8", fill_type="solid")
        except Exception:
            pass

    # indent brand column (B) for brand rows only
    for row in range(2, max_row+1):
        bcell = ws.cell(row=row, column=2)
        if bcell.value and "Cluster Total" not in str(bcell.value) and "Grand Total" not in str(bcell.value):
            bcell.alignment = Alignment(horizontal="left", indent=2)

    # adjust column widths
    for col in range(1, max_col+1):
        col_letter = get_column_letter(col)
        ws.column_dimensions[col_letter].width = 18

# Format helper for percent / numbers in Excel sheets
def apply_number_formats(ws, percent_cols_idx, number_cols_idx, header_row=1):
    max_row = ws.max_row
    for r in range(header_row + 1, max_row + 1):
        for c in percent_cols_idx:
            try:
                cell = ws.cell(row=r, column=c)
                cell.number_format = '0.00%'
            except Exception:
                pass
        for c in number_cols_idx:
            try:
                cell = ws.cell(row=r, column=c)
                cell.number_format = '#,##0'
            except Exception:
                pass

# Main app
if original_file and fc_file and pm_file:
    try:
        with st.spinner("Loading data..."):
            original_file.seek(0)
            Working = pd.read_excel(original_file)
            fc_file.seek(0)
            FC = pd.read_excel(fc_file)
            pm_file.seek(0)
            PM = pd.read_excel(pm_file)
        st.success("Files loaded ✅")
        st.write(f"Original rows: {len(Working)} — FC rows: {len(FC)} — PM rows: {len(PM)}")

        if st.button("🔄 Process Data"):
            with st.spinner("Processing..."):
                # --- merging & normalization
                key_col_name = "fulfillment-center-id"
                required_cols = ["FC", "State", "Cluster"]
                if key_col_name not in Working.columns:
                    st.error(f"Missing column: {key_col_name}")
                    st.stop()
                missing = [c for c in required_cols if c not in FC.columns]
                if missing:
                    st.error(f"FC file missing columns: {missing}")
                    st.stop()

                # Merge FC info
                FC_lookup = FC[["FC", "State", "Cluster"]].copy()
                FC_lookup.columns = ["lookup_key", "fulfillment_state", "cluster"]
                Working["_join"] = normalize(Working[key_col_name])
                FC_lookup["_join"] = normalize(FC_lookup["lookup_key"])
                Working = Working.merge(FC_lookup[["_join", "fulfillment_state", "cluster"]], how="left", left_on="_join", right_on="_join")
                Working.drop(columns=["_join"], inplace=True)

                # Normalize ship-state
                fc_states = FC["State"].dropna().astype(str).str.strip().tolist()
                canon_map = {normalize_text(s): s.strip() for s in fc_states if normalize_text(s) != ""}
                if "ship-state_original" not in Working.columns:
                    Working["ship-state_original"] = Working.get("ship-state", pd.NA)
                Working["ship-state"] = Working["ship-state_original"].apply(lambda x: safe_correct(x, canon_map))

                # Sheet2 VLOOKUP (A:C) using fulfillment-center-id
                try:
                    original_file.seek(0)
                    xl = pd.ExcelFile(original_file)
                    sheet2 = xl.parse(xl.sheet_names[1]) if len(xl.sheet_names) > 1 else None
                except Exception:
                    sheet2 = None

                if sheet2 is not None and sheet2.shape[1] >= 3:
                    map_df = sheet2.iloc[:, [0, 2]].copy()
                    map_df.columns = ["key_raw", "state_cluster_raw"]
                    map_df["_k"] = map_df["key_raw"].astype(str).apply(lambda x: str(x).strip().upper())
                    mapping = dict(zip(map_df["_k"], map_df["state_cluster_raw"]))
                    Working["State Cluster"] = Working[key_col_name].astype(str).apply(lambda x: mapping.get(str(x).strip().upper(), pd.NA))
                else:
                    Working["State Cluster"] = pd.NA

                # RIS status
                Working["RIS Status"] = Working.apply(
                    lambda row: "RIS" if str(row.get("ship-state_original", "")).strip().replace(" ", "") == str(row.get("fulfillment_state", "")).strip().replace(" ", "") else "Non RIS",
                    axis=1
                )

                # merge PM for brand (best-effort)
                PM_lookup = PM.iloc[:, 2:7].copy() if PM.shape[1] >= 7 else PM.copy()
                if PM_lookup.shape[1] >= 1:
                    brand_col = None
                    for col in PM_lookup.columns:
                        if str(col).strip().lower() in ("brand", "brand name"):
                            brand_col = col
                            break
                    if brand_col is None:
                        brand_col = PM_lookup.columns[-1]
                    PM_lookup = PM_lookup.iloc[:, [0, PM_lookup.columns.get_loc(brand_col)]].copy()
                    PM_lookup.columns = ["lookup_key", "Brand"]
                else:
                    PM_lookup = pd.DataFrame(columns=["lookup_key", "Brand"])

                if "sku" in Working.columns and not PM_lookup.empty:
                    Working = Working.merge(PM_lookup[["lookup_key", "Brand"]], how="left", left_on="sku", right_on="lookup_key")
                    if "lookup_key" in Working.columns:
                        try: Working.drop(columns=["lookup_key"], inplace=True)
                        except Exception: pass

                Working["Brand"] = Working.get("Brand", "Unknown")

                # Detailed pivot (brand -> fc state -> ship state)
                detailed_pivot = pd.pivot_table(Working, values="quantity-shipped", index=["Brand", "fulfillment_state", "ship-state"], columns="RIS Status", aggfunc="sum", fill_value=0)
                if not detailed_pivot.empty:
                    if "Non RIS" not in detailed_pivot.columns: detailed_pivot["Non RIS"] = 0
                    if "RIS" not in detailed_pivot.columns: detailed_pivot["RIS"] = 0
                    detailed_pivot["Grand Total"] = detailed_pivot["Non RIS"] + detailed_pivot["RIS"]
                    # add brand totals & state totals
                    brand_totals = detailed_pivot.groupby(level=0).sum()
                    brand_totals.index = [(brand, f"{brand} Total", "") for brand in brand_totals.index]
                    state_totals = detailed_pivot.groupby(level=[0, 1]).sum()
                    state_totals.index = [(brand, f"{state} Total", "") for brand, state in state_totals.index]
                    detailed_pivot_with_totals = pd.concat([detailed_pivot, state_totals, brand_totals]).sort_index()
                    # overall grand total
                    overall = detailed_pivot[["Non RIS", "RIS", "Grand Total"]].sum()
                    overall_idx = ("Grand Total", "", "")
                    overall_df = pd.DataFrame([overall.values], index=[overall_idx], columns=overall.index)
                    # concat
                    detailed_pivot_with_totals = pd.concat([detailed_pivot_with_totals, overall_df])
                else:
                    detailed_pivot_with_totals = detailed_pivot.copy()

                # Brand summary with % and overall grand total row
                brand_summary = pd.pivot_table(Working, values="quantity-shipped", index=["Brand"], columns="RIS Status", aggfunc="sum", fill_value=0, margins=False)
                if "Non RIS" not in brand_summary.columns: brand_summary["Non RIS"] = 0
                if "RIS" not in brand_summary.columns: brand_summary["RIS"] = 0
                brand_summary["Grand Total"] = brand_summary["Non RIS"] + brand_summary["RIS"]
                brand_summary["Non RIS%"] = (brand_summary["Non RIS"] / brand_summary["Grand Total"]).fillna(0)
                brand_summary["RIS%"] = (brand_summary["RIS"] / brand_summary["Grand Total"]).fillna(0)
                # add overall Grand Total row using concat (Pandas 2.x safe)
                overall_brand = brand_summary[["Non RIS", "RIS", "Grand Total"]].sum()
                overall_brand["Non RIS%"] = (overall_brand["Non RIS"] / overall_brand["Grand Total"]) if overall_brand["Grand Total"] != 0 else 0
                overall_brand["RIS%"] = (overall_brand["RIS"] / overall_brand["Grand Total"]) if overall_brand["Grand Total"] != 0 else 0
                overall_brand = overall_brand.rename("Grand Total")
                overall_brand_df = overall_brand.to_frame().T
                brand_summary = pd.concat([brand_summary, overall_brand_df])

                # Inventory placement brand summary (with margins)
                inventory_brand_summary = pd.pivot_table(Working, values="quantity-shipped", index=["Brand"], columns="RIS_by_Table", aggfunc="sum", fill_value=0, margins=True, margins_name="Grand Total") if "RIS_by_Table" in Working.columns else pd.DataFrame()
                if not inventory_brand_summary.empty:
                    if "Non RIS" not in inventory_brand_summary.columns: inventory_brand_summary["Non RIS"] = 0
                    if "RIS" not in inventory_brand_summary.columns: inventory_brand_summary["RIS"] = 0
                    inventory_brand_summary["Grand Total"] = inventory_brand_summary.get("Grand Total", inventory_brand_summary["Non RIS"] + inventory_brand_summary["RIS"])
                    inventory_brand_summary["Non RIS%"] = (inventory_brand_summary["Non RIS"] / inventory_brand_summary["Grand Total"]).fillna(0)
                    inventory_brand_summary["RIS%"] = (inventory_brand_summary["RIS"] / inventory_brand_summary["Grand Total"]).fillna(0)

                # Cluster pivot
                cluster_pivot = pd.pivot_table(Working, values="quantity-shipped", index=["State Cluster", "Brand"], columns="RIS Status", aggfunc="sum", fill_value=0)
                if not cluster_pivot.empty:
                    if "Non RIS" not in cluster_pivot.columns: cluster_pivot["Non RIS"] = 0
                    if "RIS" not in cluster_pivot.columns: cluster_pivot["RIS"] = 0
                    cluster_pivot["Grand Total"] = cluster_pivot["Non RIS"] + cluster_pivot["RIS"]

                # Build display cluster DF with percentages and grand total row
                display_cluster_df = build_cluster_display_with_pct(cluster_pivot)

            st.success("✅ Processing complete!")

            # Tabs and UI display
            tab1, tab2 = st.tabs(["📊 State-Based RIS Analysis", "🏭 Inventory Placement"])
            with tab1:
                st.subheader("Brand-Level Summary (with %)")
                st.dataframe(brand_summary.style.format({"Non RIS":"{:,.0f}","RIS":"{:,.0f}","Grand Total":"{:,.0f}","Non RIS%":"{:.2%}","RIS%":"{:.2%}"}), use_container_width=True)

                st.subheader("Detailed (Brand → FC State → Ship State)")
                st.dataframe(detailed_pivot_with_totals.style.format({"Non RIS":"{:,.0f}","RIS":"{:,.0f}","Grand Total":"{:,.0f}"}), use_container_width=True, height=400)

                st.subheader("Cluster Analysis — Excel-like structure")
                if display_cluster_df.empty:
                    st.info("No cluster data available (Sheet2 missing or no matches).")
                else:
                    def style_rows(s):
                        label = s.name[1]
                        if label == "":
                            return ["background-color: #B7CDE6; font-weight: bold; text-align:left" for _ in s]
                        elif "Cluster Total" in str(label):
                            return ["background-color: #E0E0E0; font-weight: bold;" for _ in s]
                        elif "Grand Total" in str(label):
                            return ["background-color: #9FB3C8; font-weight: bold;" for _ in s]
                        else:
                            return ["" for _ in s]

                    st.dataframe(display_cluster_df.style.apply(style_rows, axis=1).format({"Non RIS":"{:,.0f}","RIS":"{:,.0f}","Grand Total":"{:,.0f}","Non RIS %":"{:.2%}","RIS %":"{:.2%}"}), use_container_width=True, height=650)

            with tab2:
                st.header("Inventory Placement (Brand summary)")
                if not inventory_brand_summary.empty:
                    st.dataframe(inventory_brand_summary.style.format({"Non RIS":"{:,.0f}","RIS":"{:,.0f}","Grand Total":"{:,.0f}","Non RIS%":"{:.2%}","RIS%":"{:.2%}"}), use_container_width=True)
                else:
                    st.info("No Inventory Placement summary (RIS_by_Table missing).")

            # Downloads: include styled cluster sheet and proper number formats & percent formats
            st.subheader("📥 Download Report (Excel)")
            col1, col2 = st.columns(2)
            with col1:
                out = BytesIO()
                with pd.ExcelWriter(out, engine="openpyxl") as writer:
                    # Brand Summary
                    brand_summary.to_excel(writer, sheet_name="Brand Summary")
                    # Detailed
                    detailed_pivot_with_totals.to_excel(writer, sheet_name="Detailed Analysis")
                    # Inventory brand summary
                    if not inventory_brand_summary.empty:
                        inventory_brand_summary.to_excel(writer, sheet_name="Inventory Brand Summary")
                    # Cluster display (formatted DataFrame with %)
                    if not display_cluster_df.empty:
                        display_cluster_df.to_excel(writer, sheet_name="StateCluster Pivot")

                    # Format each written sheet: apply bold header, number formats, and percent formats
                    for sheet_name in writer.sheets:
                        ws = writer.sheets[sheet_name]
                        # bold header
                        for cell in ws[1]:
                            cell.font = Font(bold=True)

                        # map headers to column index
                        header_map = {col_idx+1: ws.cell(row=1, column=col_idx+1).value for col_idx in range(ws.max_column)}
                        percent_cols = [i for i, v in header_map.items() if isinstance(v, str) and ("%" in v or "Percent" in v or "Non RIS %" in v or "RIS %" in v or "Non RIS%" in v or "RIS%" in v)]
                        number_cols = [i for i, v in header_map.items() if isinstance(v, str) and any(k in v for k in ["Non RIS", "RIS", "Grand Total"])]

                        # apply number formats
                        apply_number_formats(ws, percent_cols_idx=percent_cols, number_cols_idx=number_cols, header_row=1)

                        # apply cluster sheet special styling if present
                        if sheet_name == "StateCluster Pivot":
                            style_cluster_sheet_openpyxl(writer, sheet_name)

                        # adjust column widths
                        for col in ws.columns:
                            max_len = 0
                            col_letter = get_column_letter(col[0].column)
                            for cell in col:
                                try:
                                    if cell.value:
                                        max_len = max(max_len, len(str(cell.value)))
                                except Exception:
                                    pass
                            ws.column_dimensions[col_letter].width = max(12, max_len + 2)

                out.seek(0)
                st.download_button("📦 Download Excel report", data=out, file_name="ris_cluster_report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

            with col2:
                st.download_button("📄 Download Processed Data (CSV)", data=Working.to_csv(index=False).encode("utf-8"), file_name="processed_data.csv", mime="text/csv")

    except Exception as e:
        st.error("Error: " + str(e))
        st.exception(e)

else:
    st.info("Please upload Original.xlsx, FC Stat.xlsx and PM.xlsx to proceed.")
    st.markdown("""
    - Original.xlsx must include Sheet2 where Column A = fulfillment-center-id and Column C = State Cluster (used for VLOOKUP style).
    - `fulfillment-center-id` column is required in the Original sheet.
    - `quantity-shipped` is used as measure.
    """)




