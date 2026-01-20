import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

st.title("Campaign Code vs Journey ID Matcher & Highlight(First 8 Characters)")

# ---------------------------
# Upload files
# ---------------------------
pilot_file = st.file_uploader("Upload MAIN file (pilot_metadata_log_campaign_trg_tb_vw 1.csv)", type=["csv"])
key_file = st.file_uploader("Upload KEY file (Integrated Services Master 1.xlsx)", type=["xlsx"])

if pilot_file and key_file:

    # ---------------------------
    # Load files
    # ---------------------------
    sheet_name = "IDs Journey Details"
    pilot_df = pd.read_csv(pilot_file)
    key_df = pd.read_excel(key_file, sheet_name=sheet_name)

    # ---------------------------
    # Preprocessing
    # ---------------------------
    def clean_text(val):
        if pd.isna(val):
            return ""
        return str(val).upper().strip().replace(" ", "")

    pilot_df["campaign_clean"] = pilot_df["campaign_code"].apply(clean_text)
    key_df["journey_clean"] = key_df["Journey"].apply(clean_text)

    # ---------------------------
    # Match first 8 characters
    # ---------------------------
    pilot_df["prefix"] = pilot_df["campaign_clean"].str[:8]
    key_prefix_set = set(key_df["journey_clean"].str[:8])

    pilot_df["matched"] = pilot_df["prefix"].isin(key_prefix_set)

    # ---------------------------
    # Count matches
    # ---------------------------
    match_count = pilot_df["matched"].sum()
    st.success(f"✅ Total matched & highlighted rows: {match_count}")

    # ---------------------------
    # Save highlighted Excel
    # ---------------------------
    output_file = "pilot_metadata_highlighted.xlsx"

    pilot_df.drop(columns=["campaign_clean", "prefix"], inplace=True)
    pilot_df.to_excel(output_file, index=False, sheet_name="pilot_metadata")

    wb = load_workbook(output_file)
    ws = wb["pilot_metadata"]

    green_fill = PatternFill(
        start_color="90EE90",
        end_color="90EE90",
        fill_type="solid"
    )

    # Find campaign_code column
    campaign_col = None
    for col in ws.iter_cols(1, ws.max_column):
        if col[0].value == "campaign_code":
            campaign_col = col[0].column_letter
            break

    # Highlight matched rows
    for idx, is_match in enumerate(pilot_df["matched"], start=2):
        if is_match:
            ws[f"{campaign_col}{idx}"].fill = green_fill

    wb.save(output_file)

    # ---------------------------
    # Download button
    # ---------------------------
    with open(output_file, "rb") as f:
        st.download_button(
            label="⬇️ Download Highlighted Main File",
            data=f,
            file_name=output_file,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
