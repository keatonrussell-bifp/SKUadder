import streamlit as st
import pandas as pd
import re
from io import BytesIO


# --------------------------------------------------
# Grade → Description Rules (UPDATED)
# --------------------------------------------------
def map_description(grade: str) -> str:
    grade = str(grade).upper().strip()

    if "APG" in grade:
        return "TAEDA PINE APG"
    if "DOG" in grade:
        return "DOG EAR"
    if re.search(r"\bIII/V\b|\bIII\b", grade):
        return "TAEDA PINE #3 COMMON"

    # 🔑 NEW RULE: default to DOG EAR if nothing matched
    return "DOG EAR"


# --------------------------------------------------
# Normalize Container Headers (header row = row 1 or 2)
# --------------------------------------------------
def normalize_container_sheet(df: pd.DataFrame) -> pd.DataFrame:
    header_row = None

    for i in range(min(20, len(df))):
        row = df.iloc[i].astype(str).str.upper()
        if "GRADE" in row.values:
            header_row = i
            break

    if header_row is None:
        raise ValueError("Could not locate header row containing GRADE")

    df.columns = df.iloc[header_row].astype(str).str.strip().str.upper()
    return df.iloc[header_row + 1:].reset_index(drop=True)


# --------------------------------------------------
# Streamlit App
# --------------------------------------------------
st.set_page_config(page_title="SKU Matcher + Sales Assist", layout="wide")
st.title("📦 SKU Matcher + Sales Assist Generator")

st.write(
    "Upload a **SKU Lookup** file and a **Container List** file. "
    "The app will generate both a **SKU Match** and a **Sales Assist** Excel."
)

sku_file = st.file_uploader("Upload SKU Lookup Excel", type=["xlsx"])
container_file = st.file_uploader("Upload Container List Excel", type=["xlsx"])

if sku_file and container_file:
    try:
        # ----------------------------
        # Load SKU Lookup
        # ----------------------------
        sku_xls = pd.ExcelFile(sku_file)
        sku_df = None

        for sheet in sku_xls.sheet_names:
            temp = sku_xls.parse(sheet, dtype=str)
            temp.columns = temp.columns.astype(str).str.strip().str.upper()

            if {"SKU", "DESCRIPTION", "THICKNESS", "WIDTH", "LENGTH"}.issubset(temp.columns):
                sku_df = temp
                break

        if sku_df is None:
            st.error("SKU lookup must contain SKU, DESCRIPTION, THICKNESS, WIDTH, LENGTH")
            st.stop()

        sku_df = sku_df.fillna("")
        sku_df["DESCRIPTION"] = sku_df["DESCRIPTION"].str.upper().str.strip()

        sku_df["MATCH KEY"] = (
            sku_df["DESCRIPTION"] + "|" +
            sku_df["THICKNESS"] + "|" +
            sku_df["WIDTH"] + "|" +
            sku_df["LENGTH"]
        )

        # ----------------------------
        # Load Container List
        # ----------------------------
        raw_df = pd.read_excel(container_file, header=None, dtype=str)
        cont_df = normalize_container_sheet(raw_df).fillna("")

        cont_df["MAPPED DESCRIPTION"] = cont_df["GRADE"].apply(map_description)

        cont_df["MATCH KEY"] = (
            cont_df["MAPPED DESCRIPTION"] + "|" +
            cont_df["THICKNESS"] + "|" +
            cont_df["WIDTH"] + "|" +
            cont_df["LENGTH"]
        )

        # ----------------------------
        # SKU Match
        # ----------------------------
        sku_match_df = cont_df.merge(
            sku_df[["SKU", "MATCH KEY"]],
            how="left",
            on="MATCH KEY"
        )

        st.success("SKU matching completed.")
        st.subheader("SKU Match Preview")
        st.dataframe(sku_match_df.head(50), use_container_width=True)

        # ----------------------------
        # Build Sales Assist Excel
        # ----------------------------
        order_number = (
            sku_match_df.get("ORDERNUMBER", "")
            .astype(str)
            .str.split("-")
            .str[0]
        )

        sales_assist_df = pd.DataFrame({
            "SKU": sku_match_df.get("SKU", ""),
            "Pieces": pd.to_numeric(sku_match_df.get("PCS", 0), errors="coerce").fillna(0),
            "Quantity": pd.to_numeric(sku_match_df.get("QTY", 0), errors="coerce").fillna(0),
            "QuantityUOM": "BF",
            "PriceUOM": "MBF",
            "PricePerUOM": 0,
            "OrderNumber": pd.to_numeric(order_number, errors="coerce").fillna(0),
            "ContainerNumber": sku_match_df.get("CONTAINER", ""),
            "ReloadReference": "",
            "Identifier": pd.to_numeric(
                sku_match_df.get("PACKAGEID", 0),
                errors="coerce"
            ).fillna(0),
            "ProFormaPrice": 0
        })

        # ----------------------------
        # Download buttons
        # ----------------------------
        def to_excel_bytes(df):
            output = BytesIO()
            df.to_excel(output, index=False)
            output.seek(0)
            return output

        st.download_button(
            "⬇️ Download SKU Match Excel",
            data=to_excel_bytes(sku_match_df),
            file_name="SKU_Match.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        st.download_button(
            "⬇️ Download Sales Assist Excel",
            data=to_excel_bytes(sales_assist_df),
            file_name="Sales_Assist.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"Error processing files: {e}")

else:
    st.info("Please upload both the SKU lookup file and the container list file.")
