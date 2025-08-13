import streamlit as st
import pandas as pd
from functools import reduce
from io import BytesIO

# Set page settings
st.set_page_config(page_title="Keyword Position Comparer", layout="wide")
st.title("📊 Keyword Position Comparer")

# Add usage instructions
st.markdown("""
Use this tool to compare your client's rankings to competitors or use it to compare your client's current rankings to multiple snapshots from its history.  

### How to use:

📂 **Upload between 3 to 6 .xls or .xlsx spreadsheets** with only the following columns in order:

- A. Keyword  
- B. Position  
- C. Search Volume  
- D. CPC  
- E. URL  

⚠️ **Make sure the first spreadsheet you upload is the one for your client!**  

---

The Keyword Position Comparer will show you what multiple competitors are ranking for that your client is not, revealing the content gap with the click of a button.
""")

# File upload
uploaded_files = st.file_uploader(
    "Upload 3 to 6 .xls or .xlsx files",
    type=["xls", "xlsx"],
    accept_multiple_files=True
)

if uploaded_files:
    if len(uploaded_files) < 3:
        st.warning("Please upload at least 3 spreadsheets.")
    elif len(uploaded_files) > 6:
        st.warning("Please upload no more than 6 spreadsheets.")
    else:
        num_files = len(uploaded_files)
        dfs = []
        for i, file in enumerate(uploaded_files, start=1):
            try:
                df = pd.read_excel(file, engine="openpyxl" if file.name.endswith("xlsx") else "xlrd")
                df = df.iloc[:, :5]  # Ensure only first 5 columns are used
                df.columns = ["Keyword", f"Position_{i}", f"Search Volume_{i}", f"CPC_{i}", f"URL_{i}"]
                dfs.append(df)
            except Exception as e:
                st.error(f"Error reading file {file.name}: {e}")

        # Track keywords from the first spreadsheet
        keywords_in_first = set(dfs[0]["Keyword"].dropna())

        # Merge all files on Keyword using outer join
        merged_df = reduce(lambda left, right: pd.merge(left, right, on="Keyword", how="outer"), dfs)

        # Fill missing data
        for i in range(1, num_files + 1):
            merged_df[f"Position_{i}"] = merged_df[f"Position_{i}"].fillna("N/A")
            merged_df[f"URL_{i}"] = merged_df[f"URL_{i}"].fillna("N/A")

        # First non-null Search Volume and CPC
        merged_df["Search Volume"] = merged_df[[f"Search Volume_{i}" for i in range(1, num_files + 1)]].bfill(axis=1).iloc[:, 0].fillna("N/A")
        merged_df["CPC"] = merged_df[[f"CPC_{i}" for i in range(1, num_files + 1)]].bfill(axis=1).iloc[:, 0].fillna("N/A")

        # Count appearances
        position_cols = [f"Position_{i}" for i in range(1, num_files + 1)]
        merged_df["Appearances"] = merged_df[position_cols].apply(lambda row: sum(x != "N/A" for x in row), axis=1)

        # Build output DataFrame
        output_df = pd.DataFrame()
        output_df["Keyword"] = merged_df["Keyword"]
        for i in range(1, num_files + 1):
            output_df[f"Position from Spreadsheet {i}"] = merged_df[f"Position_{i}"]
        output_df["Search Volume"] = merged_df["Search Volume"]
        output_df["CPC"] = merged_df["CPC"]
        for i in range(1, num_files + 1):
            output_df[f"URL from Spreadsheet {i}"] = merged_df[f"URL_{i}"]
        output_df["Appearances"] = merged_df["Appearances"]

        # Split into three tabs
        tab1 = output_df[output_df["Keyword"].isin(keywords_in_first)].drop(columns=["Appearances"])
        tab2 = output_df[(~output_df["Keyword"].isin(keywords_in_first)) & (output_df["Appearances"] >= 2)].drop(columns=["Appearances"])
        tab3 = output_df[(~output_df["Keyword"].isin(keywords_in_first)) & (output_df["Appearances"] == 1)].drop(columns=["Appearances"])

        # Build downloadable Excel
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            tab1.to_excel(writer, sheet_name="Client", index=False)
            tab2.to_excel(writer, sheet_name="2+ Competitors", index=False)
            tab3.to_excel(writer, sheet_name="1 Competitor", index=False)
        output.seek(0)

        # Show download button
        st.success("Files processed successfully! Download your combined spreadsheet below:")
        st.download_button(
            label="📥 Download Combined Spreadsheet with 3 Tabs",
            data=output,
            file_name="combined_keywords_split.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        # Optional previews
        st.write("### Preview: From Spreadsheet 1")
        st.dataframe(tab1.head(20))

        st.write("### Preview: 2+ Appearances (Not in 1)")
        st.dataframe(tab2.head(20))

        st.write("### Preview: Only One (Not in 1)")
        st.dataframe(tab3.head(20))