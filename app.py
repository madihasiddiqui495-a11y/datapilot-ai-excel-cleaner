app.py
import streamlit as st
import pandas as pd

st.set_page_config(page_title="DataPilot AI", page_icon="📊")

st.title("DataPilot AI - Excel Data Cleaner")
st.write("Upload your Excel file and clean your data easily.")

uploaded_file = st.file_uploader(
    "Upload your Excel file",
    type=["xlsx", "csv"]
)

if uploaded_file is not None:
    if uploaded_file.name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    else:
        df = pd.read_excel(uploaded_file)

    st.subheader("Your Original Data")
    st.dataframe(df)

    if st.button("Clean My Data"):
        df = df.drop_duplicates()
        df = df.dropna(how="all")
        df.columns = df.columns.str.strip()

        st.success("Your data has been cleaned!")
        st.subheader("Cleaned Data")
        st.dataframe(df)

        output = df.to_csv(index=False).encode("utf-8-sig")

        st.download_button(
            "Download Cleaned CSV",
            data=output,
            file_name="cleaned_data.csv",
            mime="text/csv"
        )
s
