import streamlit as st
import pandas as pd
import openpyxl

# --- SETUP ---
st.set_page_config(page_title="CMT Online Tool", layout="wide")

def main():
    st.title("📊 CMT: Emissions Reduction Tool")
    st.markdown("""
    **Upload your CMT Excel file below.** This tool reads the data from your sheet and calculates results online.
    """)

    # 1. File Uploader
    uploaded_file = st.file_uploader("Upload CMT_v1.1.xlsm", type=["xlsx", "xlsm"])

    if uploaded_file:
        # Load the Excel file into Python
        xl = pd.ExcelFile(uploaded_file)
        
        # Show available sheets so you know what to pick
        sheet_names = xl.sheet_names
        st.success(f"File loaded! Found sheets: {', '.join(sheet_names)}")

        # --- TAB INTERFACE ---
        tab1, tab2 = st.tabs(["1. View Data", "2. Calculate Emissions"])

        with tab1:
            st.subheader("Inspect Your Data")
            # Let user pick a sheet to view
            selected_sheet = st.selectbox("Select a sheet to view:", sheet_names)
            df = pd.read_excel(uploaded_file, sheet_name=selected_sheet)
            st.dataframe(df)

        with tab2:
            st.subheader("Web Calculator")
            st.info("💡 Based on your Excel inputs")

            # NOTE: This is where we need the 'Logic' from your text report.
            # Below is an example of how to pull specific cells.
            
            # Example: Let's say your "Electricity" usage is usually in Sheet1, Row 2, Column B
            # In Python (Pandas), Row 2 is Index 0 (header) + 1, Column B is 'Electricity'
            
            try:
                # Attempt to read the first sheet for inputs
                # You can change 'Sheet1' to the actual name of your data sheet
                input_df = pd.read_excel(uploaded_file, sheet_name=0) 
                
                # We try to find a column that looks like 'Electricity' or 'Usage'
                # If your column is named "kWh", change 'Electricity' below to 'kWh'
                col_options = input_df.columns.tolist()
                
                elec_col = st.selectbox("Which column contains Electricity Usage?", col_options)
                gas_col = st.selectbox("Which column contains Gas Usage?", col_options)
                
                # THE CALCULATION (The Python version of your Excel formulas)
                # Formula: Usage * Factor
                # You can edit these factors based on your 'excel_logic_report.txt'
                ELEC_FACTOR = 0.45 
                GAS_FACTOR = 2.0
                
                if st.button("Calculate"):
                    total_elec = input_df[elec_col].sum() * ELEC_FACTOR
                    total_gas = input_df[gas_col].sum() * GAS_FACTOR
                    
                    st.metric("Total Electricity Emissions", f"{total_elec:,.2f} kg CO2e")
                    st.metric("Total Gas Emissions", f"{total_gas:,.2f} kg CO2e")
                    st.metric("Grand Total", f"{total_elec + total_gas:,.2f} kg CO2e")
                    
            except Exception as e:
                st.error(f"Could not automatically read data. Error: {e}")
                st.warning("Please check the 'View Data' tab to see your exact column names.")

if __name__ == "__main__":
    main()