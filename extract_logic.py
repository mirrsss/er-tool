import openpyxl
import os

# --- CONFIGURATION ---
# Make sure your Excel file is in the same folder as this script
FILENAME = "CMT_v1.1.xlsm" 

def extract_excel_logic():
    print(f"--- Processing {FILENAME} ---")
    
    if not os.path.exists(FILENAME):
        print(f"ERROR: Could not find {FILENAME}. Please make sure it is in this folder.")
        return

    # Load the workbook (data_only=False to get formulas)
    try:
        wb = openpyxl.load_workbook(FILENAME, keep_vba=True, data_only=False)
    except Exception as e:
        print(f"Error loading file: {e}")
        return

    with open("excel_logic_report.txt", "w", encoding="utf-8") as f:
        f.write(f"REPORT FOR: {FILENAME}\n")
        f.write("="*40 + "\n\n")

        # 1. Print Named Ranges (often used for constants like Emission Factors)
        f.write("--- NAMED RANGES (CONSTANTS) ---\n")
        if wb.defined_names:
            for name_obj in wb.defined_names.definedName:
                f.write(f"Name: {name_obj.name} | Refers To: {name_obj.value}\n")
        else:
            f.write("No named ranges found.\n")
        f.write("\n")

        # 2. Iterate through every sheet to find data and formulas
        for sheetname in wb.sheetnames:
            sheet = wb[sheetname]
            f.write(f"--- SHEET: {sheetname} ---\n")
            
            # Scan every cell with data
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value:
                        # Check if it is a formula (starts with =)
                        val = str(cell.value)
                        is_formula = val.startswith("=")
                        
                        # Write to report
                        if is_formula:
                            f.write(f"[FORMULA] Cell {cell.coordinate}: {val}\n")
                        else:
                            # Only print labels/headers/values to keep it readable
                            f.write(f"[VALUE]   Cell {cell.coordinate}: {val}\n")
            f.write("\n" + "-"*20 + "\n")
            
    print("SUCCESS! Logic extracted to 'excel_logic_report.txt'")

if __name__ == "__main__":
    extract_excel_logic()