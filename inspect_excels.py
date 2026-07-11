import openpyxl

def inspect_excel(filepath):
    print(f"\n=== Inspecting {filepath} ===")
    wb = openpyxl.load_workbook(filepath, read_only=True)
    print("Sheets:", wb.sheetnames)
    ws = wb.active
    print("Active sheet title:", ws.title)
    
    # Read first 5 rows
    rows = list(ws.iter_rows(max_row=5, values_only=True))
    for idx, row in enumerate(rows):
        print(f"Row {idx+1}: {row}")
    wb.close()

inspect_excel("LISTA ENTERA.xlsx")
inspect_excel("stock.xlsx")
