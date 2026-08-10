import openpyxl

wb = openpyxl.load_workbook("VII RESULT.xlsx")
sheet = wb["Sem 5"]

print("\n--- Bottom Block in VII RESULT.xlsx 'Sem 5' (Rows 70 to 95) ---")
for r in range(70, 95):
    row_vals = [sheet.cell(r, c).value for c in range(1, 20)]
    if any(v is not None for v in row_vals):
        print(f"Row {r:2d}: {row_vals}")

print("\n--- Bottom Block Cell Details ---")
for r in range(72, 95):
    for c in range(1, 20):
        cell = sheet.cell(r, c)
        if cell.value is not None:
            print(f"Cell ({r},{c}) [{openpyxl.utils.get_column_letter(c)}{r}]: val='{cell.value}' | font={cell.font.name} {cell.font.size} bold={cell.font.bold}")
