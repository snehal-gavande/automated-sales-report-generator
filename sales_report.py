import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

df = pd.read_excel("input/sales.xlsx")

print("**** SALES REPORT GENERATION *****")

total_sales = df["Sales"].sum()
print(f"\nTotal Sales :{total_sales}")

total_profit = df["Profit"].sum()
print("\nTotal Profit :",total_profit)

category_sales = (df.groupby("Category")["Sales"].sum().reset_index())
print("\nCategory wise Sales :",category_sales)

category_profit = (df.groupby("Category")["Profit"].sum().reset_index())
print("\nCategory wise Profit :",category_profit)

avg_category_sales = df.groupby("Category")["Sales"].mean().reset_index()
print("\nAverage Category Sales :",avg_category_sales)

avg_category_profit = (df.groupby("Category")["Profit"].mean().reset_index())
print("\nAverage Category Profit :",avg_category_profit)

region_sales = (df.groupby("Region")["Sales"].sum().reset_index())
print("\nRegion wise Sales :",region_sales)

avg_region_sales = (df.groupby("Region")["Sales"].mean().reset_index())
print("\nAverage Region Sales :",avg_region_sales)

region_profit = (df.groupby("Region")["Profit"].sum().reset_index())
print("\nRegion wise Profit :",region_profit)

avg_region_profit = (df.groupby("Region")["Profit"].mean().reset_index())
print("\nAverage Region Profit :",avg_region_profit)

with pd.ExcelWriter("output/sales_summary_report.xlsx") as writer:
    category_sales.to_excel(writer, sheet_name="Sales Category",index = False)
    category_profit.to_excel(writer, sheet_name="Profit Category",index = False)
    region_sales.to_excel(writer, sheet_name="Sales Region",index = False)
    region_profit.to_excel(writer, sheet_name="Profit Region",index = False)
    
wb = load_workbook("output/sales_summary_report.xlsx")

fill = PatternFill(fill_type = "solid",start_color = "00FF00")

thin = Side(style ="thin")
border = Border(left = thin, right = thin, top = thin, bottom = thin)

def format_sheet(ws,header_row = 2):
    #header formating
    for cell in ws[header_row]:
        if cell.value is not None:
            cell.font = Font(bold = True)
            cell.fill = fill
            cell.alignment = Alignment(horizontal = "center",vertical = "center")
            
    #borders 
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                cell.border = border
                   
      #freeze header
    ws.freeze_panes = f"A{header_row +1}"
       
      #Automatic column width
    for column in ws.columns:
           max_length = 0
           column_letter = get_column_letter(column[0].column)
           for cell in column:
                   if cell.value is not None:
                       max_length = max(
                       max_length,
                       len(str(cell.value))
                       )
                       ws.column_dimensions[column_letter].width = max_length + 4
    
ws = wb["Sales Category"]

ws.insert_rows(1)
ws.merge_cells("A1:B1")
ws["A1"] = "Sales Category Report"

ws["A1"].font =Font(bold = True, size = 14)

ws["A1"].alignment = Alignment(horizontal = "center", vertical = "center")

ws.row_dimensions[1].height = 25

ws["A1"].border = border 

format_sheet(ws)   

def add_title(ws, title):

    ws.insert_rows(1)

    ws.merge_cells("A1:B1")

    ws["A1"] = title

    ws["A1"].font = Font(
        bold=True,
        size=14
    )

    ws["A1"].alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    ws.row_dimensions[1].height = 25
    
ws = wb["Profit Category"]

add_title(ws, "Profit Category Report")
format_sheet(ws)

ws = wb["Sales Region"]

add_title(ws, "Sales Region Report")
format_sheet(ws)

ws = wb["Profit Region"]

add_title(ws, "Profit Region Report")
format_sheet(ws)

wb.save("output/sales_summary_report.xlsx")
