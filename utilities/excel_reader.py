from openpyxl import load_workbook

def get_excel_data():
     filepath = "../testdata/users_testdata.xlsx"
     workbook = load_workbook(filepath)
     sheet = workbook["LoginData"]

     data = []

     for r in range(2, sheet.max_row+1):
         username = sheet.cell(r,1).value
         password = sheet.cell(r,2).value
         data.append((username, password))

     return data    




