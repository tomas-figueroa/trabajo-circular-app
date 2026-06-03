import openpyxl

wb = openpyxl.load_workbook(r"C:\Users\TomásFigueroa\Desktop\circular-app\plantillas\Planilla de circulares FCMH 31-12-25.xlsx")
ws = wb.active

for row in ws.iter_rows(min_row=10, values_only=True):
    nro = row[0]
    nombre = row[1]
    print(f"Nro: {nro} | Nombre: {nombre}")