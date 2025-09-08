import json
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

# Lista de nombres a filtrar
nombres_permitidos = [
    "Inquisitor Baron Alzir", "Principe das Bateas", "bulla", "Inquisitor Jangotat",
    "CobrettiFC", "AG.Boeds", "Kvothe The Kingkiller", "gsdieg", "PetitSuit",
      "UserIDHidden", "Maxinoi II de Aviles", "AG.JValentine",
    "MrCafe", "J Seemore", "Sushuki", "Char.Lee", "jasmir7", "Verdike2",
    "Maud Flanders", "darcadrenalin", "T H E D O C T O R", "Huey George", "wingfield",
    "manu9373", "louis7", "Atmoral", "Henry the 8th", "Aussie Vegeta", "Divo The Nejach", "Reljic4", "Skinner The Nejach", "eDino WikiEd"
]

# Cargar el JSON
with open("0.json", "r", encoding="utf-8") as file:
    data = json.load(file)

# Si `top` ya es una lista, la usamos directamente
data_list = data["top"]

# Crear DataFrame solo con id, name y values, filtrando los nombres permitidos
df = pd.DataFrame(data_list)[["id", "name", "values"]]
df = df[df["name"].isin(nombres_permitidos)]  # Filtrar solo los nombres permitidos

# Guardar en Excel
archivo = "datos.xlsx"
df.to_excel(archivo, index=False)

# ---- Aplicar formato al Excel ----
wb = openpyxl.load_workbook(archivo)
ws = wb.active  # Obtener la hoja activa

# Aplicar formato a los encabezados (Negrita y centrado)
for cell in ws[1]:  
    cell.font = Font(bold=True)  
    cell.alignment = Alignment(horizontal="center")

# Ajustar el ancho de las columnas automáticamente
for col in ws.columns:
    max_length = 0
    col_letter = col[0].column_letter  
    for cell in col:
        try:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        except:
            pass
    ws.column_dimensions[col_letter].width = max_length + 2  

# Aplicar bordes a todas las celdas
thin_border = Border(left=Side(style="thin"), right=Side(style="thin"),
                     top=Side(style="thin"), bottom=Side(style="thin"))

for row in ws.iter_rows():
    for cell in row:
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center")  

# Guardar cambios
wb.save(archivo)
print("✅ Archivo 'datos.xlsx' generado correctamente con formato aplicado y filtrado.")


