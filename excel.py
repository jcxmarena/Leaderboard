import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink

# Cargar el archivo Excel
archivo = "datos.xlsx"
df = pd.read_excel(archivo)

# Multiplicar "values" por 5 y crear "reward"
df["reward"] = df["values"] * 5

# Si reward > 25000, se queda en 25000
df["reward"] = df["reward"].apply(lambda x: 25000 if x > 25000 else x)

# Guardar los datos con la nueva columna en Excel
nuevo_archivo = "datos_modificados.xlsx"
df.to_excel(nuevo_archivo, index=False)

# Abrir el archivo para aplicar formato
wb = openpyxl.load_workbook(nuevo_archivo)
ws = wb.active

# Aplicar color verde a valores 25000 en la columna "reward"
fill_green = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")

# Encontrar la columna "reward" y "name"
reward_col_idx = None
name_col_idx = None

for col_idx, col in enumerate(ws.iter_cols(1, ws.max_column), start=1):
    if col[0].value == "reward":
        reward_col_idx = col_idx
    elif col[0].value == "name":
        name_col_idx = col_idx

# Aplicar formato de color a los valores 25000 en la columna "reward"
if reward_col_idx:
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=reward_col_idx, max_col=reward_col_idx):
        for cell in row:
            if cell.value == 25000:
                cell.fill = fill_green

# Lista de nombres y sus respectivos hipervínculos
nombres = [
    "Inquisitor Baron Alzir", "Principe das Bateas", "bulla", "Inquisitor Jangotat",
    "CobrettiFC", "AG.Boeds", "Kvothe The Kingkiller", "gsdieg", "PetitSuit",
      "UserIDHidden", "Maxinoi II de Aviles", "AG.JValentine",
    "MrCafe", "J Seemore", "Sushuki", "Char.Lee", "jasmir7", "Verdike2",
    "Maud Flanders", "darcadrenalin", "T H E D O C T O R", "Huey George", "wingfield",
    "manu9373", "louis7", "Atmoral", "Henry the 8th", "Aussie Vegeta", "Divo The Nejach", "Reljic4", "Skinner The Nejach", "eDino WikiEd"
]

hipervinculos = [
    "https://www.erepublik.com/en/citizen/profile/9666698", "https://www.erepublik.com/en/citizen/profile/2983260",
    "https://www.erepublik.com/en/citizen/profile/2142400", "https://www.erepublik.com/en/citizen/profile/8404920",
    "https://www.erepublik.com/en/citizen/profile/2083825", "https://www.erepublik.com/en/citizen/profile/4101315",
    "https://www.erepublik.com/en/citizen/profile/1871891", "https://www.erepublik.com/en/citizen/profile/4765678",
    "https://www.erepublik.com/en/citizen/profile/7546987",
    "https://www.erepublik.com/en/citizen/profile/3433341", "https://www.erepublik.com/en/citizen/profile/8228007",
    "https://www.erepublik.com/en/citizen/profile/4525521", "https://www.erepublik.com/en/citizen/profile/5760590",
    "https://www.erepublik.com/en/citizen/profile/7983766", "https://www.erepublik.com/en/citizen/profile/5154443",
    "https://www.erepublik.com/en/citizen/profile/9053546", "https://www.erepublik.com/en/citizen/profile/9302575",
    "https://www.erepublik.com/en/citizen/profile/9642603", "https://www.erepublik.com/en/citizen/profile/4039570",
    "https://www.erepublik.com/en/citizen/profile/2919942", "https://www.erepublik.com/en/citizen/profile/3878922",
    "https://www.erepublik.com/es/citizen/profile/1335787", "https://www.erepublik.com/es/citizen/profile/1441969",
    "https://www.erepublik.com/es/citizen/profile/5452766", "https://www.erepublik.com/en/citizen/profile/1629435",
    "https://www.erepublik.com/en/citizen/profile/5080379", "https://www.erepublik.com/es/citizen/profile/2391383",
    "https://www.erepublik.com/en/citizen/profile/1401807", "https://www.erepublik.com/es/citizen/profile/9049098",
    "https://www.erepublik.com/en/citizen/profile/9657670", "https://www.erepublik.com/en/citizen/profile/2461258", 
    "https://www.erepublik.com/en/citizen/profile/1335975"
]

# Aplicar hipervínculos en la columna "name"
if name_col_idx:
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=name_col_idx, max_col=name_col_idx):
        for cell in row:
            if cell.value in nombres:
                index = nombres.index(cell.value)
                cell.hyperlink = hipervinculos[index]
                cell.style = "Hyperlink"

# Guardar cambios
wb.save(nuevo_archivo)

print("✅ Archivo 'datos_modificados.xlsx' generado con éxito.")
