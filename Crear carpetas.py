import pandas as pd
import os
import re

excel_path = "materias.xlsx"

base_folder = "Materias"

os.makedirs(base_folder, exist_ok=True)

df = pd.read_excel(excel_path)

def limpiar_nombre(nombre):
    return re.sub(r'[\\/:*?"<>|]', '', str(nombre)).strip()

for materia in df['Materia']:
    nombre_carpeta = limpiar_nombre(materia)
    ruta = os.path.join(base_folder, nombre_carpeta)
    os.makedirs(ruta, exist_ok=True)

print("Carpetas creadas correctamente.")