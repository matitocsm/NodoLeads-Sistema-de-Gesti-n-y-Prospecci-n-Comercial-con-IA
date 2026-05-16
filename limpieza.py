import os
import glob
from copy import copy
from datetime import datetime
from openpyxl import load_workbook

# =========================
# CONFIGURACIÓN
# =========================
ruta_carpeta = r"C:\Users\infor\OneDrive\Desktop\Proyecto Claude\Leads\VII Región"
hoja_nombre = "Leads"
archivo_salida = os.path.join(ruta_carpeta, "Nodo_Consultores_Region_del_Maule_Final.xlsx")

# =========================
# BUSCAR ARCHIVOS
# =========================
archivos = glob.glob(os.path.join(ruta_carpeta, "*.xlsx"))
archivos = [a for a in archivos if not os.path.basename(a).startswith("~$")]
archivos = [a for a in archivos if os.path.abspath(a) != os.path.abspath(archivo_salida)]

if not archivos:
    raise FileNotFoundError("No se encontraron archivos Excel en la carpeta.")

print(f"Archivos encontrados: {len(archivos)}")

# =========================
# USAR EL PRIMER ARCHIVO COMO PLANTILLA
# =========================
archivo_plantilla = archivos[0]
wb_template = load_workbook(archivo_plantilla)
ws_template = wb_template[hoja_nombre]

# =========================
# LEER CABECERAS REALES (FILA 2)
# =========================
headers = []
col = 1
while True:
    val = ws_template.cell(row=2, column=col).value
    if val is None:
        break
    headers.append(val)
    col += 1

num_cols = len(headers)

if num_cols == 0:
    raise ValueError("No se encontraron cabeceras en la fila 2.")

# =========================
# UNIR DATOS DESDE FILA 3
# =========================
datos_todos = []
vistos = set()
duplicados = 0

for archivo in archivos:
    try:
        wb = load_workbook(archivo, data_only=True)
        if hoja_nombre not in wb.sheetnames:
            print(f"Saltado (no tiene hoja '{hoja_nombre}'): {os.path.basename(archivo)}")
            continue

        ws = wb[hoja_nombre]

        fila = 3
        while True:
            fila_vals = [ws.cell(row=fila, column=c).value for c in range(1, num_cols + 1)]

            # Si toda la fila está vacía, se asume fin de datos
            if all(v is None for v in fila_vals):
                break

            # Normalizar para detectar duplicados reales
            fila_key = tuple("" if v is None else str(v).strip() for v in fila_vals)

            if fila_key in vistos:
                duplicados += 1
            else:
                vistos.add(fila_key)
                datos_todos.append(fila_vals)

            fila += 1

    except Exception as e:
        print(f"Error procesando {os.path.basename(archivo)}: {e}")

print(f"Filas duplicadas encontradas: {duplicados}")

# =========================
# LIMPIAR PLANTILLA Y DEJAR SOLO FILA 1 Y 2
# =========================
max_row_template = ws_template.max_row
if max_row_template >= 3:
    ws_template.delete_rows(3, max_row_template - 2)

# =========================
# ESCRIBIR DATOS DESDE FILA 3
# =========================
for i, fila_vals in enumerate(datos_todos, start=3):
    for j, valor in enumerate(fila_vals, start=1):
        ws_template.cell(row=i, column=j, value=valor)

# =========================
# ACTUALIZAR TÍTULO EN FILA 1
# =========================
fecha_hoy = datetime.today().strftime("%d/%m/%Y")
titulo = f"Nodo Consultores Región del Maule  |  {fecha_hoy}  |  {len(datos_todos)} registros"

# Escribir en A1
ws_template["A1"] = titulo

# Si la fila 1 estaba combinada, mantener combinación;
# si no, combinar A1 hasta última columna
rangos_combinados = list(ws_template.merged_cells.ranges)
hay_merge_fila1 = False

for rango in rangos_combinados:
    if rango.min_row == 1 and rango.max_row == 1:
        hay_merge_fila1 = True
        break

if not hay_merge_fila1:
    from openpyxl.utils import get_column_letter
    ws_template.merge_cells(f"A1:{get_column_letter(num_cols)}1")

# =========================
# COPIAR ESTILO DE LA FILA 2 A TODA LA FILA 2 (por seguridad)
# =========================
for c in range(1, num_cols + 1):
    origen = ws_template.cell(row=2, column=c)
    destino = ws_template.cell(row=2, column=c)

    if origen.has_style:
        destino._style = copy(origen._style)
    if origen.font:
        destino.font = copy(origen.font)
    if origen.fill:
        destino.fill = copy(origen.fill)
    if origen.border:
        destino.border = copy(origen.border)
    if origen.alignment:
        destino.alignment = copy(origen.alignment)
    if origen.protection:
        destino.protection = copy(origen.protection)
    if origen.number_format:
        destino.number_format = origen.number_format

# =========================
# MANTENER ANCHOS DE COLUMNAS
# =========================
for col_letter, dim in ws_template.column_dimensions.items():
    ws_template.column_dimensions[col_letter].width = dim.width

# Mantener alturas de fila 1 y 2
ws_template.row_dimensions[1].height = ws_template.row_dimensions[1].height
ws_template.row_dimensions[2].height = ws_template.row_dimensions[2].height

# =========================
# GUARDAR RESULTADO
# =========================
wb_template.save(archivo_salida)

print(f"Archivo final generado: {archivo_salida}")
print(f"Total filas únicas guardadas: {len(datos_todos)}")
print(f"Total filas duplicadas eliminadas: {duplicados}")