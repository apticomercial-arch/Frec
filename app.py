import os
import pandas as pd
from flask import Flask, request
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows

# === CONFIGURACIÓN DE RUTAS (Se usarán rutas relativas/temporales en Render) ===
# Render usará /tmp para escribir archivos.
# Nota: La escritura a Google Drive DEBE ser manejada por Apps Script o GDrive API.
# Aquí simulamos la escritura en un entorno local/Render.

# Define las carpetas de salida, asumiendo que el acceso a Drive está resuelto
# por el usuario o usando la API de Google Cloud.
# ADVERTENCIA: Este código ESCRIBIRÁ en /tmp si se ejecuta en Render.
base_path = "/tmp" 
output_folder = f"{base_path}/02_Procesados"
log_folder = f"{base_path}/03_Logs"

# Crea las carpetas si no existen
for p in [output_folder, log_folder]:
    os.makedirs(p, exist_ok=True)

# === Servidor Flask ===
app = Flask(__name__)

# Definición de columnas fuera de la función (constantes)
COL = {
    'R': 17, 'N': 13, 'AB': 27, 'AC': 28, 'AP': 41, 'AQ': 42,
    'AJ': 35, 'Z': 25, 'F': 5, 'REGIONAL': 1, 'INSPECTOR': 14, 
    'RUTA': 13, 'LUN': 28, 'DOM': 34
}

@app.route("/", methods=["POST"])
def process_excel():
    try:
        # Guardar archivo temporal en el entorno de Render/Flask
        file = request.data
        temp_path = "/tmp/temp.xlsx"
        with open(temp_path, "wb") as f:
            f.write(file)

        # Leer sin encabezados
        df = pd.read_excel(temp_path, header=None)

        # Primera fila = encabezados, borrar fila 0 y 1
        df.columns = df.iloc[0]
        df = df.drop(index=[0, 1]).reset_index(drop=True)

        # === LÓGICA DE PROCESAMIENTO (TU CÓDIGO) ===
        df.iloc[:, COL['R']] = df.iloc[:, COL['R']].replace({'N': 'Activo', 'S': 'Inactivo'})
        mask_inactivo = df.iloc[:, COL['R']] == "Inactivo"
        df.loc[mask_inactivo, df.columns[COL['AC']:COL['AQ']+1]] = ""
        AB = df.iloc[:, COL['AB']].astype(str).str.strip().str.upper()
        mask_vitrina = df.iloc[:, COL['Z']].astype(str).str.contains("VITRINA", case=False, na=False)
        mask_congelador = df.iloc[:, COL['Z']].astype(str).str.contains("CONGELADOR", case=False, na=False)
        df = df[~mask_vitrina & ~mask_congelador].reset_index(drop=True)

        # MMKT
        mask_mmkt = df.iloc[:, COL['F']].astype(str).str.startswith("MMKT", na=False)
        for idx in df[mask_mmkt].index:
            for idx_col in range(COL['AC'], COL['AP'] + 1):
                valor = str(df.iloc[idx, idx_col]).strip().upper()
                if valor == "N":
                    df.iloc[idx, idx_col] = ""
                elif valor == "S":
                    df.iloc[idx, idx_col] = 3
            excel_row = idx + 2
            df.iloc[idx, COL['AQ']] = f"=CONTAR(AC{excel_row}:AP{excel_row})"

        # Automáticas
        mask_auto = (AB == "AUTOMÁTICAS") & (~mask_mmkt)
        df.loc[mask_auto, df.columns[COL['AC']:COL['AQ']+1]] = ""

        # N→"" y S→1 en AC–AP para el resto
        for idx_col in range(COL['AC'], COL['AP']+1):
            df.iloc[:, idx_col] = df.iloc[:, idx_col].replace({'N': '', 'S': 1})
        AB = df.iloc[:, COL['AB']].astype(str).str.strip().str.upper()

        # Semanal
        mask_semanal = AB.str.startswith("SEMANAL")
        for idx in df[mask_semanal].index:
            df.iloc[idx, COL['AJ']:COL['AP']+1] = ""
            excel_row = idx + 2
            df.iloc[idx, COL['AQ']] = f"=CONTAR(AC{excel_row}:AP{excel_row})"

        # Bisemanal
        mask_bisem = AB == "BISEMANAL"
        for idx in df[mask_bisem].index:
            excel_row = idx + 2
            df.iloc[idx, COL['AQ']] = f"=CONTAR(AC{excel_row}:AP{excel_row})/2"

        # TABLA DINÁMICA
        cols_finales = df.iloc[:, [COL['REGIONAL'], COL['INSPECTOR'], COL['RUTA']] + list(range(COL['LUN'], COL['DOM']+1))].copy()
        cols_finales.columns = ["REGIONAL", "INSPECTOR", "RUTA", "LUN", "MAR", "MIE", "JUE", "VIE", "SAB", "DOM"]
        for dia in ["LUN", "MAR", "MIE", "JUE", "VIE", "SAB", "DOM"]:
            cols_finales[dia] = cols_finales[dia].apply(lambda x: 1 if pd.notna(x) and str(x).strip() != "" else 0)
        tabla = cols_finales.groupby(["REGIONAL", "INSPECTOR", "RUTA"]).sum().reset_index()

        # Guardar archivo procesado
        nombre_original = request.headers.get("X-Filename", "Archivo.xlsx")
        nombre_base = nombre_original[:-5] if nombre_original.lower().endswith(".xlsx") else nombre_original
        nombre_procesado = nombre_base + " (Procesado).xlsx"
        output_path = f"{output_folder}/{nombre_procesado}"
        df.to_excel(output_path, index=False)

        # Insertar hoja “Resumen”
        wb = load_workbook(output_path)
        ws = wb.create_sheet("Resumen")
        for fila in dataframe_to_rows(tabla, index=False, header=True):
            ws.append(fila)
        wb.save(output_path)

        # LOG y retorno
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_path = f"{log_folder}/log_{timestamp}.txt"
        with open(log_path, "w") as log:
            log.write(f"Procesado con éxito: {output_path}")

        return "✅ Archivo procesado correctamente. Guardado en carpeta de logs y procesados."

    except Exception as e:
        timestamp_err = datetime.now().strftime("%Y%m%d_%H%M%S")
        error_path = f"{log_folder}/error_{timestamp_err}.txt"
        with open(error_path, "w") as log:
            log.write(f"ERROR: {str(e)}")
        
        return f"❌ Error en el procesamiento: {str(e)}", 500

# === INICIO EN PRODUCCIÓN (Render/Gunicorn) ===
# Gunicorn buscará un objeto 'app' en este archivo (app.py) para correrlo.
# Este bloque no se ejecutará en Render, pero es buena práctica mantenerlo.
if __name__ == '__main__':
    import os
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
