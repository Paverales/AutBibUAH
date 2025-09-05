import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox
import pandas as pd

def seleccionar_archivo():
    archivo = filedialog.askopenfilename(
        title="Seleccione un archivo Excel",
        filetypes=[("Archivos Excel", "*.xlsx *.xls")]
    )
    if archivo:
        entry_archivo.delete(0, tk.END)
        entry_archivo.insert(0, archivo)

def procesar_archivo():
    archivo = entry_archivo.get()
    if not archivo:
        label_estado.config(text="⚠️ Seleccione un archivo primero")
        return

    try:
        # Leer todas las hojas para que el usuario elija
        xls = pd.ExcelFile(archivo)
        hojas = xls.sheet_names
        hoja_seleccionada = simpledialog.askstring(
            "Seleccionar hoja",
            f"El archivo tiene las siguientes hojas:\n{', '.join(hojas)}\nIngrese el nombre de la hoja a procesar:"
        )
        if hoja_seleccionada not in hojas:
            label_estado.config(text="❌ Hoja no válida")
            return

        df = pd.read_excel(archivo, sheet_name=hoja_seleccionada)
        print("Columnas encontradas:", df.columns)

        # Intentar detectar automáticamente la columna ISSN
        posibles_issn = [col for col in df.columns if 'ISSN' in col.upper()]
        if not posibles_issn:
            # Si no encuentra, pregunta a Bea
            seleccion_col = simpledialog.askstring(
                "Columna ISSN",
                f"No se encontró columna 'ISSN'. Columnas disponibles:\n{', '.join(df.columns)}\nIngrese la columna a usar para limpiar duplicados:"
            )
            if seleccion_col not in df.columns:
                label_estado.config(text="❌ Columna no válida")
                return
            columna_duplicados = seleccion_col
        else:
            columna_duplicados = posibles_issn[0]  # toma la primera coincidencia

        # Limpieza básica
        df[columna_duplicados] = df[columna_duplicados].astype(str).str.strip()

        # Eliminar duplicados
        df_sin_duplicados = df.drop_duplicates(subset=columna_duplicados, keep='first')

        # Guardar resultado
        salida = "resultado.xlsx"
        df_sin_duplicados.to_excel(salida, index=False)
        label_estado.config(text=f"✅ Archivo procesado con éxito.\nGuardado en: {salida}")

    except Exception as e:
        label_estado.config(text=f"⚠️ Error: {e}")

# Interfaz gráfica
root = tk.Tk()
root.title("Eliminador de duplicados LimpiaBEA")

label_archivo = tk.Label(root, text="Archivo Excel:")
label_archivo.grid(row=0, column=0, padx=5, pady=5)

entry_archivo = tk.Entry(root, width=50)
entry_archivo.grid(row=0, column=1, padx=5, pady=5)

boton_seleccionar = tk.Button(root, text="Aquí seleciona el archivo BEA", command=seleccionar_archivo)
boton_seleccionar.grid(row=0, column=2, padx=5, pady=5)

boton_procesar = tk.Button(root, text="Procesar archivo", command=procesar_archivo)
boton_procesar.grid(row=1, column=1, padx=5, pady=5)

label_estado = tk.Label(root, text="")
label_estado.grid(row=2, column=1, padx=5, pady=5)

root.mainloop()
