
import os
import tkinter as tk
from tkinter import filedialog, messagebox
import csv
import zipfile
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


def normalizar_clave(valor):
    if valor is None:
        return None

    return str(valor).strip().lstrip("'")


def buscar_fila_libre(ws):
    fila = 2

    while True:
        if ws.cell(row=fila, column=10).value in (None, ""):
            return fila

        fila += 1


def seleccionar_archivo(titulo, tipos, root):
    return filedialog.askopenfilename(
        title=titulo,
        filetypes=tipos,
        parent=root
    )


def procesar_archivos(ruta_csv, ruta_excel, ruta_excel_salida):
    # Evitar seleccionar el mismo archivo como entrada y salida
    rutas = [
        os.path.normcase(os.path.abspath(ruta))
        for ruta in (ruta_csv, ruta_excel, ruta_excel_salida)
    ]

    if len(set(rutas)) != len(rutas):
        messagebox.showerror(
            "Error",
            "Los archivos de entrada y salida deben ser diferentes."
        )
        return

    wb_destino = None
    wb = None

    try:
        # Leer datos del CSV
        datos_csv = []

        with open(ruta_csv, newline="", encoding="utf-8") as archivo:
            reader = csv.reader(archivo)

            for numero_linea, fila in enumerate(reader):
                if numero_linea == 0:
                    continue  # Saltar encabezado

                if not fila:
                    continue

                if len(fila) < 10:
                    raise ValueError(
                        f"El CSV contiene una fila con menos de 10 "
                        f"columnas (línea {numero_linea + 1})."
                    )

                datos_csv.append(fila)

        # Leer datos del Excel origen
        wb = load_workbook(ruta_excel, data_only=True)
        ws = wb.active

        if ws.max_column < 14:
            raise ValueError(
                "El Excel origen debe contener al menos 14 columnas."
            )

        datos_excel = {}

        fila = 2
        filas_vacias_consecutivas = 0

        while True:
            clave = ws.cell(row=fila, column=1).value

            if clave is None:
                filas_vacias_consecutivas += 1

                if filas_vacias_consecutivas == 2:
                    break

            else:
                filas_vacias_consecutivas = 0

                fila_datos = [
                    ws.cell(row=fila, column=col).value
                    for col in range(1, ws.max_column + 1)
                ]

                clave_normalizada = normalizar_clave(clave)

                if clave_normalizada not in datos_excel:
                    datos_excel[clave_normalizada] = []

                datos_excel[clave_normalizada].append(fila_datos)

            fila += 1

        # Combinar registros mediante sus claves
        datos_combinados = []
        contador_usos = {}

        for fila_csv in datos_csv:
            clave_csv = normalizar_clave(fila_csv[9])

            if clave_csv in datos_excel:
                if clave_csv not in contador_usos:
                    contador_usos[clave_csv] = 0

                indice = contador_usos[clave_csv]

                if indice < len(datos_excel[clave_csv]):
                    fila_excel = datos_excel[clave_csv][indice]
                    contador_usos[clave_csv] += 1

                    primeros_9_csv = fila_csv[:9]
                    fila_combinada = primeros_9_csv + fila_excel

                    datos_combinados.append(fila_combinada)

        # Abrir Excel destino
        wb_destino = load_workbook(ruta_excel_salida)
        ws_destino = wb_destino.active

        fila_actual = buscar_fila_libre(ws_destino)

        # Escribir registros combinados
        for fila in datos_combinados:

            # Datos 1 a 10 → columnas A a J
            for i in range(10):
                ws_destino.cell(
                    row=fila_actual,
                    column=1 + i,
                    value=fila[i]
                )

            # Dato 11 → P
            ws_destino.cell(
                row=fila_actual,
                column=16,
                value=fila[10]
            )

            # Dato 12 → K
            ws_destino.cell(
                row=fila_actual,
                column=11,
                value=fila[11]
            )

            # Dato 13 → L
            ws_destino.cell(
                row=fila_actual,
                column=12,
                value=fila[12]
            )

            # Dato 14 → Q
            ws_destino.cell(
                row=fila_actual,
                column=17,
                value=fila[13]
            )

            fila_actual += 1

        # Guardar cambios
        wb_destino.save(ruta_excel_salida)

        messagebox.showinfo(
            "Proceso terminado",
            f"Datos escritos correctamente en:\n{ruta_excel_salida}\n\n"
            f"Registros combinados: {len(datos_combinados)}\n"
            f"Hoja usada: {ws_destino.title}"
        )

    except (
        OSError,
        UnicodeError,
        ValueError,
        csv.Error,
        zipfile.BadZipFile,
        InvalidFileException
    ) as e:
        messagebox.showerror("Error", str(e))

    finally:
        if wb is not None:
            wb.close()

        if wb_destino is not None:
            wb_destino.close()


def main():
    root = tk.Tk()
    root.withdraw()

    try:
        # Seleccionar archivos
        ruta_csv = seleccionar_archivo(
            "Selecciona el archivo CSV",
            [("Archivos CSV", "*.csv")],
            root
        )

        ruta_excel = seleccionar_archivo(
            "Selecciona el Excel ORIGEN",
            [("Excel", "*.xlsx")],
            root
        )

        ruta_excel_salida = seleccionar_archivo(
            "Selecciona el Excel DESTINO",
            [("Excel", "*.xlsx")],
            root
        )

        if not ruta_csv or not ruta_excel or not ruta_excel_salida:
            print("Proceso cancelado por el usuario.")
            return

        procesar_archivos(
            ruta_csv,
            ruta_excel,
            ruta_excel_salida
        )

    finally:
        root.destroy()


if __name__ == "__main__":
    main()
