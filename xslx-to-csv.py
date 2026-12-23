
import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl
import csv
import os
import zipfile
from datetime import datetime


def es_numero(valor):
    try:
        float(valor)
        return True
    except (TypeError, ValueError):
        return False


def procesar_excels(excel_paths, csv_path):
    filas_totales = 0

    # Evitar que el CSV de salida sea también un archivo de entrada
    salida = os.path.normcase(os.path.abspath(csv_path))
    entradas = [
        os.path.normcase(os.path.abspath(archivo))
        for archivo in excel_paths
    ]

    if salida in entradas:
        messagebox.showerror(
            "Error",
            "El archivo de salida no puede ser uno de los archivos de entrada."
        )
        return

    try:
        with open(csv_path, "a", newline="", encoding="utf-8") as f_csv:
            writer = csv.writer(f_csv)

            for excel_path in excel_paths:
                wb = openpyxl.load_workbook(
                    excel_path,
                    data_only=True
                )

                try:
                    ws = wb.active

                    for row in ws.iter_rows(values_only=True):
                        if not row or row[0] is None:
                            continue

                        # La columna A debe contener un número
                        if es_numero(row[0]):
                            fila_salida = []

                            for i, valor in enumerate(row):
                                if i == 1:
                                    if isinstance(valor, datetime):
                                        fila_salida.append(
                                            valor.strftime("%d/%m/%Y")
                                        )
                                        fila_salida.append(
                                            valor.strftime("%H:%M")
                                        )

                                    elif isinstance(valor, str) and " " in valor:
                                        fecha, hora = valor.split(" ", 1)
                                        fila_salida.extend([fecha, hora])

                                    else:
                                        fila_salida.append(valor)
                                else:
                                    fila_salida.append(valor)

                            writer.writerow(fila_salida)
                            filas_totales += 1

                finally:
                    wb.close()

        messagebox.showinfo(
            "Proceso completado",
            f"Archivos procesados: {len(excel_paths)}\n"
            f"Filas añadidas al CSV: {filas_totales}"
        )

    except (
        OSError,
        ValueError,
        csv.Error,
        zipfile.BadZipFile,
        openpyxl.utils.exceptions.InvalidFileException
    ) as e:
        messagebox.showerror("Error", str(e))


def main():
    root = tk.Tk()
    root.withdraw()

    try:
        # Seleccionar múltiples archivos Excel
        excel_paths = filedialog.askopenfilenames(
            title="Selecciona uno o más archivos Excel",
            filetypes=[("Archivos Excel", "*.xlsx")],
            parent=root
        )

        if not excel_paths:
            return

        # Seleccionar archivo CSV de salida
        csv_path = filedialog.askopenfilename(
            title="Selecciona el archivo CSV de salida (cancelar para crear nuevo)",
            filetypes=[("Archivos CSV", "*.csv")],
            parent=root
        )

        if not csv_path:
            csv_path = filedialog.asksaveasfilename(
                title="Crear nuevo archivo CSV",
                defaultextension=".csv",
                filetypes=[("Archivos CSV", "*.csv")],
                parent=root
            )

        if not csv_path:
            return

        procesar_excels(excel_paths, csv_path)

    finally:
        root.destroy()


if __name__ == "__main__":
    main()
