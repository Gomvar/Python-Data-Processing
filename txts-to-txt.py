
import os
import tkinter as tk
from tkinter import filedialog, messagebox


def procesar_archivos(archivos_entrada, archivo_salida):
    total_lineas = 0

    # Evitar que el archivo de salida sea también uno de entrada
    salida = os.path.normcase(os.path.abspath(archivo_salida))
    entradas = [
        os.path.normcase(os.path.abspath(archivo))
        for archivo in archivos_entrada
    ]

    if salida in entradas:
        messagebox.showerror(
            "Error",
            "El archivo de salida no puede ser uno de los archivos de entrada."
        )
        return

    try:
        with open(archivo_salida, "a", encoding="utf-8") as f_out:
            for archivo in archivos_entrada:
                with open(archivo, "r", encoding="utf-8") as f_in:
                    for linea in f_in:
                        linea = linea.strip()

                        if not linea:
                            continue

                        partes = linea.split()

                        if partes[0].isdigit():
                            f_out.write("|".join(partes) + "\n")
                            total_lineas += 1

        messagebox.showinfo(
            "Proceso terminado",
            f"Proceso completado.\nLíneas añadidas: {total_lineas}"
        )

    except (OSError, UnicodeError) as e:
        messagebox.showerror("Error", str(e))


def main():
    root = tk.Tk()
    root.withdraw()

    try:
        # Seleccionar múltiples archivos de entrada
        archivos_entrada = filedialog.askopenfilenames(
            title="Selecciona uno o más archivos de entrada",
            filetypes=[("Archivos de texto", "*.txt")],
            parent=root
        )

        if not archivos_entrada:
            return

        # Seleccionar archivo de salida
        archivo_salida = filedialog.askopenfilename(
            title="Selecciona el archivo de salida (se añadirá al final)",
            filetypes=[("Archivos de texto", "*.txt")],
            parent=root
        )

        if not archivo_salida:
            archivo_salida = filedialog.asksaveasfilename(
                title="Crear nuevo archivo de salida",
                defaultextension=".txt",
                filetypes=[("Archivos de texto", "*.txt")],
                parent=root
            )

        if not archivo_salida:
            return

        procesar_archivos(archivos_entrada, archivo_salida)

    finally:
        root.destroy()


if __name__ == "__main__":
    main()
