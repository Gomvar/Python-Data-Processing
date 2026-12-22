
from tkinter import Tk, filedialog, messagebox
from openpyxl import load_workbook
from openpyxl.styles import Font


def seleccionar_archivo(titulo, tipos):
    return filedialog.askopenfilename(
        title=titulo,
        filetypes=tipos
    )


def main():
    root = Tk()
    root.withdraw()

    # Seleccionar archivos
    ruta_txt = seleccionar_archivo(
        "Selecciona el archivo TXT",
        [("Archivos de texto", "*.txt")]
    )

    ruta_excel = seleccionar_archivo(
        "Selecciona el Excel ORIGEN",
        [("Excel", "*.xlsx")]
    )

    ruta_excel_salida = seleccionar_archivo(
        "Selecciona el Excel DESTINO",
        [("Excel", "*.xlsx")]
    )

    if not ruta_txt or not ruta_excel or not ruta_excel_salida:
        print("Proceso cancelado por el usuario.")
        return

    # Leer y filtrar datos del TXT
    datos_txt_filtrados = []

    with open(ruta_txt, "r", encoding="utf-8") as archivo:
        for numero_linea, linea in enumerate(archivo):

            # Ignorar la primera línea
            if numero_linea == 0:
                continue

            linea = linea.strip()
            if not linea:
                continue

            columnas = linea.split("|")

            # Si el primer dato es "T", detener todo
            if columnas[0] == "T":
                print("Se encontró 'T'. Proceso detenido.")
                break

            # Tomar solo los primeros 16 datos
            primeros_16 = columnas[:16]
            datos_txt_filtrados.append(primeros_16)

    # Leer y filtrar datos del Excel origen
    wb = load_workbook(ruta_excel, data_only=True)
    ws = wb.active

    datos_excel_filtrados = []

    fila = 2
    filas_vacias_consecutivas = 0

    while True:
        valor_columna_a = ws.cell(row=fila, column=1).value

        if valor_columna_a is None:
            filas_vacias_consecutivas += 1

            if filas_vacias_consecutivas == 2:
                print(
                    "Se encontraron dos filas consecutivas "
                    "con columna A vacía. Fin del proceso."
                )
                break
        else:
            filas_vacias_consecutivas = 0

            # Tomar los primeros 5 datos (A a E)
            fila_datos = [
                ws.cell(row=fila, column=col).value
                for col in range(1, 6)
            ]

            datos_excel_filtrados.append(fila_datos)

        fila += 1

    # Comprobar que ambos archivos tengan la misma cantidad de filas
    filas_txt = len(datos_txt_filtrados)
    filas_excel = len(datos_excel_filtrados)

    if filas_txt != filas_excel:
        messagebox.showerror(
            "Archivos no compatibles",
            f"La cantidad de filas no coincide:\n\n"
            f"TXT: {filas_txt} filas\n"
            f"Excel: {filas_excel} filas\n\n"
            "El proceso se cancelará."
        )
        return

    # Combinar información de ambos archivos
    datos_combinados = []

    for i in range(filas_txt):
        fila_completa = (
            datos_txt_filtrados[i] + datos_excel_filtrados[i]
        )
        datos_combinados.append(fila_completa)

    # Abrir Excel destino
    wb_destino = load_workbook(ruta_excel_salida)
    ws_destino = wb_destino.active

    fila_actual = 6

    columnas_excel = {
        16: 18,  # Dato 1 Excel → R
        17: 20,  # Dato 2 Excel → T
        18: 19,  # Dato 3 Excel → S
        19: 21,  # Dato 4 Excel → U
        20: 24   # Dato 5 Excel → X
    }

    # Escribir información combinada
    for fila in datos_combinados:

        while ws_destino.cell(row=fila_actual, column=2).value is not None:
            fila_actual += 1

        # Escribir TXT (B a Q)
        for i in range(16):
            valor = fila[i]

            # Columna O → convertir a número
            if 2 + i == 15 and valor is not None:
                try:
                    valor = float(valor)
                except (ValueError, TypeError):
                    valor = 0

            celda = ws_destino.cell(
                row=fila_actual,
                column=2 + i,
                value=valor
            )

            # Aplicar formato monetario a la columna O
            if 2 + i == 15:
                celda.number_format = '"$"#,##0.00_);("$"#,##0.00)'

        # Escribir datos del Excel en columnas específicas
        for indice, col_destino in columnas_excel.items():
            ws_destino.cell(
                row=fila_actual,
                column=col_destino,
                value=fila[indice]
            )

        fila_actual += 1

    # Calcular suma de la columna O
    fila_suma = fila_actual

    celda_suma = ws_destino.cell(
        row=fila_suma,
        column=15,
        value=f"=SUM(O6:O{fila_suma - 1})"
    )

    celda_suma.number_format = '"$"#,##0.00_);("$"#,##0.00)'
    celda_suma.font = Font(bold=True)

    # Guardar cambios
    wb_destino.save(ruta_excel_salida)

    messagebox.showinfo(
        "Proceso terminado",
        f"Datos escritos correctamente en:\n{ruta_excel_salida}\n\n"
        f"Hoja usada: {ws_destino.title}"
    )


if __name__ == "__main__":
    main()
