#!/usr/bin/env python3
# ↑ Esta línea indica al sistema que debe ejecutar el script con Python 3.
#   Es útil en sistemas Linux/Mac, pero en Windows no es obligatoria.

import argparse               # Módulo para manejar argumentos desde la terminal (CLI).
import pandas as pd            # type: ignore # Librería para análisis y manejo de datos (Excel, CSV, etc.).
import matplotlib.pyplot as plt # type: ignore # Librería para crear gráficos.
from pathlib import Path        # Módulo que facilita trabajar con rutas de archivos.

# ===============================================================
# 🔹 FUNCIÓN PRINCIPAL: generar_reporte
# ===============================================================
def generar_reporte(path_input: Path, path_output: Path):
    """
    Función que lee un archivo Excel con columnas:
    Fecha, Cliente, Monto, Ciudad
    y genera un nuevo Excel con:
      - Ventas por ciudad
      - Ventas por día
      - Top 10 clientes
    Además, crea un gráfico PNG de ventas por ciudad.
    """

    # 1️⃣ Leer los datos del archivo Excel de entrada
    df = pd.read_excel(path_input)

    # 2️⃣ Si existe la columna "Fecha", convertirla al tipo datetime (fecha real)
    if "Fecha" in df.columns:
        df["Fecha"] = pd.to_datetime(df["Fecha"])

    # 3️⃣ Validar que existan todas las columnas requeridas
    required_cols = {"Fecha", "Cliente", "Monto", "Ciudad"}   # conjunto de columnas que deben existir
    missing = required_cols - set(df.columns)                 # diferencia entre las esperadas y las reales
    if missing:                                               # si falta alguna, se lanza un error
        raise ValueError(f"Faltan columnas requeridas: {missing}")

    # ===============================================================
    # 🔹 BLOQUE 1: Ventas por ciudad
    # ===============================================================
    ventas_ciudad = (
        df.groupby("Ciudad", as_index=False)["Monto"]  # agrupa por ciudad y suma la columna Monto
        .sum()
        .sort_values("Monto", ascending=False)         # ordena de mayor a menor según monto
    )

    # ===============================================================
    # 🔹 BLOQUE 2: Ventas por día
    # ===============================================================

    # Crear una nueva columna 'Dia' extrayendo solo la fecha (sin hora)
    df["Dia"] = df["Fecha"].dt.date

    # Agrupar por día y sumar los montos
    ventas_dia = (
        df.groupby("Dia", as_index=False)["Monto"]
        .sum()
        .sort_values("Dia")                            # ordenar cronológicamente
    )

    # ===============================================================
    # 🔹 BLOQUE 3: Top 10 clientes
    # ===============================================================
    top_clientes = (
        df.groupby("Cliente", as_index=False)["Monto"]  # agrupar por cliente
        .sum()
        .sort_values("Monto", ascending=False)          # ordenar por monto de mayor a menor
        .head(10)                                       # tomar los 10 primeros
    )

    # ===============================================================
    # 🔹 BLOQUE 4: Exportar resultados a Excel
    # ===============================================================
    with pd.ExcelWriter(path_output, engine="openpyxl") as writer:
        # Guardar cada DataFrame en una hoja diferente
        df.to_excel(writer, sheet_name="Datos_Originales", index=False)
        ventas_ciudad.to_excel(writer, sheet_name="Ventas_por_Ciudad", index=False)
        ventas_dia.to_excel(writer, sheet_name="Ventas_por_Dia", index=False)
        top_clientes.to_excel(writer, sheet_name="Top_10_Clientes", index=False)

    # ===============================================================
    # 🔹 BLOQUE 5: Crear gráfico de barras (Ventas por ciudad)
    # ===============================================================
    plt.figure(figsize=(8, 5))                              # tamaño del gráfico
    plt.bar(ventas_ciudad["Ciudad"], ventas_ciudad["Monto"]) # gráfico de barras
    plt.title("Ventas por ciudad")                           # título
    plt.xlabel("Ciudad")                                     # etiqueta eje X
    plt.ylabel("Monto")                                      # etiqueta eje Y
    plt.xticks(rotation=30, ha="right")                      # rotar nombres de ciudades para mejor lectura

    # Definir el nombre del archivo del gráfico (mismo nombre base que el Excel)
    plot_path = Path(path_output).with_name("ventas_por_ciudad.png")

    plt.tight_layout()             # ajustar márgenes automáticamente
    plt.savefig(plot_path, dpi=150) # guardar el gráfico como imagen PNG
    plt.close()                     # cerrar la figura para liberar memoria

    # Retornar las rutas de los archivos generados (Excel y PNG)
    return str(path_output), str(plot_path)

# ===============================================================
# 🔹 FUNCIÓN main(): Maneja los argumentos desde la terminal
# ===============================================================
def main():
    # Crear un analizador de argumentos para ejecutar desde consola
    parser = argparse.ArgumentParser(description="Generar reporte de ventas desde Excel.")

    # Definir los parámetros esperados: archivo de entrada y salida
    parser.add_argument("--input", required=True)             # archivo Excel de entrada (obligatorio)
    parser.add_argument("--output", default="reporte_ventas.xlsx")  # nombre del Excel de salida (opcional)

    # Parsear (leer) los argumentos ingresados por el usuario
    args = parser.parse_args()

    # Llamar la función principal con los archivos especificados
    out_excel, out_png = generar_reporte(Path(args.input), Path(args.output))

    # Mostrar mensaje final con las rutas de salida
    print("✅ Reporte generado:")
    print("Excel:", out_excel)
    print("PNG  :", out_png)

# ===============================================================
# 🔹 EJECUCIÓN DEL SCRIPT
# ===============================================================
if __name__ == "__main__":
    # Esta condición se cumple cuando el archivo se ejecuta directamente
    # (y no cuando se importa desde otro módulo)
    main()
