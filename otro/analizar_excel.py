import pandas as pd

# Leer el archivo Excel
archivo = "Teenpo Stats 2025-06-13 thru 2025-06-13 (generated 2025-06-16 10-24-06).xlsx"

# Leer todas las hojas
hojas = pd.read_excel(archivo, sheet_name=None)

# Mostrar información de cada hoja
for nombre_hoja, df in hojas.items():
    print(f"\n=== Hoja: {nombre_hoja} ===")
    print(f"Dimensiones: {df.shape}")
    print("\nPrimeras 5 filas:")
    print(df.head())
    print("\nInformación de columnas:")
    print(df.info())
    print("\nEstadísticas descriptivas:")
    print(df.describe()) 