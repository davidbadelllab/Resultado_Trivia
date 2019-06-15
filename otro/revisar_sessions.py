import pandas as pd
import os

# Obtener el archivo más reciente de la carpeta data
directorio_data = "data"
archivos_data = [f for f in os.listdir(directorio_data) if f.endswith('.xlsx') and not f.startswith('~$')]
if not archivos_data:
    print("Error: No se encontraron archivos Excel en la carpeta 'data'")
    exit(1)
archivo = os.path.join(directorio_data, archivos_data[-1])

print(f"Analizando archivo: {archivo}")

try:
    # Leer todas las hojas para ver su estructura
    excel_file = pd.ExcelFile(archivo)
    print(f"\nHojas disponibles: {excel_file.sheet_names}")
    
    # Leer la hoja Sessions
    if 'Sessions' in excel_file.sheet_names:
        df_sessions = pd.read_excel(archivo, sheet_name='Sessions')
        print(f"\n=== ESTRUCTURA DE LA HOJA SESSIONS ===")
        print(f"Dimensiones: {df_sessions.shape}")
        print(f"Columnas: {list(df_sessions.columns)}")
        print(f"\nPrimeras 5 filas:")
        print(df_sessions.head())
        
        # Buscar columnas que contengan información de respuestas
        print(f"\n=== ANÁLISIS DE COLUMNAS ===")
        for i, col in enumerate(df_sessions.columns):
            print(f"Columna {i} ({chr(65+i)}): {col}")
            if i < len(df_sessions.columns):
                sample_values = df_sessions[col].dropna().unique()[:5]
                print(f"  Valores ejemplo: {sample_values}")
        
        # Verificar si hay columna M (índice 12)
        if len(df_sessions.columns) > 12:
            col_m = df_sessions.columns[12]
            print(f"\n=== COLUMNA M (índice 12): {col_m} ===")
            print(f"Valores únicos: {df_sessions[col_m].unique()}")
            print(f"Conteo de valores:")
            print(df_sessions[col_m].value_counts())
    
    # También revisar Questions si existe
    if 'Questions' in excel_file.sheet_names:
        df_questions = pd.read_excel(archivo, sheet_name='Questions')
        print(f"\n=== ESTRUCTURA DE LA HOJA QUESTIONS ===")
        print(f"Dimensiones: {df_questions.shape}")
        print(f"Columnas: {list(df_questions.columns)}")
        print(f"\nPrimeras 5 filas:")
        print(df_questions.head())
        
        # Buscar columnas de respuestas correctas/incorrectas
        for col in df_questions.columns:
            if 'correct' in col.lower() or 'answer' in col.lower():
                print(f"\nColumna relacionada con respuestas: {col}")
                print(f"Valores únicos: {df_questions[col].unique()}")
    
except Exception as e:
    print(f"Error al leer el archivo: {e}") 