import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Color, Border, Side
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter
from datetime import datetime
import os
import re

# Función para encontrar claves que contengan palabras específicas
def find_key_containing(dictionary, *words):
    for key in dictionary.keys():
        if all(word.lower() in key.lower() for word in words):
            return key
    return None

# Obtener el archivo más reciente de la carpeta data
directorio_data = "data"
archivos_data = [f for f in os.listdir(directorio_data) if f.endswith('.xlsx')]
if not archivos_data:
    print("Error: No se encontraron archivos Excel en la carpeta 'data'")
    exit(1)
archivo = os.path.join(directorio_data, archivos_data[-1])  # Toma el último archivo

# Extraer nombre y fecha del archivo
nombre_archivo = os.path.basename(archivo)
match_fecha = re.search(r'(\d{4}-\d{2}-\d{2})', nombre_archivo)
fecha_archivo = match_fecha.group(1) if match_fecha else "Sin fecha"

try:
    df_overview = pd.read_excel(archivo, sheet_name='Overview')
    df_sessions = pd.read_excel(archivo, sheet_name='Sessions')
    df_questions = pd.read_excel(archivo, sheet_name='Questions')
    
    print(f"Datos cargados correctamente:")
    print(f"- Overview: {df_overview.shape}")
    print(f"- Sessions: {df_sessions.shape}")
    print(f"- Questions: {df_questions.shape}")
except FileNotFoundError:
    print(f"Error: No se encontró el archivo {archivo}")
    print("Por favor, asegúrate de que el archivo esté en la carpeta 'data'.")
    exit(1)

# Crear directorio para resultados si no existe
os.makedirs("resultados", exist_ok=True)

# Obtener el nombre base del archivo de origen sin extensión
nombre_base = os.path.splitext(nombre_archivo)[0]

# Crear un nuevo archivo Excel para el dashboard
nombre_archivo_salida = os.path.join("resultados", f"Dashboard_{nombre_base}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
writer = pd.ExcelWriter(nombre_archivo_salida, engine='openpyxl')

# ===== HOJA: DATOS (se moverá al final) =====
df_analisis = df_overview.copy()

# Se calcula la precisión ('Porcentaje Precisión') como el promedio de las columnas J (índice 9), K (índice 10) y L (índice 11).
# Se asume que estas columnas contienen valores en formato de porcentaje (ej: 85.5).
df_analisis['Porcentaje Precisión'] = df_analisis.iloc[:, [9, 10, 11]].mean(axis=1).round(2)

# Se recalcula la columna 'Accuracy' como decimal para que los cálculos posteriores funcionen.
df_analisis['Accuracy'] = df_analisis['Porcentaje Precisión'] / 100

df_analisis['Respuestas Correctas'] = (df_analisis['Total Questions'] * df_analisis['Accuracy']).round(0)
df_analisis['Respuestas Incorrectas'] = df_analisis['Total Questions'] - df_analisis['Respuestas Correctas']

# Rellenar posibles NaNs con 0 para evitar errores en la conversión a entero
df_analisis['Porcentaje Precisión'].fillna(0, inplace=True)
df_analisis['Respuestas Correctas'].fillna(0, inplace=True)
df_analisis['Respuestas Incorrectas'].fillna(0, inplace=True)

df_analisis['Estado'] = df_analisis['Porcentaje Precisión'].apply(lambda x: 'APROBADO' if x >= 80 else 'REPROBADO')
ultima_sesion = df_sessions.sort_values('Date').groupby('Player').last()
df_analisis = df_analisis.merge(
    ultima_sesion[['Duration (s)']],
    left_on='Player',
    right_index=True,
    how='left'
)
df_analisis.rename(columns={'Duration (s)': 'Tiempo Última Sesión (s)'}, inplace=True)
df_analisis.to_excel(writer, sheet_name='Datos', index=False)

# ===== HOJA: DASHBOARD =====
wb = writer.book
ws_dash = wb.create_sheet('Dashboard', 0)
ws_dash.sheet_properties.tabColor = "1072BA"

# Ocultar líneas de cuadrícula
ws_dash.sheet_view.showGridLines = False

# Colores y estilos profesionales
color_principal = "1072BA"  # Azul corporativo
color_secundario = "E8F4FD"  # Azul claro
color_exito = "28A745"  # Verde
color_alerta = "DC3545"  # Rojo
color_info = "17A2B8"  # Azul info
color_fondo = "F8F9FA"  # Gris muy claro

# Fondo general del dashboard
for row in range(1, 50):
    for col in range(1, 20):
        cell = ws_dash.cell(row=row, column=col)
        cell.fill = PatternFill(start_color=color_fondo, end_color=color_fondo, fill_type='solid')

# Título del dashboard con estilo mejorado
ws_dash['A1'] = '📊 DASHBOARD DE TRIVIAS'
ws_dash['A1'].font = Font(size=18, bold=True, color="FFFFFF")
ws_dash['A1'].fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
ws_dash['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws_dash.merge_cells('A1:H1')
ws_dash.row_dimensions[1].height = 30

# Información del archivo con iconos
ws_dash['A2'] = f"📁 Archivo: {nombre_archivo}"
ws_dash['A3'] = f"📅 Fecha: {fecha_archivo}"
for cell_ref in ['A2', 'A3']:
    ws_dash[cell_ref].font = Font(italic=True, size=10, color="666666")
    ws_dash[cell_ref].fill = PatternFill(start_color=color_secundario, end_color=color_secundario, fill_type='solid')

# KPIs principales con iconos y colores
total_participantes = len(df_analisis)
aprobados = len(df_analisis[df_analisis['Estado'] == 'APROBADO'])
reprobados = len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])
porc_certificacion = (aprobados / total_participantes * 100) if total_participantes > 0 else 0
respuestas_correctas = int(df_analisis['Respuestas Correctas'].sum())
respuestas_incorrectas = int(df_analisis['Respuestas Incorrectas'].sum())

kpis = [
    ('👥 Total Participantes', total_participantes, color_info),
    ('✅ Aprobados', aprobados, color_exito),
    ('❌ Reprobados', reprobados, color_alerta),
    ('🎯 % Certificación', f"{porc_certificacion:.1f}%", color_principal),
    ('✔️ Resp. Correctas', respuestas_correctas, color_exito),
    ('❌ Resp. Incorrectas', respuestas_incorrectas, color_alerta),
    ('📈 Precisión Promedio', f"{df_analisis['Porcentaje Precisión'].mean():.1f}%", color_principal)
]

# Crear tarjetas de KPIs con estilo
border_style = Border(
    left=Side(border_style="thin", color="CCCCCC"),
    right=Side(border_style="thin", color="CCCCCC"),
    top=Side(border_style="thin", color="CCCCCC"),
    bottom=Side(border_style="thin", color="CCCCCC")
)

for i, (kpi, valor, color) in enumerate(kpis):
    # Título del KPI
    cell_titulo = ws_dash.cell(row=5, column=i*2+1)
    cell_titulo.value = kpi
    cell_titulo.font = Font(bold=True, size=10, color="FFFFFF")
    cell_titulo.fill = PatternFill(start_color=color, end_color=color, fill_type='solid')
    cell_titulo.alignment = Alignment(horizontal='center', vertical='center')
    cell_titulo.border = border_style
    
    # Valor del KPI
    cell_valor = ws_dash.cell(row=6, column=i*2+1)
    cell_valor.value = valor
    cell_valor.font = Font(size=14, bold=True, color=color)
    cell_valor.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
    cell_valor.alignment = Alignment(horizontal='center', vertical='center')
    cell_valor.border = border_style
    
    # Ajustar altura de filas
    ws_dash.row_dimensions[5].height = 25
    ws_dash.row_dimensions[6].height = 30

# Copiar datos clave a columnas AA:AG (ocultables)
start_col = 27  # Columna AA
ws_dash.cell(row=8, column=start_col, value="Participante")
ws_dash.cell(row=8, column=start_col+1, value="Precisión (%)")
ws_dash.cell(row=8, column=start_col+2, value="Estado")

# Usar directamente los valores del DataFrame
for idx, (_, row) in enumerate(df_analisis.iterrows(), 9):
    ws_dash.cell(row=idx, column=start_col, value=row['Player'])
    ws_dash.cell(row=idx, column=start_col+1, value=row['Porcentaje Precisión'])
    ws_dash.cell(row=idx, column=start_col+2, value=row['Estado'])

# Gráfico de barras: Precisión por Participante con tamaño corregido
bar_chart = BarChart()
bar_chart.title = "📊 Precisión por Participante"
bar_chart.y_axis.title = "Precisión (%)"
bar_chart.x_axis.title = "Participante"
bar_chart.style = 10
data = Reference(ws_dash, min_col=start_col+1, min_row=8, max_row=8+len(df_analisis))
cats = Reference(ws_dash, min_col=start_col, min_row=9, max_row=8+len(df_analisis))
bar_chart.add_data(data, titles_from_data=True)
bar_chart.set_categories(cats)
bar_chart.height = 8  # Reducido de 10 a 8
bar_chart.width = 15  # Reducido de 18 a 15
ws_dash.add_chart(bar_chart, "A8")

# Gráfico circular: Estado de Aprobación con tamaño corregido
df_estado = df_analisis['Estado'].value_counts().reset_index()
df_estado.columns = ['Estado', 'Cantidad']
ws_dash.cell(row=8, column=start_col+4, value="Estado")
ws_dash.cell(row=8, column=start_col+5, value="Cantidad")
for idx, row in enumerate(df_estado.itertuples(), 9):
    ws_dash.cell(row=idx, column=start_col+4, value=row.Estado)
    ws_dash.cell(row=idx, column=start_col+5, value=row.Cantidad)
pie_chart = PieChart()
data_pie = Reference(ws_dash, min_col=start_col+5, min_row=9, max_row=8+len(df_estado))
labels_pie = Reference(ws_dash, min_col=start_col+4, min_row=9, max_row=8+len(df_estado))
pie_chart.add_data(data_pie, titles_from_data=False)
pie_chart.set_categories(labels_pie)
pie_chart.title = "🎯 Estado de Aprobación"
pie_chart.height = 8  # Reducido de 10 a 8
pie_chart.width = 10  # Reducido de 12 a 10
pie_chart.dataLabels = DataLabelList()
pie_chart.dataLabels.showVal = True
pie_chart.dataLabels.showPercent = True
ws_dash.add_chart(pie_chart, "I8")

# ===== SECCIÓN: PARTICIPANTES REPROBADOS =====
reprobados_df = df_analisis[df_analisis['Estado'] == 'REPROBADO']
if len(reprobados_df) > 0:
    # Título de la sección
    ws_dash['A20'] = '⚠️ PARTICIPANTES QUE NECESITAN REFORZAMIENTO'
    ws_dash['A20'].font = Font(size=14, bold=True, color="FFFFFF")
    ws_dash['A20'].fill = PatternFill(start_color=color_alerta, end_color=color_alerta, fill_type='solid')
    ws_dash['A20'].alignment = Alignment(horizontal='center', vertical='center')
    ws_dash.merge_cells('A20:H20')
    ws_dash.row_dimensions[20].height = 25
    
    # Encabezados
    headers = ['👤 Participante', '📊 Precisión (%)', '❌ Resp. Incorrectas', '📝 Total Preguntas']
    for i, header in enumerate(headers):
        cell = ws_dash.cell(row=21, column=i+1)
        cell.value = header
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=color_alerta, end_color=color_alerta, fill_type='solid')
        cell.alignment = Alignment(horizontal='center')
        cell.border = border_style
    
    # Datos de reprobados
    for idx, (_, row) in enumerate(reprobados_df.iterrows(), 22):
        # Participante
        cell = ws_dash.cell(row=idx, column=1)
        cell.value = row['Player']
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type='solid')
        cell.border = border_style
        
        # Precisión
        cell = ws_dash.cell(row=idx, column=2)
        cell.value = f"{row['Porcentaje Precisión']:.1f}%"
        cell.font = Font(bold=True, color=color_alerta)
        cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
        cell.alignment = Alignment(horizontal='center')
        cell.border = border_style
        
        # Respuestas incorrectas
        cell = ws_dash.cell(row=idx, column=3)
        cell.value = int(row['Respuestas Incorrectas'])
        cell.font = Font(bold=True, color=color_alerta)
        cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
        cell.alignment = Alignment(horizontal='center')
        cell.border = border_style
        
        # Total preguntas
        cell = ws_dash.cell(row=idx, column=4)
        cell.value = int(row['Total Questions'])
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
        cell.alignment = Alignment(horizontal='center')
        cell.border = border_style

# ===== SECCIÓN: ANÁLISIS DE RESPUESTAS INCORRECTAS =====
# Título de la sección
row_start = 22 + len(reprobados_df) + 2 if len(reprobados_df) > 0 else 22
ws_dash[f'A{row_start}'] = '🔍 ANÁLISIS DE RESPUESTAS INCORRECTAS'
ws_dash[f'A{row_start}'].font = Font(size=14, bold=True, color="FFFFFF")
ws_dash[f'A{row_start}'].fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
ws_dash[f'A{row_start}'].alignment = Alignment(horizontal='center', vertical='center')
ws_dash.merge_cells(f'A{row_start}:H{row_start}')
ws_dash.row_dimensions[row_start].height = 25

# Encabezados para análisis detallado
row_headers = row_start + 1
headers_analisis = ['👤 Participante', '❌ Incorrectas', '✅ Correctas', '📊 Precisión', '🎯 Estado']
for i, header in enumerate(headers_analisis):
    cell = ws_dash.cell(row=row_headers, column=i+1)
    cell.value = header
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
    cell.alignment = Alignment(horizontal='center')
    cell.border = border_style

# Datos de todos los participantes ordenados por respuestas incorrectas (descendente)
df_ordenado = df_analisis.sort_values('Respuestas Incorrectas', ascending=False)
for idx, (_, row) in enumerate(df_ordenado.iterrows(), row_headers + 1):
    # Participante
    cell = ws_dash.cell(row=idx, column=1)
    cell.value = row['Player']
    cell.font = Font(bold=True)
    if row['Estado'] == 'REPROBADO':
        cell.fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type='solid')
    else:
        cell.fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type='solid')
    cell.border = border_style
    
    # Respuestas incorrectas
    cell = ws_dash.cell(row=idx, column=2)
    cell.value = int(row['Respuestas Incorrectas'])
    cell.font = Font(bold=True, color=color_alerta if row['Respuestas Incorrectas'] > 0 else "666666")
    cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
    cell.alignment = Alignment(horizontal='center')
    cell.border = border_style
    
    # Respuestas correctas
    cell = ws_dash.cell(row=idx, column=3)
    cell.value = int(row['Respuestas Correctas'])
    cell.font = Font(bold=True, color=color_exito)
    cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
    cell.alignment = Alignment(horizontal='center')
    cell.border = border_style
    
    # Precisión
    cell = ws_dash.cell(row=idx, column=4)
    cell.value = f"{row['Porcentaje Precisión']:.1f}%"
    if row['Porcentaje Precisión'] >= 80:
        cell.font = Font(bold=True, color=color_exito)
    else:
        cell.font = Font(bold=True, color=color_alerta)
    cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
    cell.alignment = Alignment(horizontal='center')
    cell.border = border_style
    
    # Estado
    cell = ws_dash.cell(row=idx, column=5)
    cell.value = row['Estado']
    if row['Estado'] == 'APROBADO':
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=color_exito, end_color=color_exito, fill_type='solid')
    else:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color=color_alerta, end_color=color_alerta, fill_type='solid')
    cell.alignment = Alignment(horizontal='center')
    cell.border = border_style

# ===== TABLA DE PREGUNTAS ESPECÍFICAS INCORRECTAS =====
# Crear tabla al lado derecho con preguntas específicas incorrectas
col_preguntas_start = 10  # Columna J para evitar conflictos
row_preguntas_start = row_start + 1  # Una fila más abajo
# Título de la tabla de preguntas
cell_titulo_preguntas = ws_dash.cell(row=row_preguntas_start, column=col_preguntas_start)
cell_titulo_preguntas.value = '📝 PREGUNTAS PARA REFORZAMIENTO'
cell_titulo_preguntas.font = Font(size=12, bold=True, color="FFFFFF")
cell_titulo_preguntas.fill = PatternFill(start_color=color_alerta, end_color=color_alerta, fill_type='solid')
cell_titulo_preguntas.alignment = Alignment(horizontal='center', vertical='center')
ws_dash.merge_cells(f'{get_column_letter(col_preguntas_start)}{row_preguntas_start}:{get_column_letter(col_preguntas_start+2)}{row_preguntas_start}')

# Encabezados para tabla de preguntas
headers_preguntas = ['👤 Participante', '❌ Pregunta Incorrecta', '📚 Tema']
row_headers_preguntas = row_preguntas_start + 1
for i, header in enumerate(headers_preguntas):
    cell = ws_dash.cell(row=row_headers_preguntas, column=col_preguntas_start+i)
    cell.value = header
    cell.font = Font(bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill(start_color=color_alerta, end_color=color_alerta, fill_type='solid')
    cell.alignment = Alignment(horizontal='center')
    cell.border = border_style

# Procesar preguntas incorrectas específicas desde la hoja Sessions
preguntas_incorrectas = []
try:
    # Primero, propagar los nombres de participantes hacia abajo
    df_sessions_copy = df_sessions.copy()
    
    # Llenar los valores vacíos de Player con el último valor válido (forward fill)
    df_sessions_copy['Player'] = df_sessions_copy['Player'].ffill()
    
    # Filtrar solo respuestas incorrectas
    df_incorrectas = df_sessions_copy[df_sessions_copy['Correct/Incorrect'] == 'Incorrect'].copy()
    
    print(f"Respuestas incorrectas encontradas: {len(df_incorrectas)}")
    
    # Extraer información de cada respuesta incorrecta
    for _, row in df_incorrectas.iterrows():
        participante = row['Player'] if pd.notna(row['Player']) else "Participante desconocido"
        pregunta = row['Questions Text'] if pd.notna(row['Questions Text']) else "Pregunta no disponible"
        respuesta = row['Answer'] if pd.notna(row['Answer']) else "N/A"
        
        # Mostrar pregunta completa y respuesta
        pregunta_completa = pregunta  # Mostrar pregunta completa sin cortar
        tema_respuesta = f"Resp: {respuesta}"
        
        preguntas_incorrectas.append((participante, pregunta_completa, tema_respuesta))
        print(f"Agregada: {participante} - {pregunta_completa[:50]}...")
    
    # Limitar a las primeras 15 preguntas para que quepa en el espacio
    preguntas_incorrectas = preguntas_incorrectas[:15]
    
    # Si no hay preguntas incorrectas, mostrar mensaje
    if len(preguntas_incorrectas) == 0:
        preguntas_incorrectas = [("Sin errores", "Todos los participantes respondieron correctamente", "¡Excelente!")]
    
except Exception as e:
    # Si hay error procesando las preguntas, mostrar mensaje de error con detalles
    preguntas_incorrectas = [("Error", f"Error al procesar: {str(e)}", "Revisar datos")]
    print(f"Error procesando preguntas: {e}")

# Llenar tabla de preguntas incorrectas
for idx, (participante, pregunta, tema) in enumerate(preguntas_incorrectas):
    row_num = row_headers_preguntas + 1 + idx
    
    # Participante
    cell = ws_dash.cell(row=row_num, column=col_preguntas_start)
    cell.value = participante
    cell.font = Font(bold=True, size=9)
    cell.fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type='solid')
    cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
    cell.border = border_style
    
    # Pregunta
    cell = ws_dash.cell(row=row_num, column=col_preguntas_start+1)
    cell.value = pregunta
    cell.font = Font(size=8, color="333333")
    cell.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type='solid')
    cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
    cell.border = border_style
    
    # Tema
    cell = ws_dash.cell(row=row_num, column=col_preguntas_start+2)
    cell.value = tema
    cell.font = Font(size=8, color="666666")
    cell.fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type='solid')
    cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
    cell.border = border_style
    
    # Ajustar altura de fila para texto envuelto (más alto para preguntas completas)
    ws_dash.row_dimensions[row_num].height = 35

# Ajustar ancho de columnas para la tabla de preguntas
ws_dash.column_dimensions[get_column_letter(col_preguntas_start)].width = 18      # Participante
ws_dash.column_dimensions[get_column_letter(col_preguntas_start+1)].width = 50    # Pregunta (más ancho para pregunta completa)
ws_dash.column_dimensions[get_column_letter(col_preguntas_start+2)].width = 15    # Tema

# ===== SECCIÓN: RECOMENDACIONES =====
row_recom = row_headers + len(df_ordenado) + 2
ws_dash[f'A{row_recom}'] = '💡 RECOMENDACIONES'
ws_dash[f'A{row_recom}'].font = Font(size=14, bold=True, color="FFFFFF")
ws_dash[f'A{row_recom}'].fill = PatternFill(start_color=color_info, end_color=color_info, fill_type='solid')
ws_dash[f'A{row_recom}'].alignment = Alignment(horizontal='center', vertical='center')
ws_dash.merge_cells(f'A{row_recom}:H{row_recom}')
ws_dash.row_dimensions[row_recom].height = 25

# Recomendaciones específicas
recomendaciones = [
    "🎯 Programar sesiones de reforzamiento para participantes reprobados",
    "📚 Crear material de estudio adicional para conceptos con mayor error",
    "👥 Considerar sesiones grupales para mejorar el aprendizaje colaborativo",
    "📊 Realizar seguimiento semanal del progreso de participantes en riesgo"
]

for i, recom in enumerate(recomendaciones, row_recom + 1):
    cell = ws_dash.cell(row=i, column=1)
    cell.value = recom
    cell.font = Font(size=11, color="333333")
    cell.fill = PatternFill(start_color=color_secundario, end_color=color_secundario, fill_type='solid')
    cell.alignment = Alignment(horizontal='left', vertical='center')
    ws_dash.merge_cells(f'A{i}:H{i}')
    ws_dash.row_dimensions[i].height = 20

# ===== ESPACIO ADICIONAL PARA SEPARAR DE LOS GRÁFICOS =====
# Agregar 5 filas vacías para separar el contenido de los gráficos
row_final_contenido = row_recom + len(recomendaciones) + 5
for fila_vacia in range(row_recom + len(recomendaciones) + 1, row_final_contenido + 1):
    ws_dash.row_dimensions[fila_vacia].height = 15

# ===== HOJA: MÉTRICAS =====
ws_metricas = wb.create_sheet('Métricas', 1)
ws_metricas.sheet_view.showGridLines = False

# Fondo para métricas
for row in range(1, 30):
    for col in range(1, 10):
        cell = ws_metricas.cell(row=row, column=col)
        cell.fill = PatternFill(start_color=color_fondo, end_color=color_fondo, fill_type='solid')

ws_metricas['A1'] = f"📁 Archivo: {nombre_archivo}"
ws_metricas['A2'] = f"📅 Fecha: {fecha_archivo}"
ws_metricas['A1'].font = Font(italic=True, size=10, color="666666")
ws_metricas['A2'].font = Font(italic=True, size=10, color="666666")

# Título de métricas
ws_metricas['A3'] = '📊 MÉTRICAS GENERALES'
ws_metricas['A3'].font = Font(size=14, bold=True, color="FFFFFF")
ws_metricas['A3'].fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
ws_metricas['A3'].alignment = Alignment(horizontal='center')
ws_metricas.merge_cells('A3:C3')

# Métricas detalladas generales
metricas = [
    ('Métrica', 'Valor', 'Descripción'),
    ('👥 Total Participantes', total_participantes, 'Número total de participantes'),
    ('✅ Aprobados', aprobados, 'Participantes con precisión ≥80%'),
    ('❌ Reprobados', reprobados, 'Participantes con precisión <80%'),
    ('🎯 % Certificación', f"{porc_certificacion:.2f}%", 'Porcentaje de participantes aprobados'),
    ('📈 Precisión Promedio', f"{df_analisis['Porcentaje Precisión'].mean():.2f}%", 'Precisión promedio de todos los participantes'),
    ('✔️ Respuestas Correctas', respuestas_correctas, 'Total de respuestas correctas'),
    ('❌ Respuestas Incorrectas', respuestas_incorrectas, 'Total de respuestas incorrectas')
]

for i, (metrica, valor, descripcion) in enumerate(metricas):
    row_num = i+4
    ws_metricas.cell(row=row_num, column=1, value=metrica)
    ws_metricas.cell(row=row_num, column=2, value=valor)
    ws_metricas.cell(row=row_num, column=3, value=descripcion)
    
    if i == 0:  # Encabezado
        for col in range(1, 4):
            cell = ws_metricas.cell(row=row_num, column=col)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
            cell.alignment = Alignment(horizontal='center')

# Título de participantes
ws_metricas['A13'] = '👤 MÉTRICAS POR PARTICIPANTE'
ws_metricas['A13'].font = Font(size=14, bold=True, color="FFFFFF")
ws_metricas['A13'].fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
ws_metricas['A13'].alignment = Alignment(horizontal='center')
ws_metricas.merge_cells('A13:B13')

# Métricas por participante
ws_metricas['A14'] = '👤 Participante'
ws_metricas['B14'] = '📊 Precisión (%)'
for col in range(1, 3):
    cell = ws_metricas.cell(row=14, column=col)
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
    cell.alignment = Alignment(horizontal='center')

for idx, (_, row) in enumerate(df_analisis.iterrows(), 15):
    ws_metricas.cell(row=idx, column=1, value=row['Player'])
    ws_metricas.cell(row=idx, column=2, value=row['Porcentaje Precisión'])
    
    # Colorear según estado
    precision_cell = ws_metricas.cell(row=idx, column=2)
    if row['Porcentaje Precisión'] >= 80:
        precision_cell.fill = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type='solid')
        precision_cell.font = Font(color=color_exito, bold=True)
    else:
        precision_cell.fill = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type='solid')
        precision_cell.font = Font(color=color_alerta, bold=True)

# ===== HOJA: PORCENTAJES =====
ws_porcentajes = wb.create_sheet('Porcentajes', 2)
ws_porcentajes.sheet_view.showGridLines = False

# Fondo para porcentajes
for row in range(1, 20):
    for col in range(1, 10):
        cell = ws_porcentajes.cell(row=row, column=col)
        cell.fill = PatternFill(start_color=color_fondo, end_color=color_fondo, fill_type='solid')

porcentajes = [
    ('👤 Participante', '📊 Precisión (%)', '⏱️ Tiempo (%)', '🎯 Rendimiento (%)'),
]
for _, row in df_analisis.iterrows():
    tiempo_relativo = (row['Tiempo Última Sesión (s)'] / df_analisis['Tiempo Última Sesión (s)'].max()) * 100
    rendimiento = (row['Porcentaje Precisión'] * 0.7 + (100 - tiempo_relativo) * 0.3)
    porcentajes.append((
        row['Player'],
        row['Porcentaje Precisión'],
        tiempo_relativo,
        rendimiento
    ))

for i, (participante, precision, tiempo, rendimiento) in enumerate(porcentajes):
    for j, valor in enumerate([participante, precision, tiempo, rendimiento]):
        cell = ws_porcentajes.cell(row=i+1, column=j+1, value=valor)
        if i == 0:  # Encabezado
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color=color_principal, end_color=color_principal, fill_type='solid')
            cell.alignment = Alignment(horizontal='center')

# Ajustar ancho de columnas para todas las hojas
for sheet in wb.worksheets:
    for i, column in enumerate(sheet.columns, 1):
        max_length = 0
        for cell in column:
            if not isinstance(cell, openpyxl.cell.cell.MergedCell):
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
        adjusted_width = min(max_length + 2, 50)  # Limitar ancho máximo
        col_letter = get_column_letter(i)
        sheet.column_dimensions[col_letter].width = adjusted_width

# Mover hoja Datos al final
hoja_datos = wb['Datos']
wb.remove(hoja_datos)
wb._add_sheet(hoja_datos)

# Guardar el archivo
writer.close()

print(f"Dashboard completado. Archivo guardado como: {nombre_archivo_salida}")
print("\nResumen del análisis:")
print(f"Total de participantes: {total_participantes}")
print(f"Aprobados: {aprobados}")
print(f"Reprobados: {reprobados}")
print(f"Precisión promedio: {df_analisis['Porcentaje Precisión'].mean():.2f}%") 