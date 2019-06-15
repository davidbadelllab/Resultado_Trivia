import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from matplotlib.backends.backend_pdf import PdfPages
import numpy as np
from datetime import datetime
import os
import re
import warnings

# Suprimir advertencias de matplotlib
warnings.filterwarnings('ignore', category=UserWarning, module='matplotlib')

# Configurar estilo de matplotlib
plt.style.use('default')
sns.set_palette("Set2")
plt.rcParams['font.family'] = 'Arial'
plt.rcParams['font.size'] = 9

def obtener_archivo_reciente():
    """Obtiene el archivo Excel más reciente de la carpeta data"""
    directorio_data = "data"
    archivos_data = [f for f in os.listdir(directorio_data) if f.endswith('.xlsx')]
    if not archivos_data:
        print("Error: No se encontraron archivos Excel en la carpeta 'data'")
        return None
    return os.path.join(directorio_data, archivos_data[-1])

def procesar_datos(archivo):
    """Procesa los datos del archivo Excel"""
    try:
        df_overview = pd.read_excel(archivo, sheet_name='Overview')
        df_sessions = pd.read_excel(archivo, sheet_name='Sessions')
        df_questions = pd.read_excel(archivo, sheet_name='Questions')
        
        # Procesar datos de análisis
        df_analisis = df_overview.copy()
        df_analisis['Respuestas Correctas'] = (df_analisis['Total Questions'] * df_analisis['Accuracy']).round(0)
        df_analisis['Respuestas Incorrectas'] = df_analisis['Total Questions'] - df_analisis['Respuestas Correctas']
        df_analisis['Porcentaje Precisión'] = (df_analisis['Accuracy'] * 100).round(2)
        df_analisis['Estado'] = df_analisis['Porcentaje Precisión'].apply(lambda x: 'APROBADO' if x >= 80 else 'REPROBADO')
        
        # Obtener tiempo de la última sesión
        ultima_sesion = df_sessions.sort_values('Date').groupby('Player').last()
        df_analisis = df_analisis.merge(
            ultima_sesion[['Duration (s)']],
            left_on='Player',
            right_index=True,
            how='left'
        )
        df_analisis.rename(columns={'Duration (s)': 'Tiempo Última Sesión (s)'}, inplace=True)
        
        return df_analisis, df_sessions, df_questions
    except Exception as e:
        print(f"Error al procesar datos: {e}")
        return None, None, None

def crear_portada(pdf, nombre_archivo, fecha_archivo):
    """Crea la página de portada del PDF"""
    fig, ax = plt.subplots(figsize=(8.5, 11))
    ax.axis('off')
    
    # Fondo degradado simulado
    ax.add_patch(plt.Rectangle((0, 0.7), 1, 0.3, facecolor='#1072BA', alpha=0.1))
    
    # Título principal
    ax.text(0.5, 0.85, 'DASHBOARD DE TRIVIA TEENPO', 
            fontsize=32, fontweight='bold', ha='center', va='center',
            color='#1072BA')
    
    # Línea decorativa
    ax.plot([0.2, 0.8], [0.8, 0.8], color='#1072BA', linewidth=3)
    
    # Subtítulo
    ax.text(0.5, 0.75, 'Análisis Ejecutivo de Resultados', 
            fontsize=18, ha='center', va='center', style='italic', color='#666666')
    
    # Información del archivo en caja
    info_box = plt.Rectangle((0.15, 0.55), 0.7, 0.15, 
                            facecolor='#F8F9FA', edgecolor='#1072BA', linewidth=2)
    ax.add_patch(info_box)
    
    ax.text(0.5, 0.65, 'INFORMACIÓN DEL REPORTE', 
            fontsize=14, fontweight='bold', ha='center', va='center', color='#1072BA')
    ax.text(0.5, 0.61, f'Archivo: {nombre_archivo[:50]}...', 
            fontsize=10, ha='center', va='center')
    ax.text(0.5, 0.58, f'Fecha de datos: {fecha_archivo}', 
            fontsize=10, ha='center', va='center')
    
    # Fecha de generación
    ax.text(0.5, 0.45, f'Generado: {datetime.now().strftime("%d/%m/%Y %H:%M")}', 
            fontsize=12, ha='center', va='center', 
            bbox=dict(boxstyle="round,pad=0.3", facecolor='#E3F2FD'))
    
    # Logo corporativo simulado
    circle = plt.Circle((0.5, 0.25), 0.1, facecolor='#1072BA', alpha=0.8)
    ax.add_patch(circle)
    ax.text(0.5, 0.25, 'T', fontsize=40, ha='center', va='center', 
            fontweight='bold', color='white')
    
    # Pie de página
    ax.text(0.5, 0.05, 'Documento Confidencial - Solo para uso interno', 
            fontsize=10, ha='center', va='center', style='italic', color='#999999')
    
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def crear_pagina_resumen_ejecutivo(pdf, df_analisis):
    """Crea la página de resumen ejecutivo con KPIs y gráficos"""
    fig = plt.figure(figsize=(8.5, 11))
    
    # Título
    fig.suptitle('RESUMEN EJECUTIVO', fontsize=24, fontweight='bold', y=0.96, color='#1072BA')
    
    # Calcular métricas
    total_participantes = len(df_analisis)
    aprobados = len(df_analisis[df_analisis['Estado'] == 'APROBADO'])
    reprobados = len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])
    porc_certificacion = (aprobados / total_participantes * 100) if total_participantes > 0 else 0
    respuestas_correctas = int(df_analisis['Respuestas Correctas'].sum())
    respuestas_incorrectas = int(df_analisis['Respuestas Incorrectas'].sum())
    precision_promedio = df_analisis['Porcentaje Precisión'].mean()
    
    # Layout con grid
    gs = fig.add_gridspec(3, 4, height_ratios=[1, 2, 2], hspace=0.3, wspace=0.2,
                         left=0.08, right=0.92, top=0.9, bottom=0.05)
    
    # KPIs en la parte superior
    kpis = [
        ('Participantes', total_participantes, '#17A2B8'),
        ('Aprobados', aprobados, '#28A745'),
        ('Reprobados', reprobados, '#DC3545'),
        ('Certificación', f'{porc_certificacion:.1f}%', '#1072BA')
    ]
    
    for i, (titulo, valor, color) in enumerate(kpis):
        ax = fig.add_subplot(gs[0, i])
        ax.axis('off')
        
        # Caja de KPI
        rect = plt.Rectangle((0.1, 0.2), 0.8, 0.6, 
                           facecolor=color, alpha=0.15, edgecolor=color, linewidth=2)
        ax.add_patch(rect)
        
        ax.text(0.5, 0.7, titulo, ha='center', va='center', fontsize=10, fontweight='bold')
        ax.text(0.5, 0.4, str(valor), ha='center', va='center', fontsize=16, 
                fontweight='bold', color=color)
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
    
    # Gráfico de precisión por participante
    ax1 = fig.add_subplot(gs[1, :2])
    df_ordenado = df_analisis.sort_values('Porcentaje Precisión', ascending=True)
    colors = ['#28A745' if x >= 80 else '#DC3545' for x in df_ordenado['Porcentaje Precisión']]
    
    bars = ax1.barh(range(len(df_ordenado)), df_ordenado['Porcentaje Precisión'], 
                   color=colors, alpha=0.8, edgecolor='white', linewidth=1)
    ax1.axvline(x=80, color='red', linestyle='--', alpha=0.7, linewidth=2)
    
    ax1.set_yticks(range(len(df_ordenado)))
    ax1.set_yticklabels([name[:12] + '...' if len(name) > 12 else name for name in df_ordenado['Player']], 
                       fontsize=8)
    ax1.set_xlabel('Precisión (%)', fontsize=10, fontweight='bold')
    ax1.set_title('Precisión por Participante', fontsize=12, fontweight='bold', color='#1072BA')
    ax1.grid(axis='x', alpha=0.3)
    
    # Agregar valores en barras
    for i, (bar, valor) in enumerate(zip(bars, df_ordenado['Porcentaje Precisión'])):
        ax1.text(valor + 1, bar.get_y() + bar.get_height()/2, f'{valor:.0f}%', 
                va='center', fontsize=8, fontweight='bold')
    
    # Gráfico de dona para estado de aprobación
    ax2 = fig.add_subplot(gs[1, 2:])
    estados = df_analisis['Estado'].value_counts()
    colors_pie = ['#28A745' if estado == 'APROBADO' else '#DC3545' for estado in estados.index]
    
    wedges, texts, autotexts = ax2.pie(estados.values, labels=estados.index, autopct='%1.1f%%',
                                      colors=colors_pie, startangle=90, pctdistance=0.85,
                                      wedgeprops=dict(width=0.4, edgecolor='white', linewidth=2))
    
    for autotext in autotexts:
        autotext.set_color('white')
        autotext.set_fontweight('bold')
        autotext.set_fontsize(10)
    
    ax2.set_title('Estado de Aprobación', fontsize=12, fontweight='bold', color='#1072BA')
    
    # Tabla de análisis detallado
    ax3 = fig.add_subplot(gs[2, :])
    ax3.axis('off')
    
    ax3.text(0.5, 0.95, 'ANÁLISIS DETALLADO POR PARTICIPANTE', 
            ha='center', va='top', fontsize=14, fontweight='bold',
            bbox=dict(boxstyle="round,pad=0.3", facecolor='#1072BA', alpha=0.9),
            color='white', transform=ax3.transAxes)
    
    # Crear tabla
    df_tabla = df_analisis.sort_values('Respuestas Incorrectas', ascending=False)
    tabla_data = []
    for _, row in df_tabla.iterrows():
        estado_symbol = 'APROBADO' if row['Estado'] == 'APROBADO' else 'REPROBADO'
        tabla_data.append([
            row['Player'][:20] + '...' if len(row['Player']) > 20 else row['Player'],
            int(row['Respuestas Correctas']),
            int(row['Respuestas Incorrectas']),
            f"{row['Porcentaje Precisión']:.1f}%",
            estado_symbol
        ])
    
    table = ax3.table(cellText=tabla_data,
                     colLabels=['Participante', 'Correctas', 'Incorrectas', 'Precisión', 'Estado'],
                     cellLoc='center',
                     loc='center',
                     bbox=[0.02, 0.1, 0.96, 0.8])
    table.auto_set_font_size(False)
    table.set_fontsize(8)
    table.scale(1, 1.5)
    
    # Colorear tabla
    for i in range(5):
        table[(0, i)].set_facecolor('#1072BA')
        table[(0, i)].set_text_props(weight='bold', color='white')
    
    for i, (_, row) in enumerate(df_tabla.iterrows(), 1):
        color_fondo = '#FFE6E6' if row['Estado'] == 'REPROBADO' else '#E6F7E6'
        for j in range(5):
            table[(i, j)].set_facecolor(color_fondo)
            if j == 4:  # Columna estado
                color_texto = '#DC3545' if row['Estado'] == 'REPROBADO' else '#28A745'
                table[(i, j)].set_text_props(weight='bold', color=color_texto)
    
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def crear_pagina_recomendaciones(pdf, df_analisis):
    """Crea la página de recomendaciones y plan de acción"""
    fig, ax = plt.subplots(figsize=(8.5, 11))
    ax.axis('off')
    
    # Título
    ax.text(0.5, 0.95, 'RECOMENDACIONES Y PLAN DE ACCIÓN', 
            fontsize=22, fontweight='bold', ha='center', va='top',
            bbox=dict(boxstyle="round,pad=0.5", facecolor='#1072BA', alpha=0.9),
            color='white')
    
    # Estadísticas clave
    reprobados = len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])
    precision_promedio = df_analisis['Porcentaje Precisión'].mean()
    
    # Sección de participantes en riesgo
    if reprobados > 0:
        ax.text(0.05, 0.85, 'PARTICIPANTES QUE REQUIEREN ATENCIÓN INMEDIATA:', 
                fontsize=14, fontweight='bold', ha='left', va='top', color='#DC3545')
        
        reprobados_df = df_analisis[df_analisis['Estado'] == 'REPROBADO']
        y_pos = 0.81
        for _, row in reprobados_df.iterrows():
            ax.text(0.1, y_pos, f"• {row['Player']} - Precisión: {row['Porcentaje Precisión']:.1f}%", 
                   fontsize=11, ha='left', va='top', color='#333333')
            y_pos -= 0.03
    
    # Recomendaciones por categorías
    y_start = 0.75 if reprobados > 0 else 0.85
    
    secciones = [
        {
            'titulo': '1. ACCIONES INMEDIATAS (Semana 1-2)',
            'color': '#DC3545',
            'items': [
                f'Programar sesiones de reforzamiento para {reprobados} participantes',
                'Crear material de estudio adicional',
                'Asignar mentores especializados',
                'Implementar seguimiento diario'
            ]
        },
        {
            'titulo': '2. ESTRATEGIAS A MEDIANO PLAZO (Semana 3-6)',
            'color': '#FF8C00',
            'items': [
                'Sesiones grupales de aprendizaje colaborativo',
                'Gamificación del proceso de capacitación',
                'Sistema de recompensas por mejora',
                'Evaluaciones intermedias semanales'
            ]
        },
        {
            'titulo': '3. OBJETIVOS Y MÉTRICAS DE SEGUIMIENTO',
            'color': '#1072BA',
            'items': [
                f'Meta: 95% de aprobación (actual: {(len(df_analisis) - reprobados)/len(df_analisis)*100:.1f}%)',
                f'Objetivo: 90% precisión promedio (actual: {precision_promedio:.1f}%)',
                'Reportes de progreso cada 2 semanas',
                'Evaluación final en 6 semanas'
            ]
        }
    ]
    
    y_pos = y_start
    for seccion in secciones:
        # Título de sección con fondo
        rect = plt.Rectangle((0.05, y_pos-0.025), 0.9, 0.04, 
                           facecolor=seccion['color'], alpha=0.2, edgecolor=seccion['color'])
        ax.add_patch(rect)
        
        ax.text(0.07, y_pos, seccion['titulo'], fontsize=12, fontweight='bold', 
               ha='left', va='center', color=seccion['color'])
        y_pos -= 0.06
        
        # Items de la sección
        for item in seccion['items']:
            ax.text(0.1, y_pos, f"• {item}", fontsize=10, ha='left', va='top', color='#333333')
            y_pos -= 0.032
        
        y_pos -= 0.025  # Espacio entre secciones
    
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def crear_pagina_resumen_final(pdf, df_analisis):
    """Crea una página separada para el resumen ejecutivo final"""
    fig, ax = plt.subplots(figsize=(8.5, 11))
    ax.axis('off')
    
    # Título
    ax.text(0.5, 0.9, 'RESUMEN EJECUTIVO FINAL', 
            fontsize=24, fontweight='bold', ha='center', va='center',
            bbox=dict(boxstyle="round,pad=0.6", facecolor='#1072BA', alpha=0.9),
            color='white')
    
    # Estadísticas clave
    reprobados = len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])
    precision_promedio = df_analisis['Porcentaje Precisión'].mean()
    total_participantes = len(df_analisis)
    aprobados = len(df_analisis[df_analisis['Estado'] == 'APROBADO'])
    
    # Caja principal de resumen
    rect_principal = plt.Rectangle((0.1, 0.5), 0.8, 0.3, 
                                 facecolor='#F8F9FA', edgecolor='#1072BA', linewidth=3)
    ax.add_patch(rect_principal)
    
    # Contenido del resumen con espaciado amplio
    ax.text(0.5, 0.75, 'SITUACIÓN ACTUAL DEL PROGRAMA', 
            fontsize=16, fontweight='bold', ha='center', va='center', color='#1072BA')
    
    ax.text(0.5, 0.68, f'📊 PARTICIPANTES EVALUADOS: {total_participantes}', 
            fontsize=12, ha='center', va='center', fontweight='bold')
    
    ax.text(0.5, 0.64, f'✅ APROBADOS: {aprobados} participantes ({(aprobados/total_participantes)*100:.1f}%)', 
            fontsize=12, ha='center', va='center', color='#28A745')
    
    ax.text(0.5, 0.60, f'❌ REPROBADOS: {reprobados} participantes ({(reprobados/total_participantes)*100:.1f}%)', 
            fontsize=12, ha='center', va='center', color='#DC3545')
    
    ax.text(0.5, 0.56, f'📈 PRECISIÓN PROMEDIO: {precision_promedio:.1f}% (Meta: 90%+)', 
            fontsize=12, ha='center', va='center')
    
    ax.text(0.5, 0.52, f'🎯 TASA DE CERTIFICACIÓN: {(aprobados/total_participantes)*100:.1f}% (Meta: 95%+)', 
            fontsize=12, ha='center', va='center')
    
    # Sección de conclusiones
    ax.text(0.5, 0.4, 'CONCLUSIONES Y PRÓXIMOS PASOS', 
            fontsize=16, fontweight='bold', ha='center', va='center', color='#1072BA')
    
    conclusiones = [
        f'• {reprobados} participantes requieren reforzamiento inmediato',
        '• Implementar plan de mejora estructurado en 6 semanas',
        '• Seguimiento semanal para monitorear progreso',
        '• Meta alcanzable: 95% de certificación en 2 meses'
    ]
    
    y_pos = 0.32
    for conclusion in conclusiones:
        ax.text(0.15, y_pos, conclusion, fontsize=12, ha='left', va='center')
        y_pos -= 0.04
    
    # Cronograma visual
    ax.text(0.5, 0.12, 'CRONOGRAMA DE IMPLEMENTACIÓN', 
            fontsize=14, fontweight='bold', ha='center', va='center', color='#1072BA')
    
    # Crear barras de cronograma
    fases = ['Semana 1-2\nReforzamiento', 'Semana 3-4\nEvaluación', 'Semana 5-6\nCertificación']
    colores = ['#DC3545', '#FF8C00', '#28A745']
    
    for i, (fase, color) in enumerate(zip(fases, colores)):
        x_pos = 0.2 + i * 0.25
        rect = plt.Rectangle((x_pos-0.08, 0.04), 0.16, 0.04, 
                           facecolor=color, alpha=0.7, edgecolor=color)
        ax.add_patch(rect)
        ax.text(x_pos, 0.06, fase, fontsize=9, ha='center', va='center', 
               fontweight='bold', color='white')
    
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def generar_pdf_dashboard():
    """Función principal para generar el PDF del dashboard"""
    print("🚀 Iniciando generación de PDF Dashboard Final...")
    
    # Obtener archivo
    archivo = obtener_archivo_reciente()
    if not archivo:
        return
    
    # Extraer información del archivo
    nombre_archivo = os.path.basename(archivo)
    match_fecha = re.search(r'(\d{4}-\d{2}-\d{2})', nombre_archivo)
    fecha_archivo = match_fecha.group(1) if match_fecha else "Sin fecha"
    
    print(f"📁 Procesando archivo: {nombre_archivo}")
    
    # Procesar datos
    df_analisis, df_sessions, df_questions = procesar_datos(archivo)
    if df_analisis is None:
        return
    
    # Crear directorio para resultados
    os.makedirs("resultados", exist_ok=True)
    
    # Nombre del archivo PDF
    nombre_pdf = os.path.join("resultados", f"Dashboard_Trivia_Final_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
    
    # Crear PDF
    print("📄 Generando PDF ejecutivo...")
    with PdfPages(nombre_pdf) as pdf:
        print("   ✓ Creando portada profesional...")
        crear_portada(pdf, nombre_archivo, fecha_archivo)
        
        print("   ✓ Generando resumen ejecutivo con KPIs y análisis...")
        crear_pagina_resumen_ejecutivo(pdf, df_analisis)
        
        print("   ✓ Elaborando recomendaciones y plan de acción...")
        crear_pagina_recomendaciones(pdf, df_analisis)
        
        print("   ✓ Creando resumen ejecutivo final...")
        crear_pagina_resumen_final(pdf, df_analisis)
    
    print(f"\n🎉 PDF ejecutivo generado exitosamente: {nombre_pdf}")
    print("\n📊 RESUMEN DEL ANÁLISIS:")
    print(f"   👥 Total de participantes: {len(df_analisis)}")
    print(f"   ✅ Aprobados: {len(df_analisis[df_analisis['Estado'] == 'APROBADO'])}")
    print(f"   ❌ Reprobados: {len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])}")
    print(f"   📈 Precisión promedio: {df_analisis['Porcentaje Precisión'].mean():.2f}%")
    print(f"   🎯 Tasa de certificación: {(len(df_analisis[df_analisis['Estado'] == 'APROBADO'])/len(df_analisis)*100):.1f}%")
    print(f"   📄 Páginas generadas: 4 (Portada, Resumen Ejecutivo, Recomendaciones, Resumen Final)")

if __name__ == "__main__":
    generar_pdf_dashboard() 