import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from matplotlib.backends.backend_pdf import PdfPages
import numpy as np
from datetime import datetime
import os
import re

# Configurar estilo de matplotlib
plt.style.use('default')
sns.set_palette("husl")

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
    
    # Título principal
    ax.text(0.5, 0.8, '📊 DASHBOARD DE TRIVIA TEENPO', 
            fontsize=24, fontweight='bold', ha='center', va='center',
            bbox=dict(boxstyle="round,pad=0.5", facecolor='#1072BA', edgecolor='none', alpha=0.8),
            color='white')
    
    # Información del archivo
    ax.text(0.5, 0.65, f'📁 Archivo: {nombre_archivo}', 
            fontsize=12, ha='center', va='center', style='italic')
    ax.text(0.5, 0.6, f'📅 Fecha: {fecha_archivo}', 
            fontsize=12, ha='center', va='center', style='italic')
    
    # Fecha de generación
    ax.text(0.5, 0.5, f'Reporte generado: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}', 
            fontsize=10, ha='center', va='center', color='gray')
    
    # Logo o decoración
    ax.text(0.5, 0.3, '🎯', fontsize=80, ha='center', va='center', alpha=0.3)
    
    # Pie de página
    ax.text(0.5, 0.1, 'Análisis de Resultados de Trivia Corporativa', 
            fontsize=14, ha='center', va='center', style='italic', color='#1072BA')
    
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def crear_pagina_kpis(pdf, df_analisis):
    """Crea la página de KPIs principales"""
    fig = plt.figure(figsize=(8.5, 11))
    
    # Título
    fig.suptitle('📊 MÉTRICAS PRINCIPALES', fontsize=20, fontweight='bold', y=0.95)
    
    # Calcular métricas
    total_participantes = len(df_analisis)
    aprobados = len(df_analisis[df_analisis['Estado'] == 'APROBADO'])
    reprobados = len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])
    porc_certificacion = (aprobados / total_participantes * 100) if total_participantes > 0 else 0
    respuestas_correctas = int(df_analisis['Respuestas Correctas'].sum())
    respuestas_incorrectas = int(df_analisis['Respuestas Incorrectas'].sum())
    precision_promedio = df_analisis['Porcentaje Precisión'].mean()
    
    # Crear grid de KPIs
    gs = fig.add_gridspec(4, 2, height_ratios=[1, 1, 1, 2], hspace=0.4, wspace=0.3)
    
    # KPIs individuales
    kpis = [
        ('👥 Total Participantes', total_participantes, '#17A2B8'),
        ('✅ Aprobados', aprobados, '#28A745'),
        ('❌ Reprobados', reprobados, '#DC3545'),
        ('🎯 % Certificación', f'{porc_certificacion:.1f}%', '#1072BA'),
        ('✔️ Resp. Correctas', respuestas_correctas, '#28A745'),
        ('❌ Resp. Incorrectas', respuestas_incorrectas, '#DC3545')
    ]
    
    for i, (titulo, valor, color) in enumerate(kpis):
        row = i // 2
        col = i % 2
        ax = fig.add_subplot(gs[row, col])
        ax.axis('off')
        
        # Crear caja de KPI
        ax.add_patch(plt.Rectangle((0.1, 0.3), 0.8, 0.4, 
                                  facecolor=color, alpha=0.1, edgecolor=color, linewidth=2))
        ax.text(0.5, 0.6, titulo, ha='center', va='center', fontsize=12, fontweight='bold')
        ax.text(0.5, 0.4, str(valor), ha='center', va='center', fontsize=16, 
                fontweight='bold', color=color)
        ax.set_xlim(0, 1)
        ax.set_ylim(0, 1)
    
    # Gráfico de estado de aprobación
    ax_pie = fig.add_subplot(gs[3, :])
    estados = df_analisis['Estado'].value_counts()
    colors = ['#28A745' if estado == 'APROBADO' else '#DC3545' for estado in estados.index]
    
    wedges, texts, autotexts = ax_pie.pie(estados.values, labels=estados.index, autopct='%1.1f%%',
                                         colors=colors, startangle=90)
    ax_pie.set_title('🎯 Estado de Aprobación', fontsize=14, fontweight='bold', pad=20)
    
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def crear_pagina_precision(pdf, df_analisis):
    """Crea la página de análisis de precisión"""
    fig = plt.figure(figsize=(8.5, 11))
    fig.suptitle('📈 ANÁLISIS DE PRECISIÓN POR PARTICIPANTE', fontsize=18, fontweight='bold', y=0.95)
    
    # Ordenar por precisión
    df_ordenado = df_analisis.sort_values('Porcentaje Precisión', ascending=True)
    
    # Gráfico de barras horizontal
    ax1 = plt.subplot(2, 1, 1)
    colors = ['#28A745' if x >= 80 else '#DC3545' for x in df_ordenado['Porcentaje Precisión']]
    bars = ax1.barh(df_ordenado['Player'], df_ordenado['Porcentaje Precisión'], color=colors, alpha=0.7)
    
    # Línea de aprobación
    ax1.axvline(x=80, color='red', linestyle='--', alpha=0.7, label='Línea de Aprobación (80%)')
    
    ax1.set_xlabel('Precisión (%)', fontsize=12)
    ax1.set_title('Precisión por Participante', fontsize=14, fontweight='bold')
    ax1.legend()
    ax1.grid(axis='x', alpha=0.3)
    
    # Agregar valores en las barras
    for i, (bar, valor) in enumerate(zip(bars, df_ordenado['Porcentaje Precisión'])):
        ax1.text(valor + 1, bar.get_y() + bar.get_height()/2, f'{valor:.1f}%', 
                va='center', fontsize=9, fontweight='bold')
    
    # Tabla de participantes reprobados
    ax2 = plt.subplot(2, 1, 2)
    ax2.axis('off')
    
    reprobados_df = df_analisis[df_analisis['Estado'] == 'REPROBADO']
    if len(reprobados_df) > 0:
        ax2.text(0.5, 0.9, '⚠️ PARTICIPANTES QUE NECESITAN REFORZAMIENTO', 
                ha='center', va='center', fontsize=14, fontweight='bold', 
                bbox=dict(boxstyle="round,pad=0.5", facecolor='#DC3545', alpha=0.8),
                color='white', transform=ax2.transAxes)
        
        # Crear tabla
        tabla_data = []
        for _, row in reprobados_df.iterrows():
            tabla_data.append([
                row['Player'],
                f"{row['Porcentaje Precisión']:.1f}%",
                int(row['Respuestas Incorrectas']),
                int(row['Total Questions'])
            ])
        
        if tabla_data:
            table = ax2.table(cellText=tabla_data,
                            colLabels=['Participante', 'Precisión', 'Incorrectas', 'Total'],
                            cellLoc='center',
                            loc='center',
                            bbox=[0.1, 0.2, 0.8, 0.6])
            table.auto_set_font_size(False)
            table.set_fontsize(10)
            table.scale(1, 2)
            
            # Colorear encabezados
            for i in range(4):
                table[(0, i)].set_facecolor('#DC3545')
                table[(0, i)].set_text_props(weight='bold', color='white')
    else:
        ax2.text(0.5, 0.5, '🎉 ¡Todos los participantes aprobaron!', 
                ha='center', va='center', fontsize=16, fontweight='bold',
                bbox=dict(boxstyle="round,pad=0.5", facecolor='#28A745', alpha=0.8),
                color='white', transform=ax2.transAxes)
    
    plt.tight_layout()
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def crear_pagina_analisis_detallado(pdf, df_analisis):
    """Crea la página de análisis detallado"""
    fig = plt.figure(figsize=(8.5, 11))
    fig.suptitle('🔍 ANÁLISIS DETALLADO DE RESPUESTAS', fontsize=18, fontweight='bold', y=0.95)
    
    # Ordenar por respuestas incorrectas
    df_ordenado = df_analisis.sort_values('Respuestas Incorrectas', ascending=False)
    
    # Gráfico de respuestas correctas vs incorrectas
    ax1 = plt.subplot(2, 1, 1)
    x = np.arange(len(df_ordenado))
    width = 0.35
    
    bars1 = ax1.bar(x - width/2, df_ordenado['Respuestas Correctas'], width, 
                   label='Correctas', color='#28A745', alpha=0.7)
    bars2 = ax1.bar(x + width/2, df_ordenado['Respuestas Incorrectas'], width,
                   label='Incorrectas', color='#DC3545', alpha=0.7)
    
    ax1.set_xlabel('Participantes', fontsize=12)
    ax1.set_ylabel('Número de Respuestas', fontsize=12)
    ax1.set_title('Respuestas Correctas vs Incorrectas por Participante', fontsize=14, fontweight='bold')
    ax1.set_xticks(x)
    ax1.set_xticklabels(df_ordenado['Player'], rotation=45, ha='right')
    ax1.legend()
    ax1.grid(axis='y', alpha=0.3)
    
    # Agregar valores en las barras
    for bars in [bars1, bars2]:
        for bar in bars:
            height = bar.get_height()
            if height > 0:
                ax1.text(bar.get_x() + bar.get_width()/2., height + 0.05,
                        f'{int(height)}', ha='center', va='bottom', fontsize=8)
    
    # Tabla completa de análisis
    ax2 = plt.subplot(2, 1, 2)
    ax2.axis('off')
    
    ax2.text(0.5, 0.95, '📊 TABLA COMPLETA DE ANÁLISIS', 
            ha='center', va='top', fontsize=14, fontweight='bold',
            bbox=dict(boxstyle="round,pad=0.3", facecolor='#1072BA', alpha=0.8),
            color='white', transform=ax2.transAxes)
    
    # Crear tabla completa
    tabla_data = []
    for _, row in df_ordenado.iterrows():
        estado_color = '🟢' if row['Estado'] == 'APROBADO' else '🔴'
        tabla_data.append([
            row['Player'][:15] + '...' if len(row['Player']) > 15 else row['Player'],
            int(row['Respuestas Incorrectas']),
            int(row['Respuestas Correctas']),
            f"{row['Porcentaje Precisión']:.1f}%",
            f"{estado_color} {row['Estado']}"
        ])
    
    table = ax2.table(cellText=tabla_data,
                     colLabels=['Participante', 'Incorrectas', 'Correctas', 'Precisión', 'Estado'],
                     cellLoc='center',
                     loc='center',
                     bbox=[0.05, 0.1, 0.9, 0.8])
    table.auto_set_font_size(False)
    table.set_fontsize(9)
    table.scale(1, 1.5)
    
    # Colorear encabezados
    for i in range(5):
        table[(0, i)].set_facecolor('#1072BA')
        table[(0, i)].set_text_props(weight='bold', color='white')
    
    # Colorear filas según estado
    for i, (_, row) in enumerate(df_ordenado.iterrows(), 1):
        if row['Estado'] == 'REPROBADO':
            for j in range(5):
                table[(i, j)].set_facecolor('#FFE6E6')
        else:
            for j in range(5):
                table[(i, j)].set_facecolor('#E6F7E6')
    
    plt.tight_layout()
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def crear_pagina_recomendaciones(pdf, df_analisis):
    """Crea la página de recomendaciones"""
    fig, ax = plt.subplots(figsize=(8.5, 11))
    ax.axis('off')
    
    # Título
    ax.text(0.5, 0.95, '💡 RECOMENDACIONES Y PLAN DE ACCIÓN', 
            fontsize=18, fontweight='bold', ha='center', va='top',
            bbox=dict(boxstyle="round,pad=0.5", facecolor='#17A2B8', alpha=0.8),
            color='white')
    
    # Estadísticas clave
    reprobados = len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])
    precision_promedio = df_analisis['Porcentaje Precisión'].mean()
    
    # Recomendaciones generales
    recomendaciones = [
        "🎯 ACCIONES INMEDIATAS:",
        f"   • Programar sesiones de reforzamiento para {reprobados} participantes reprobados",
        "   • Crear material de estudio adicional para conceptos con mayor error",
        "   • Implementar sistema de seguimiento semanal",
        "",
        "📚 ESTRATEGIAS DE MEJORA:",
        "   • Sesiones grupales para aprendizaje colaborativo",
        "   • Mentorías personalizadas para participantes en riesgo",
        "   • Gamificación del proceso de aprendizaje",
        "",
        "📊 MÉTRICAS DE SEGUIMIENTO:",
        f"   • Objetivo: Alcanzar 95% de aprobación (actual: {(len(df_analisis) - reprobados)/len(df_analisis)*100:.1f}%)",
        f"   • Meta de precisión: 90% promedio (actual: {precision_promedio:.1f}%)",
        "   • Evaluaciones de seguimiento cada 2 semanas",
        "",
        "🔄 PLAN DE IMPLEMENTACIÓN:",
        "   • Semana 1-2: Sesiones de reforzamiento individuales",
        "   • Semana 3-4: Evaluación intermedia y ajustes",
        "   • Semana 5-6: Nueva evaluación completa",
        "   • Seguimiento continuo mensual"
    ]
    
    y_pos = 0.85
    for recom in recomendaciones:
        if recom.startswith(("🎯", "📚", "📊", "🔄")):
            # Títulos de sección
            ax.text(0.1, y_pos, recom, fontsize=14, fontweight='bold', 
                   ha='left', va='top', color='#1072BA')
            y_pos -= 0.05
        elif recom == "":
            y_pos -= 0.03
        else:
            # Elementos de lista
            ax.text(0.1, y_pos, recom, fontsize=11, ha='left', va='top')
            y_pos -= 0.04
    
    # Caja de resumen
    ax.add_patch(plt.Rectangle((0.1, 0.05), 0.8, 0.15, 
                              facecolor='#F8F9FA', edgecolor='#1072BA', linewidth=2))
    ax.text(0.5, 0.125, '📈 RESUMEN EJECUTIVO', 
            fontsize=12, fontweight='bold', ha='center', va='center', color='#1072BA')
    ax.text(0.5, 0.09, f'De {len(df_analisis)} participantes, {reprobados} necesitan reforzamiento adicional.', 
            fontsize=10, ha='center', va='center')
    ax.text(0.5, 0.07, f'Precisión promedio actual: {precision_promedio:.1f}% - Objetivo: 90%+', 
            fontsize=10, ha='center', va='center')
    
    pdf.savefig(fig, bbox_inches='tight')
    plt.close()

def generar_pdf_dashboard():
    """Función principal para generar el PDF del dashboard"""
    # Obtener archivo
    archivo = obtener_archivo_reciente()
    if not archivo:
        return
    
    # Extraer información del archivo
    nombre_archivo = os.path.basename(archivo)
    match_fecha = re.search(r'(\d{4}-\d{2}-\d{2})', nombre_archivo)
    fecha_archivo = match_fecha.group(1) if match_fecha else "Sin fecha"
    
    # Procesar datos
    df_analisis, df_sessions, df_questions = procesar_datos(archivo)
    if df_analisis is None:
        return
    
    # Crear directorio para resultados
    os.makedirs("resultados", exist_ok=True)
    
    # Nombre del archivo PDF
    nombre_pdf = os.path.join("resultados", f"Dashboard_Trivia_PDF_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
    
    # Crear PDF
    with PdfPages(nombre_pdf) as pdf:
        print("Generando portada...")
        crear_portada(pdf, nombre_archivo, fecha_archivo)
        
        print("Generando página de KPIs...")
        crear_pagina_kpis(pdf, df_analisis)
        
        print("Generando análisis de precisión...")
        crear_pagina_precision(pdf, df_analisis)
        
        print("Generando análisis detallado...")
        crear_pagina_analisis_detallado(pdf, df_analisis)
        
        print("Generando recomendaciones...")
        crear_pagina_recomendaciones(pdf, df_analisis)
    
    print(f"\n✅ PDF generado exitosamente: {nombre_pdf}")
    print(f"📊 Total de participantes: {len(df_analisis)}")
    print(f"✅ Aprobados: {len(df_analisis[df_analisis['Estado'] == 'APROBADO'])}")
    print(f"❌ Reprobados: {len(df_analisis[df_analisis['Estado'] == 'REPROBADO'])}")
    print(f"📈 Precisión promedio: {df_analisis['Porcentaje Precisión'].mean():.2f}%")

if __name__ == "__main__":
    generar_pdf_dashboard() 