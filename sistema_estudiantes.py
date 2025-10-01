"""
Sistema de Gestión y Análisis de Información Estudiantil
CESDE - Proyecto Final de Automatización con Python

Autor: Sistema Automatizado
Fecha: Septiembre 2025
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.drawing.image import Image
import warnings
from datetime import datetime

warnings.filterwarnings('ignore')

class SistemaGestionEstudiantil:
    """Sistema completo para gestionar y analizar datos de estudiantes"""
    
    def __init__(self, archivo_csv):
        self.archivo_csv = archivo_csv
        self.df = None
        self.df_limpio = None
        self.estadisticas = {}
        
    def cargar_datos(self):
        """Carga los datos desde el archivo CSV"""
        print("=" * 60)
        print("CARGANDO DATOS DEL SISTEMA")
        print("=" * 60)
        
        try:
            self.df = pd.read_csv(self.archivo_csv, encoding='utf-8')
            print(f"✓ Archivo cargado exitosamente")
            print(f"✓ Total de registros: {len(self.df)}")
            print(f"✓ Columnas encontradas: {', '.join(self.df.columns)}")
            return True
        except FileNotFoundError:
            print(f"✗ Error: No se encontró el archivo '{self.archivo_csv}'")
            return False
        except Exception as e:
            print(f"✗ Error al cargar datos: {str(e)}")
            return False
    
    def limpiar_datos(self):
        """Limpia y valida los datos del DataFrame"""
        print("\n" + "=" * 60)
        print("LIMPIEZA Y VALIDACIÓN DE DATOS")
        print("=" * 60)
        
        self.df_limpio = self.df.copy()
        problemas_encontrados = []
        
        # 1. Eliminar duplicados
        duplicados = self.df_limpio.duplicated().sum()
        if duplicados > 0:
            self.df_limpio = self.df_limpio.drop_duplicates()
            problemas_encontrados.append(f"Se eliminaron {duplicados} registros duplicados")
        
        # 2. Validar notas (deben estar entre 0 y 5)
        notas_invalidas = ((self.df_limpio['Nota'] < 0) | (self.df_limpio['Nota'] > 5)).sum()
        if notas_invalidas > 0:
            self.df_limpio = self.df_limpio[(self.df_limpio['Nota'] >= 0) & (self.df_limpio['Nota'] <= 5)]
            problemas_encontrados.append(f"Se eliminaron {notas_invalidas} notas fuera de rango")
        
        # 3. Validar correos (no vacíos)
        sin_correo = self.df_limpio['Correo'].isna().sum()
        if sin_correo > 0:
            self.df_limpio = self.df_limpio.dropna(subset=['Correo'])
            problemas_encontrados.append(f"Se eliminaron {sin_correo} registros sin correo")
        
        # 4. Validar edad (debe ser mayor a 15 y menor a 100)
        edades_invalidas = ((self.df_limpio['Edad'] < 15) | (self.df_limpio['Edad'] > 100)).sum()
        if edades_invalidas > 0:
            self.df_limpio = self.df_limpio[(self.df_limpio['Edad'] >= 15) & (self.df_limpio['Edad'] <= 100)]
            problemas_encontrados.append(f"Se eliminaron {edades_invalidas} edades inválidas")
        
        # Agregar columna de estado (Aprobado/Reprobado)
        self.df_limpio['Estado'] = self.df_limpio['Nota'].apply(
            lambda x: 'Aprobado' if x >= 3.0 else 'Reprobado'
        )
        
        if problemas_encontrados:
            print("\nProblemas detectados y corregidos:")
            for i, problema in enumerate(problemas_encontrados, 1):
                print(f"  {i}. {problema}")
        else:
            print("\n✓ No se encontraron problemas en los datos")
        
        print(f"\n✓ Registros limpios finales: {len(self.df_limpio)}")
        
    def analizar_datos(self):
        """Realiza análisis estadísticos sobre los datos"""
        print("\n" + "=" * 60)
        print("ANÁLISIS ESTADÍSTICO")
        print("=" * 60)
        
        # 1. Promedio de notas por curso
        promedio_curso = self.df_limpio.groupby('Curso')['Nota'].mean().round(2)
        self.estadisticas['promedio_curso'] = promedio_curso
        
        print("\n📊 Promedio de notas por curso:")
        for curso, promedio in promedio_curso.items():
            print(f"   • {curso}: {promedio}")
        
        # 2. Estudiantes aprobados y reprobados
        estado_count = self.df_limpio['Estado'].value_counts()
        self.estadisticas['estado_count'] = estado_count
        
        print("\n📊 Estudiantes por estado:")
        for estado, cantidad in estado_count.items():
            porcentaje = (cantidad / len(self.df_limpio)) * 100
            print(f"   • {estado}: {cantidad} ({porcentaje:.1f}%)")
        
        # 3. Distribución de edades
        edad_stats = {
            'Media': self.df_limpio['Edad'].mean(),
            'Mediana': self.df_limpio['Edad'].median(),
            'Mínima': self.df_limpio['Edad'].min(),
            'Máxima': self.df_limpio['Edad'].max(),
            'Desviación': self.df_limpio['Edad'].std()
        }
        self.estadisticas['edad_stats'] = edad_stats
        
        print("\n📊 Estadísticas de edad:")
        for key, value in edad_stats.items():
            print(f"   • {key}: {value:.2f}")
        
        # 4. Nota promedio por profesor
        promedio_profesor = self.df_limpio.groupby('Profesor')['Nota'].mean().round(2)
        self.estadisticas['promedio_profesor'] = promedio_profesor
        
        print("\n📊 Nota promedio por profesor:")
        for profesor, promedio in promedio_profesor.items():
            print(f"   • {profesor}: {promedio}")
        
        # 5. Estudiantes por curso
        estudiantes_curso = self.df_limpio['Curso'].value_counts()
        self.estadisticas['estudiantes_curso'] = estudiantes_curso
        
        print("\n📊 Número de estudiantes por curso:")
        for curso, cantidad in estudiantes_curso.items():
            print(f"   • {curso}: {cantidad} estudiantes")
    
    def generar_visualizaciones(self):
        """Genera las visualizaciones y las guarda como imágenes"""
        print("\n" + "=" * 60)
        print("GENERANDO VISUALIZACIONES")
        print("=" * 60)
        
        # Configurar estilo
        sns.set_style("whitegrid")
        plt.rcParams['figure.figsize'] = (16, 10)
        
        # Crear figura con subplots
        fig, axes = plt.subplots(2, 3, figsize=(18, 12))
        fig.suptitle('Análisis de Datos Estudiantiles - CESDE', fontsize=20, fontweight='bold', y=0.995)
        
        # 1. Estudiantes por curso (Barras)
        ax1 = axes[0, 0]
        estudiantes_curso = self.estadisticas['estudiantes_curso']
        colores = sns.color_palette("husl", len(estudiantes_curso))
        bars = ax1.bar(estudiantes_curso.index, estudiantes_curso.values, color=colores, edgecolor='black', linewidth=1.5)
        ax1.set_title('Número de Estudiantes por Curso', fontsize=14, fontweight='bold', pad=10)
        ax1.set_xlabel('Curso', fontsize=11, fontweight='bold')
        ax1.set_ylabel('Cantidad de Estudiantes', fontsize=11, fontweight='bold')
        ax1.grid(axis='y', alpha=0.3)
        for bar in bars:
            height = bar.get_height()
            ax1.text(bar.get_x() + bar.get_width()/2., height,
                    f'{int(height)}', ha='center', va='bottom', fontsize=10, fontweight='bold')
        
        # 2. Promedio de notas por profesor (Barras horizontales)
        ax2 = axes[0, 1]
        promedio_profesor = self.estadisticas['promedio_profesor'].sort_values()
        colores = ['#2ecc71' if x >= 4.0 else '#f39c12' if x >= 3.5 else '#e74c3c' for x in promedio_profesor.values]
        bars = ax2.barh(promedio_profesor.index, promedio_profesor.values, color=colores, edgecolor='black', linewidth=1.5)
        ax2.set_title('Nota Promedio por Profesor', fontsize=14, fontweight='bold', pad=10)
        ax2.set_xlabel('Nota Promedio', fontsize=11, fontweight='bold')
        ax2.set_ylabel('Profesor', fontsize=11, fontweight='bold')
        ax2.set_xlim(0, 5)
        ax2.grid(axis='x', alpha=0.3)
        for i, v in enumerate(promedio_profesor.values):
            ax2.text(v + 0.1, i, f'{v:.2f}', va='center', fontsize=10, fontweight='bold')
        
        # 3. Distribución de edades (Histograma)
        ax3 = axes[0, 2]
        ax3.hist(self.df_limpio['Edad'], bins=10, color='#3498db', edgecolor='black', linewidth=1.5, alpha=0.7)
        ax3.set_title('Distribución de Edades', fontsize=14, fontweight='bold', pad=10)
        ax3.set_xlabel('Edad', fontsize=11, fontweight='bold')
        ax3.set_ylabel('Frecuencia', fontsize=11, fontweight='bold')
        ax3.grid(axis='y', alpha=0.3)
        media_edad = self.df_limpio['Edad'].mean()
        ax3.axvline(media_edad, color='red', linestyle='--', linewidth=2, label=f'Media: {media_edad:.1f}')
        ax3.legend()
        
        # 4. Promedio de notas por curso (Barras)
        ax4 = axes[1, 0]
        promedio_curso = self.estadisticas['promedio_curso'].sort_values(ascending=False)
        colores = ['#2ecc71' if x >= 4.0 else '#f39c12' if x >= 3.5 else '#e74c3c' for x in promedio_curso.values]
        bars = ax4.bar(promedio_curso.index, promedio_curso.values, color=colores, edgecolor='black', linewidth=1.5)
        ax4.set_title('Promedio de Notas por Curso', fontsize=14, fontweight='bold', pad=10)
        ax4.set_xlabel('Curso', fontsize=11, fontweight='bold')
        ax4.set_ylabel('Nota Promedio', fontsize=11, fontweight='bold')
        ax4.set_ylim(0, 5)
        ax4.axhline(y=3.0, color='r', linestyle='--', alpha=0.7, linewidth=2, label='Nota Mínima (3.0)')
        ax4.grid(axis='y', alpha=0.3)
        ax4.legend()
        for bar in bars:
            height = bar.get_height()
            ax4.text(bar.get_x() + bar.get_width()/2., height,
                    f'{height:.2f}', ha='center', va='bottom', fontsize=10, fontweight='bold')
        
        # 5. Estado de estudiantes (Pie)
        ax5 = axes[1, 1]
        estado_count = self.estadisticas['estado_count']
        colores = ['#2ecc71', '#e74c3c']
        wedges, texts, autotexts = ax5.pie(estado_count.values, labels=estado_count.index, 
                                             autopct='%1.1f%%', colors=colores, startangle=90,
                                             explode=(0.05, 0.05), shadow=True)
        for text in texts:
            text.set_fontsize(12)
            text.set_fontweight('bold')
        for autotext in autotexts:
            autotext.set_color('white')
            autotext.set_fontsize(11)
            autotext.set_fontweight('bold')
        ax5.set_title('Porcentaje de Aprobados vs Reprobados', fontsize=14, fontweight='bold', pad=10)
        
        # 6. Distribución de notas (Boxplot)
        ax6 = axes[1, 2]
        self.df_limpio.boxplot(column='Nota', by='Curso', ax=ax6, patch_artist=True)
        ax6.set_title('Distribución de Notas por Curso', fontsize=14, fontweight='bold', pad=10)
        ax6.set_xlabel('Curso', fontsize=11, fontweight='bold')
        ax6.set_ylabel('Nota', fontsize=11, fontweight='bold')
        ax6.get_figure().suptitle('')
        ax6.axhline(y=3.0, color='r', linestyle='--', alpha=0.7, linewidth=2)
        
        plt.tight_layout()
        
        # Guardar la figura
        nombre_archivo = 'analisis_estudiantil.png'
        plt.savefig(nombre_archivo, dpi=300, bbox_inches='tight', facecolor='white')
        print(f"\n✓ Visualización guardada: {nombre_archivo}")
        plt.close()
        
        return nombre_archivo
    
    def generar_reporte_excel(self, archivo_imagen):
        """Genera un reporte completo en Excel"""
        print("\n" + "=" * 60)
        print("GENERANDO REPORTE EN EXCEL")
        print("=" * 60)
        
        wb = Workbook()
        
        # Estilos
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=12)
        title_font = Font(bold=True, size=16, color="366092")
        
        # HOJA 1: Resumen Ejecutivo
        ws1 = wb.active
        ws1.title = "Resumen Ejecutivo"
        
        ws1['A1'] = 'REPORTE DE ANÁLISIS ESTUDIANTIL'
        ws1['A1'].font = title_font
        ws1.merge_cells('A1:D1')
        
        ws1['A2'] = f'Fecha de generación: {datetime.now().strftime("%d/%m/%Y %H:%M:%S")}'
        ws1.merge_cells('A2:D2')
        
        row = 4
        ws1[f'A{row}'] = 'ESTADÍSTICAS GENERALES'
        ws1[f'A{row}'].font = Font(bold=True, size=14)
        ws1.merge_cells(f'A{row}:B{row}')
        
        row += 2
        estadisticas_generales = [
            ['Total de estudiantes', len(self.df_limpio)],
            ['Estudiantes aprobados', self.estadisticas['estado_count'].get('Aprobado', 0)],
            ['Estudiantes reprobados', self.estadisticas['estado_count'].get('Reprobado', 0)],
            ['Nota promedio general', f"{self.df_limpio['Nota'].mean():.2f}"],
            ['Edad promedio', f"{self.df_limpio['Edad'].mean():.1f} años"]
        ]
        
        for stat in estadisticas_generales:
            ws1[f'A{row}'] = stat[0]
            ws1[f'A{row}'].font = Font(bold=True)
            ws1[f'B{row}'] = stat[1]
            row += 1
        
        row += 2
        ws1[f'A{row}'] = 'PROMEDIO POR CURSO'
        ws1[f'A{row}'].font = Font(bold=True, size=14)
        ws1.merge_cells(f'A{row}:B{row}')
        
        row += 1
        ws1[f'A{row}'] = 'Curso'
        ws1[f'B{row}'] = 'Nota Promedio'
        ws1[f'A{row}'].fill = header_fill
        ws1[f'B{row}'].fill = header_fill
        ws1[f'A{row}'].font = header_font
        ws1[f'B{row}'].font = header_font
        
        row += 1
        for curso, promedio in self.estadisticas['promedio_curso'].items():
            ws1[f'A{row}'] = curso
            ws1[f'B{row}'] = promedio
            row += 1
        
        # HOJA 2: Datos Completos
        ws2 = wb.create_sheet("Datos Completos")
        
        # Agregar encabezados
        for col_num, column_title in enumerate(self.df_limpio.columns, 1):
            cell = ws2.cell(row=1, column=col_num)
            cell.value = column_title
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
        
        # Agregar datos
        for row_data in dataframe_to_rows(self.df_limpio, index=False, header=False):
            ws2.append(row_data)
        
        # Ajustar ancho de columnas
        for ws in [ws1, ws2]:
            for column_cells in ws.columns:
                max_length = 0
                column_letter = None
                for cell in column_cells:
                    try:
                        if column_letter is None and hasattr(cell, 'column_letter'):
                            column_letter = cell.column_letter
                        if cell.value and len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                if column_letter:
                    adjusted_width = min(max_length + 2, 50)
                    ws.column_dimensions[column_letter].width = adjusted_width
        
        # HOJA 3: Gráficas
        ws3 = wb.create_sheet("Visualizaciones")
        ws3['A1'] = 'ANÁLISIS GRÁFICO'
        ws3['A1'].font = title_font
        
        # Insertar imagen
        try:
            img = Image(archivo_imagen)
            img.width = 1200
            img.height = 800
            ws3.add_image(img, 'A3')
        except Exception as e:
            ws3['A3'] = f'Error al insertar imagen: {str(e)}'
        
        # Guardar archivo
        nombre_reporte = 'reporte_estudiantil.xlsx'
        wb.save(nombre_reporte)
        print(f"\n✓ Reporte Excel generado: {nombre_reporte}")
        
        return nombre_reporte
    
    def ejecutar(self):
        """Ejecuta el flujo completo del sistema"""
        print("\n" + "=" * 60)
        print("SISTEMA DE GESTIÓN ESTUDIANTIL - CESDE")
        print("=" * 60)
        print(f"Inicio: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
        
        if not self.cargar_datos():
            return
        
        self.limpiar_datos()
        self.analizar_datos()
        archivo_imagen = self.generar_visualizaciones()
        archivo_excel = self.generar_reporte_excel(archivo_imagen)
        
        print("\n" + "=" * 60)
        print("PROCESO COMPLETADO EXITOSAMENTE")
        print("=" * 60)
        print(f"\nArchivos generados:")
        print(f"  1. {archivo_imagen}")
        print(f"  2. {archivo_excel}")
        print(f"\nFin: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
        print("=" * 60)


# EJECUCIÓN DEL PROGRAMA
if __name__ == "__main__":
    # Crear instancia del sistema
    sistema = SistemaGestionEstudiantil('estudiantes.csv')
    
    # Ejecutar el sistema completo
    sistema.ejecutar()