# Sistema de Gestión y Análisis de Información Estudiantil

## Descripción del Proyecto

Este proyecto fue desarrollado como parte del **Proyecto Final del curso de Automatización de Procesos con Python en CESDE**. El sistema automatiza la gestión, análisis y generación de reportes de información estudiantil de una institución educativa.

### Problema que Resuelve

Una institución educativa enfrentaba los siguientes desafíos:

- **Datos dispersos**: La información de estudiantes se encontraba desorganizada
- **Proceso manual**: La generación de reportes era tardada y propensa a errores
- **Falta de análisis**: No se realizaban análisis estadísticos de forma sistemática
- **Reportes inconsistentes**: Los informes no tenían un formato estandarizado

### Solución Implementada

El sistema desarrollado proporciona:

**Gestión automatizada** de datos estudiantiles desde archivos CSV  
**Limpieza y validación** automática de datos (duplicados, notas fuera de rango, correos faltantes)  
**Análisis estadísticos** completos (promedios, aprobados/reprobados, distribuciones)  
**Visualizaciones profesionales** con gráficos informativos  
**Reportes automáticos en Excel** con múltiples hojas y formato profesional  

---

##  Tecnologías Utilizadas

- **Python 3.8+**
- **Pandas**: Manipulación y análisis de datos
- **NumPy**: Operaciones numéricas
- **Matplotlib**: Generación de gráficos
- **Seaborn**: Visualizaciones estadísticas avanzadas
- **Openpyxl**: Creación y manipulación de archivos Excel

---

##  Requisitos Previos

### Instalación de Python

Asegúrate de tener Python 3.8 o superior instalado. Puedes verificarlo con:

```bash
python --version
```

### Instalación de Librerías

Instala todas las dependencias necesarias ejecutando:

```bash
pip install pandas numpy matplotlib seaborn openpyxl
```

---

##  Cómo Ejecutar el Programa

### Paso 1: Preparar los Archivos

1. Descarga o copia el código principal que sera dado en un zip.

### Paso 2: Descompresión

1. Descomprimelo y abrelo en tu editor favorito, luego asegudare de tener python y lo anterior mencionado

### Paso 3: Ejecutar el Sistema

Abre una terminal o línea de comandos en la carpeta del proyecto y ejecuta:

```bash
python sistema_estudiantes.py
```

### Paso 4: Resultados Generados

El programa generará automáticamente:

1. **analisis_estudiantil.png**: Gráfico con 6 visualizaciones diferentes
2. **reporte_estudiantil.xlsx**: Reporte completo en Excel con 3 hojas

---

##  Análisis Realizados

El sistema realiza los siguientes análisis automáticamente:

### 1. Análisis Básicos
- Promedio de notas por curso
- Número de estudiantes aprobados y reprobados
- Distribución de edades (media, mediana, mínima, máxima)
- Nota promedio por profesor
- Cantidad de estudiantes por curso

### 2. Visualizaciones Generadas
- Gráfico de barras: Número de estudiantes por curso
- Gráfico de barras horizontales: Nota promedio por profesor
- Histograma: Distribución de edades
- Gráfico de barras: Promedio de notas por curso
- Gráfico circular: Porcentaje de aprobados vs reprobados
- Diagrama de caja: Distribución de notas por curso

### 3. Limpieza de Datos
- Eliminación de registros duplicados
- Validación de notas (rango 0-5)
- Verificación de correos electrónicos
- Validación de edades (rango válido)

---

## Ejemplos de Resultados

### Salida en Consola

```
============================================================
SISTEMA DE GESTIÓN ESTUDIANTIL - CESDE
============================================================
Inicio: 29/09/2025 19:45:32

============================================================
CARGANDO DATOS DEL SISTEMA
============================================================
✓ Archivo cargado exitosamente
✓ Total de registros: 20
✓ Columnas encontradas: ID, Nombre, Edad, Correo, Nota, Curso, Profesor

============================================================
LIMPIEZA Y VALIDACIÓN DE DATOS
============================================================
✓ No se encontraron problemas en los datos
✓ Registros limpios finales: 20

============================================================
ANÁLISIS ESTADÍSTICO
============================================================

 Promedio de notas por curso:
 • Matemáticas: 3.62
 • Historia: 3.96
 • Inglés: 3.84
 Estudiantes por estado:
 • Aprobado: 17 (85.0%)
 • Reprobado: 3 (15.0%)

============================================================
PROCESO COMPLETADO EXITOSAMENTE
============================================================
```

### Visualizaciones

El archivo **analisis_estudiantil.png** contiene 6 gráficos profesionales que muestran:
- Distribución de estudiantes por curso
- Rendimiento de profesores
- Análisis de edades
- Comparativas de notas
- Porcentajes de aprobación

### Reporte Excel

El archivo **reporte_estudiantil.xlsx** contiene:

**Hoja 1 - Resumen Ejecutivo**
- Estadísticas generales del sistema
- Promedios por curso
- Datos de aprobación

**Hoja 2 - Datos Completos**
- Tabla completa de todos los estudiantes
- Incluye columna de estado (Aprobado/Reprobado)

**Hoja 3 - Visualizaciones**
- Imagen del análisis gráfico insertada

---

## Características Técnicas

### Buenas Prácticas Implementadas

**Código orientado a objetos**: Uso de clases para organizar funcionalidad  
**Documentación**: Docstrings en todas las funciones  
**Manejo de errores**: Try-except para prevenir fallos  
**Código limpio**: Variables descriptivas y estructura clara  
**Modularidad**: Funciones separadas para cada tarea  
**Mensajes informativos**: Retroalimentación clara al usuario  

### Estructura del Código

```python
SistemaGestionEstudiantil
├── __init__()              # Constructor
├── cargar_datos()          # Carga CSV
├── limpiar_datos()         # Validación y limpieza
├── analizar_datos()        # Análisis estadísticos
├── generar_visualizaciones()  # Gráficos
├── generar_reporte_excel()    # Reporte Excel
└── ejecutar()              # Flujo completo
```

---

## Limitaciones Actuales

1. **Formato de CSV**: El sistema espera un formato específico de columnas (ID, Nombre, Edad, Correo, Nota, Curso, Profesor)
2. **Codificación**: Actualmente solo soporta archivos UTF-8
3. **Validaciones básicas**: Las validaciones son simples y podrían ser más robustas
4. **Interfaz de usuario**: Es una aplicación de línea de comandos sin GUI

---

## Posibles Mejoras Futuras

### Mejoras Técnicas
- [ ] Agregar interfaz gráfica (GUI) con Tkinter o PyQt
- [ ] Soporte para múltiples formatos (JSON, Excel como entrada)
- [ ] Base de datos para almacenamiento persistente
- [ ] Sistema de login 