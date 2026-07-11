# Generador de Lista de Precios y PDF

Aplicación de escritorio desarrollada en **Python** diseñada para automatizar la lectura, procesamiento y extracción de datos desde planillas de Excel para la generación automática de catálogos y listas de precios en formato PDF.

## 🚀 Características Principales

*   **Lectura de Datos**: Extracción eficiente de información desde archivos Excel (`.xlsx`).
*   **Procesamiento Lógico**: Clasificación y filtrado de categorías de productos.
*   **Generación de PDF**: Creación automatizada de reportes visuales y listas de precios listas para imprimir o enviar.
*   **Aplicación Empaquetada**: Capacidad de ser compilada como un ejecutable independiente (usando PyInstaller) para usuarios sin Python instalado.

## 🛠️ Tecnologías Utilizadas

*   **Lenguaje**: Python 3.
*   **Manipulación de Datos**: Librerías de procesamiento de Excel (ej. Pandas / Openpyxl).
*   **Exportación**: Librerías de generación de PDF.
*   **Empaquetado**: PyInstaller (presencia de `build`, `dist` y `.spec`).

## 📁 Estructura del Código

*   `main.py`: Punto de entrada principal y orquestador de la aplicación.
*   `excel_reader.py`: Módulo dedicado a la apertura, lectura y limpieza de datos provenientes de los Excel.
*   `pdf_generator.py`: Motor de renderizado que toma los datos procesados y diseña el documento PDF de salida.
*   `category_names.json`: Archivo de configuración para el mapeo de categorías.

## ⚙️ Uso

Si deseas correr el proyecto desde el código fuente:

1. Asegúrate de tener Python instalado.
2. Instala las dependencias necesarias.
3. Ejecuta el archivo principal:
   ```bash
   python main.py
   ```
