# Generador de PDFs de Devolución

Script de Python para generar PDFs individuales por alumno desde un archivo Excel con correcciones.

## 📋 Requisitos

- Python 3.x instalado
- Las siguientes librerías de Python (el script puede instalarlas automáticamente):
  - `openpyxl` - para leer archivos Excel
  - `reportlab` - para generar PDFs

## 🚀 Uso

1. **Coloca tu archivo Excel** en esta carpeta (debe tener columnas como "Alumno", "Nota", "Resumen por criterios", "Fortalezas", "Recomendaciones")

2. **Ejecuta el script**:
   ```bash
   python generar_pdfs.py
   ```

3. **Si faltan dependencias**, el script te preguntará si deseas instalarlas automáticamente.

4. Los PDFs se generarán en la carpeta **`devolucion/`**

## 📊 Formato del Excel

El Excel debe tener las siguientes columnas (al menos la columna "Alumno" es obligatoria):

- **Alumno** (obligatorio): Nombre del alumno
- **Nota** (opcional): Calificación obtenida
- **Resumen por criterios** (opcional): Desglose de la evaluación
- **Fortalezas** (opcional): Puntos fuertes del trabajo
- **Recomendaciones** (opcional): Sugerencias de mejora

## 📝 Ejemplo de estructura del Excel

| Alumno          | Nota   | Resumen por criterios           | Fortalezas                    | Recomendaciones              |
|-----------------|--------|---------------------------------|-------------------------------|------------------------------|
| García, Juan    | 85/100 | Criterio 1: 90/100...          | Código bien estructurado...   | Mejorar documentación...     |
| Pérez, María    | 92/100 | Criterio 1: 95/100...          | Excelente uso de patrones...  | Agregar más tests...         |

## 📂 Salida

- Los PDFs se guardan en la carpeta `devolucion/`
- Cada PDF se nombra como: `Apellido_Nombre_devolucion.pdf`
- El formato del PDF incluye:
  - Título de devolución
  - Nombre del alumno
  - Nota destacada
  - Secciones de resumen, fortalezas y recomendaciones
  - Fecha de generación

## 🎨 Características del PDF

- Formato A4 con márgenes de 15mm
- Diseño profesional con estilos diferenciados
- Emojis para secciones (📌 Resumen, 💡 Fortalezas, 🛠️ Recomendaciones)
- Saltos de línea respetados del Excel
- Pie de página con fecha de generación

## ⚠️ Solución de Problemas

### Error: "No module named 'openpyxl'"
Instala manualmente:
```bash
pip install openpyxl reportlab
```

### Error: "No se encontraron archivos Excel"
Asegúrate de que el archivo Excel esté en la misma carpeta que el script y tenga extensión `.xlsx`

### Los PDFs están vacíos
Verifica que las columnas del Excel tengan los nombres exactos: "Alumno", "Nota", "Resumen por criterios", "Fortalezas", "Recomendaciones"

## 📧 Basado en

Este script está basado en la funcionalidad de exportación a PDF del proyecto de corrección automática ubicado en:
`E:\ESCRITORIO\programar\2025\correcion-automatica\proyecto-correccion`
