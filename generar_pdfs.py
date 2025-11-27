"""
Script para generar PDFs individuales por alumno desde un Excel
Basado en la funcionalidad de exportación a PDF del proyecto de corrección automática
"""

import os
import sys

# Verificar e instalar dependencias necesarias
def verificar_dependencias():
    """Verifica e instala las dependencias necesarias"""
    dependencias = {
        'openpyxl': 'openpyxl',
        'reportlab': 'reportlab'
    }

    faltantes = []
    for modulo, paquete in dependencias.items():
        try:
            __import__(modulo)
        except ImportError:
            faltantes.append(paquete)

    if faltantes:
        print(f"[!] Se necesitan instalar los siguientes paquetes: {', '.join(faltantes)}")
        print(f"\nEjecuta: pip install {' '.join(faltantes)}")
        respuesta = input("\nDeseas instalarlos ahora? (s/n): ")

        if respuesta.lower() == 's':
            import subprocess
            for paquete in faltantes:
                print(f"\n[*] Instalando {paquete}...")
                subprocess.check_call([sys.executable, "-m", "pip", "install", paquete])
            print("\n[OK] Dependencias instaladas correctamente")
        else:
            print("\n[X] No se pueden generar los PDFs sin las dependencias")
            sys.exit(1)

verificar_dependencias()

# Importar después de verificar dependencias
from openpyxl import load_workbook
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from datetime import datetime
import unicodedata

def parsear_criterios(texto):
    """
    Parsea el texto de criterios y lo separa en items individuales con colores

    Formato esperado: ❌C1.1 — Titulo: puntos · Descripción

    Returns:
        Lista de tuplas (estado, titulo, puntos, descripcion)
        estado: 'ok', 'error', 'warning'
    """
    if not texto:
        return []

    # Separar por los emojis de estado
    items = []

    # Reemplazar emojis por marcadores temporales
    texto = texto.replace('✅', '||OK||')
    texto = texto.replace('❌', '||ERROR||')
    texto = texto.replace('⚠️', '||WARNING||')
    texto = texto.replace('⚠', '||WARNING||')

    # Separar por los marcadores
    partes = texto.split('||')

    estado_actual = None
    for parte in partes:
        if parte == 'OK':
            estado_actual = 'ok'
        elif parte == 'ERROR':
            estado_actual = 'error'
        elif parte == 'WARNING':
            estado_actual = 'warning'
        elif estado_actual and parte.strip():
            # Parsear el criterio: C1.1 — Titulo: puntos · Descripción
            criterio = parte.strip()

            # Separar por ·
            if '·' in criterio:
                titulo_puntos, descripcion = criterio.split('·', 1)
            else:
                titulo_puntos = criterio
                descripcion = ''

            items.append((estado_actual, titulo_puntos.strip(), descripcion.strip()))

    return items

def parsear_fortalezas(texto):
    """
    Parsea el texto de fortalezas separado por 🌟

    Returns:
        Lista de textos de fortalezas
    """
    if not texto:
        return []

    # Separar por emoji de estrella
    items = texto.replace('🌟', '||STAR||').split('||STAR||')
    return [item.strip() for item in items if item.strip()]

def parsear_recomendaciones(texto):
    """
    Parsea las recomendaciones en diferentes formatos:
    - Formato 1: 1. Texto2. Texto3. Texto
    - Formato 2: 🛠️ Texto🛠️ Texto

    Returns:
        Lista de textos de recomendaciones
    """
    if not texto:
        return []

    import re

    # Intentar primero con números
    items_numerados = re.split(r'(\d+)\.\s*', texto)

    # Si encontró números, procesar ese formato
    if len(items_numerados) > 2:
        recomendaciones = []
        for i in range(1, len(items_numerados), 2):
            if i + 1 < len(items_numerados):
                texto_rec = items_numerados[i + 1].strip()
                if texto_rec:
                    recomendaciones.append(texto_rec)
        if recomendaciones:
            return recomendaciones

    # Si no hay números, intentar separar por emojis (🛠️, 🔧, etc.)
    # Reemplazar emojis comunes de herramientas por separador
    texto_limpio = texto.replace('🛠️', '||SEP||')
    texto_limpio = texto_limpio.replace('🛠', '||SEP||')
    texto_limpio = texto_limpio.replace('🔧', '||SEP||')

    if '||SEP||' in texto_limpio:
        items = texto_limpio.split('||SEP||')
        recomendaciones = [item.strip() for item in items if item.strip()]
        if recomendaciones:
            return recomendaciones

    # Si no se pudo parsear de ninguna forma, devolver el texto completo como un solo item
    return [texto.strip()] if texto.strip() else []

def escapar_xml(texto):
    """Escapa caracteres especiales para XML/HTML"""
    if not texto:
        return ""
    texto = str(texto)
    texto = texto.replace('&', '&amp;')
    texto = texto.replace('<', '&lt;')
    texto = texto.replace('>', '&gt;')
    return texto

def limpiar_texto(texto):
    """Limpia y formatea el texto para el PDF (versión simplificada)"""
    if texto is None:
        return ""
    return escapar_xml(str(texto).strip())

def crear_pdf_alumno(datos_alumno, carpeta_destino):
    """
    Crea un PDF individual para un alumno con el resultado de su corrección

    Args:
        datos_alumno: Diccionario con los datos del alumno
        carpeta_destino: Ruta de la carpeta donde guardar el PDF
    """
    # Obtener nombre del alumno para el archivo (buscar en diferentes posibles nombres de columna)
    nombre_alumno = limpiar_texto(
        datos_alumno.get('alumno') or
        datos_alumno.get('Alumno') or
        datos_alumno.get('ALUMNO') or
        'Sin_nombre'
    )
    nombre_archivo = f"{nombre_alumno.replace(' ', '_').replace(',', '')}_devolucion.pdf"
    ruta_pdf = os.path.join(carpeta_destino, nombre_archivo)

    # Crear documento PDF
    doc = SimpleDocTemplate(
        ruta_pdf,
        pagesize=A4,
        rightMargin=15*mm,
        leftMargin=15*mm,
        topMargin=15*mm,
        bottomMargin=15*mm
    )

    # Estilos
    styles = getSampleStyleSheet()

    # Estilo para título
    titulo_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=20,
        textColor=colors.HexColor('#1f2937'),
        spaceAfter=12,
        alignment=TA_CENTER,
        fontName='Helvetica-Bold'
    )

    # Estilo para subtítulos
    subtitulo_style = ParagraphStyle(
        'CustomHeading2',
        parent=styles['Heading2'],
        fontSize=16,
        textColor=colors.HexColor('#374151'),
        spaceAfter=10,
        spaceBefore=15,
        fontName='Helvetica-Bold'
    )

    # Estilo para texto normal
    normal_style = ParagraphStyle(
        'CustomNormal',
        parent=styles['Normal'],
        fontSize=12,
        textColor=colors.HexColor('#1f2937'),
        spaceAfter=8,
        leading=18,
        fontName='Helvetica'
    )

    # Estilo para datos destacados
    destacado_style = ParagraphStyle(
        'Destacado',
        parent=styles['Normal'],
        fontSize=14,
        textColor=colors.HexColor('#059669'),
        fontName='Helvetica-Bold',
        alignment=TA_CENTER,
        spaceAfter=10
    )

    # Estilos para criterios con colores
    criterio_ok_style = ParagraphStyle(
        'CriterioOK',
        parent=styles['Normal'],
        fontSize=11,
        textColor=colors.HexColor('#059669'),  # Verde
        spaceAfter=6,
        leftIndent=15,
        bulletIndent=10,
        leading=16
    )

    criterio_error_style = ParagraphStyle(
        'CriterioError',
        parent=styles['Normal'],
        fontSize=11,
        textColor=colors.HexColor('#dc2626'),  # Rojo
        spaceAfter=6,
        leftIndent=15,
        bulletIndent=10,
        leading=16
    )

    criterio_warning_style = ParagraphStyle(
        'CriterioWarning',
        parent=styles['Normal'],
        fontSize=11,
        textColor=colors.HexColor('#f59e0b'),  # Amarillo/Naranja
        spaceAfter=6,
        leftIndent=15,
        bulletIndent=10,
        leading=16
    )

    # Estilo para items de fortalezas y recomendaciones
    item_style = ParagraphStyle(
        'Item',
        parent=styles['Normal'],
        fontSize=11,
        textColor=colors.HexColor('#374151'),
        spaceAfter=5,
        leftIndent=15,
        bulletIndent=10,
        leading=15
    )

    # Construir contenido del PDF
    contenido = []

    # Título principal
    contenido.append(Paragraph("Devolución de Corrección", titulo_style))
    contenido.append(Spacer(1, 10*mm))

    # Información del alumno (buscar diferentes nombres de columna)
    alumno_nombre = (
        datos_alumno.get('alumno') or
        datos_alumno.get('Alumno') or
        datos_alumno.get('ALUMNO') or
        'N/A'
    )
    contenido.append(Paragraph(f"<b>Alumno:</b> {limpiar_texto(alumno_nombre)}", normal_style))

    # Nota/Puntaje (si existe - buscar diferentes nombres de columna)
    nota = (
        datos_alumno.get('puntaje_total') or
        datos_alumno.get('Nota') or
        datos_alumno.get('nota') or
        datos_alumno.get('Puntaje') or
        datos_alumno.get('puntaje')
    )
    if nota:
        nota_texto = limpiar_texto(nota)
        contenido.append(Spacer(1, 5*mm))
        contenido.append(Paragraph(f"Puntaje Total: {nota_texto}", destacado_style))

    contenido.append(Spacer(1, 8*mm))

    # Criterios/Resumen por criterios (si existe - buscar diferentes nombres de columna)
    criterios_raw = (
        datos_alumno.get('criterios') or
        datos_alumno.get('Criterios') or
        datos_alumno.get('Resumen por criterios') or
        datos_alumno.get('resumen_por_criterios')
    )
    if criterios_raw:
        contenido.append(Paragraph("Criterios de Evaluacion", subtitulo_style))

        # Parsear criterios y aplicar colores
        criterios_parseados = parsear_criterios(criterios_raw)

        for estado, titulo, descripcion in criterios_parseados:
            # Elegir estilo según el estado
            if estado == 'ok':
                estilo = criterio_ok_style
                simbolo = '✓'
            elif estado == 'error':
                estilo = criterio_error_style
                simbolo = '✗'
            else:  # warning
                estilo = criterio_warning_style
                simbolo = '⚠'

            # Construir el texto del item
            texto_item = f"<b>{escapar_xml(simbolo)} {escapar_xml(titulo)}</b>"
            if descripcion:
                texto_item += f"<br/>&nbsp;&nbsp;&nbsp;{escapar_xml(descripcion)}"

            contenido.append(Paragraph(texto_item, estilo))

        contenido.append(Spacer(1, 5*mm))

    # Fortalezas (si existe - buscar diferentes nombres de columna)
    fortalezas_raw = (
        datos_alumno.get('fortalezas') or
        datos_alumno.get('Fortalezas') or
        datos_alumno.get('FORTALEZAS')
    )
    if fortalezas_raw:
        contenido.append(Paragraph("Fortalezas Detectadas", subtitulo_style))

        # Parsear fortalezas
        fortalezas_parseadas = parsear_fortalezas(fortalezas_raw)

        for fortaleza in fortalezas_parseadas:
            texto_item = f"• {escapar_xml(fortaleza)}"
            contenido.append(Paragraph(texto_item, item_style))

        contenido.append(Spacer(1, 5*mm))

    # Recomendaciones (si existe - buscar diferentes nombres de columna)
    recomendaciones_raw = (
        datos_alumno.get('recomendaciones') or
        datos_alumno.get('Recomendaciones') or
        datos_alumno.get('RECOMENDACIONES')
    )
    if recomendaciones_raw:
        contenido.append(Paragraph("Recomendaciones", subtitulo_style))

        # Parsear recomendaciones
        recomendaciones_parseadas = parsear_recomendaciones(recomendaciones_raw)

        # Mostrar como lista numerada
        for idx, recomendacion in enumerate(recomendaciones_parseadas, 1):
            texto_item = f"{idx}. {escapar_xml(recomendacion)}"
            contenido.append(Paragraph(texto_item, item_style))

    # Pie de página con fecha
    contenido.append(Spacer(1, 10*mm))
    fecha_actual = datetime.now().strftime("%d/%m/%Y")
    pie_style = ParagraphStyle(
        'Pie',
        parent=styles['Normal'],
        fontSize=9,
        textColor=colors.HexColor('#6b7280'),
        alignment=TA_CENTER
    )
    contenido.append(Paragraph(fecha_actual, pie_style))

    # Generar PDF
    doc.build(contenido)
    print(f"[OK] PDF generado: {nombre_archivo}")

def procesar_excel(ruta_excel):
    """
    Lee el Excel y genera un PDF por cada fila (alumno)

    Args:
        ruta_excel: Ruta al archivo Excel
    """
    print(f"\n[*] Leyendo archivo: {ruta_excel}")

    # Cargar workbook
    wb = load_workbook(ruta_excel)
    ws = wb.active

    # Obtener encabezados (primera fila)
    encabezados = []
    for cell in ws[1]:
        encabezados.append(cell.value)

    print(f"[*] Columnas encontradas: {', '.join([str(e) for e in encabezados if e])}")

    # Crear carpeta de destino
    directorio_base = os.path.dirname(ruta_excel)
    carpeta_destino = os.path.join(directorio_base, "devolucion")

    if not os.path.exists(carpeta_destino):
        os.makedirs(carpeta_destino)
        print(f"[*] Carpeta creada: {carpeta_destino}")
    else:
        print(f"[*] Usando carpeta existente: {carpeta_destino}")

    # Procesar cada fila (saltar encabezado)
    total_filas = ws.max_row - 1
    print(f"\n[*] Procesando {total_filas} alumno(s)...\n")

    pdfs_generados = 0
    for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=1):
        # Crear diccionario con los datos del alumno
        datos_alumno = {}
        for i, valor in enumerate(row):
            if i < len(encabezados) and encabezados[i]:
                datos_alumno[encabezados[i]] = valor

        # Verificar que tenga al menos el nombre del alumno (buscar diferentes nombres de columna)
        alumno_nombre = (
            datos_alumno.get('alumno') or
            datos_alumno.get('Alumno') or
            datos_alumno.get('ALUMNO')
        )

        if alumno_nombre:
            try:
                crear_pdf_alumno(datos_alumno, carpeta_destino)
                pdfs_generados += 1
            except Exception as e:
                print(f"[X] Error al generar PDF para {alumno_nombre}: {e}")
        else:
            print(f"[!]  Fila {idx + 1} sin nombre de alumno, omitiendo...")

    print(f"\n[OK] Proceso completado: {pdfs_generados}/{total_filas} PDFs generados")
    print(f"[*] Los archivos se encuentran en: {carpeta_destino}")

def main():
    """Función principal"""
    print("=" * 60)
    print("   GENERADOR DE PDFs DE DEVOLUCIÓN DE CORRECCIONES")
    print("=" * 60)

    # Buscar archivo Excel en el directorio actual
    directorio_actual = os.path.dirname(os.path.abspath(__file__))
    archivos_excel = [f for f in os.listdir(directorio_actual) if f.endswith('.xlsx')]

    if not archivos_excel:
        print("\n[X] No se encontraron archivos Excel (.xlsx) en el directorio")
        return

    if len(archivos_excel) == 1:
        archivo_excel = archivos_excel[0]
        print(f"\n[*] Archivo encontrado: {archivo_excel}")
    else:
        print("\n[*] Archivos Excel encontrados:")
        for i, archivo in enumerate(archivos_excel, 1):
            print(f"   {i}. {archivo}")

        seleccion = input(f"\nSelecciona el número del archivo (1-{len(archivos_excel)}): ")
        try:
            idx = int(seleccion) - 1
            if 0 <= idx < len(archivos_excel):
                archivo_excel = archivos_excel[idx]
            else:
                print("[X] Selección inválida")
                return
        except ValueError:
            print("[X] Entrada inválida")
            return

    ruta_excel = os.path.join(directorio_actual, archivo_excel)

    # Procesar Excel
    try:
        procesar_excel(ruta_excel)
    except Exception as e:
        print(f"\n[X] Error al procesar el archivo: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()
