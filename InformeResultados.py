import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, colors
from openpyxl.chart import BarChart, PieChart
from openpyxl.chart.series import DataPoint
from openpyxl.chart.series import Series, SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties 
from openpyxl.chart.reference import Reference
from openpyxl.chart.data_source import NumDataSource
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.text import RichText, Text
from openpyxl.drawing.image import Image
from openpyxl.drawing.text import (Paragraph, ParagraphProperties, CharacterProperties, RichTextProperties)
from io import BytesIO
import os
from datetime import datetime
import pdfplumber
import re
import colorsys

# Datos de desviación estándar para Bogotá y SIPE
DESVIACIONES = {
    "Lectura Crítica": {"Nicolas Esguerra": 10, "Colombia": 10},
    "Matemáticas": {"SanAndres": 12, "Colombia": 13},
    "Ciencias Naturales": {"SanAndres": 11, "Colombia": 11},
    "Ciencias Sociales": {"SanAndres": 13, "Colombia": 12},
    "Inglés": {"SanAndres": 14, "Colombia": 13},
}

def extraer_datos_pdf(path_pdf):
    materias = {}
    materia_actual = None

    with pdfplumber.open(path_pdf) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            lines = text.split('\n')
            for i, line in enumerate(lines):
                match_materia = re.search(r"RESULTADO POR COMPONENTES Y COMPETENCIAS DE (.+):", line, re.IGNORECASE)
                if match_materia:
                    materia_actual = match_materia.group(1).strip().upper()
                    materias[materia_actual] = {"competencias": [], "componentes": []}
                    continue

                if not materia_actual:
                    continue

                line = line.strip()

                if line.startswith("Competencia de"):
                    nombre = line.replace("Competencia de ", "").strip(":. ")
                    promedio = re.search(r"Promedio:\s*([\d.]+)", line)
                    porcentaje = re.search(r"Porcentaje:\s*([\d.]+)", line)
                    prom = float(promedio.group(1)) if promedio else 0
                    porc = float(porcentaje.group(1)) if porcentaje else 0

                    if not porcentaje and i + 1 < len(lines):
                        match = re.search(r"Porcentaje:\s*([\d.]+)", lines[i + 1])
                        if match:
                            porc = float(match.group(1))

                    materias[materia_actual]["competencias"].append({
                        "nombre": nombre,
                        "promedio": prom,
                        "porcentaje": porc
                    })

                elif line.startswith("Componente de"):
                    nombre = line.replace("Componente de ", "").strip(":. ")
                    promedio = re.search(r"Promedio:\s*([\d.]+)", line)
                    porcentaje = re.search(r"Porcentaje:\s*([\d.]+)", line)
                    prom = float(promedio.group(1)) if promedio else 0
                    porc = float(porcentaje.group(1)) if porcentaje else 0

                    if not porcentaje and i + 1 < len(lines):
                        match = re.search(r"Porcentaje:\s*([\d.]+)", lines[i + 1])
                        if match:
                            porc = float(match.group(1))

                    materias[materia_actual]["componentes"].append({
                        "nombre": nombre,
                        "promedio": prom,
                        "porcentaje": porc
                    })

    return materias

def generar_colores(n, base_color="4F81BD"):
    colores = []
    base_r = int(base_color[0:2], 16)/255
    base_g = int(base_color[2:4], 16)/255
    base_b = int(base_color[4:6], 16)/255

    for i in range(n):
        h, l, s = colorsys.rgb_to_hls(base_r, base_g, base_b)
        nuevo_h = (h + i/n) % 1.0
        r, g, b = colorsys.hls_to_rgb(nuevo_h, l, s)
        colores.append("{:02X}{:02X}{:02X}".format(int(r*255), int(g*255), int(b*255)))
    return colores

def insertar_analisis_componentes_y_graficas(ws, materias):
    # Estilos
    materia_title_font = Font(bold=True, size=12, color="FFFFFF")
    header_font = Font(bold=True, color="FFFFFF")
    data_font = Font(size=10)
    
    MATERIA_COLORES = {
        "MATEMÁTICAS": "4F81BD",
        "LECTURA CRÍTICA": "9BBB59",
        "CIENCIAS NATURALES": "F79646",
        "SOCIALES": "8064A2",
        "INGLÉS": "C00000",
    }
    
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )

    fila = 1
    for materia, secciones in materias.items():
        color_materia = MATERIA_COLORES.get(materia.upper(), "4F81BD")
        
        # Título de la materia
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=3)
        cell = ws.cell(row=fila, column=1, value=f"ANÁLISIS DE {materia.upper()}")
        cell.font = materia_title_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill(start_color=color_materia, end_color=color_materia, fill_type="solid")
        cell.border = Border(bottom=Side(style="medium"))
        fila += 1

        # ===== COMPETENCIAS =====
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=3)
        cell = ws.cell(row=fila, column=1, value="COMPETENCIAS")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="left")
        fila += 1

        for col, text in enumerate(["N°", "Competencia", "Promedio", "Porcentaje"], start=1):
            celda = ws.cell(row=fila, column=col, value=text)
            celda.font = header_font
            celda.alignment = Alignment(horizontal="center", vertical="center")  
            celda.fill = PatternFill(start_color=color_materia, end_color=color_materia, fill_type="solid")
            celda.border = thin_border
        fila += 1

        fila_ini = fila
        for i, comp in enumerate(secciones["competencias"], start=1):
            ws.cell(row=fila, column=1, value=i).font = data_font
            ws.cell(row=fila, column=2, value=comp["nombre"]).font = data_font
            ws.cell(row=fila, column=3, value=comp["promedio"]).font = data_font
            ws.cell(row=fila, column=4, value=comp["porcentaje"]).font = data_font
            fila += 1
        fila_fin = fila - 1

        if fila_fin >= fila_ini:
            chart = BarChart()
            chart.type = "bar"
            chart.title = f"Competencias - {materia}"
            chart.y_axis.title = "Porcentaje"
            chart.height = 10
            chart.width = 15
            chart.grouping = "clustered"

            data = Reference(ws, min_col=4, min_row=fila_ini, max_row=fila_fin)
            cats = Reference(ws, min_col=1, min_row=fila_ini, max_row=fila_fin)
            chart.add_data(data, titles_from_data=False)
            chart.set_categories(cats)

            # Colores distintos para cada barra
            colores_barras = generar_colores(fila_fin - fila_ini + 1, base_color=color_materia)
            serie = chart.series[0]
            for i, s in enumerate(serie.dPt):
                s.graphicalProperties.solidFill = colores_barras[i % len(colores_barras)]
                s.dLbls = DataLabelList()
                s.dLbls.showVal = True
                s.dLbls.dLblPos = 'ctr'
                s.dLbls.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=1000, b=True)))])

            ws.add_chart(chart, f"F{fila_ini}")

        fila += 2

        # ===== COMPONENTES =====
        ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=4)
        cell = ws.cell(row=fila, column=1, value="COMPONENTES")
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="left")
        fila += 1

        for col, text in enumerate(["N°", "Componente", "Promedio", "Porcentaje"], start=1):
            celda = ws.cell(row=fila, column=col, value=text)
            celda.font = header_font
            celda.alignment = Alignment(horizontal="center", vertical="center")  
            celda.fill = PatternFill(start_color=color_materia, end_color=color_materia, fill_type="solid")
            celda.border = thin_border
        fila += 1

        fila_ini = fila
        for i, compo in enumerate(secciones["componentes"], start=1):
            ws.cell(row=fila, column=1, value=i).font = data_font
            ws.cell(row=fila, column=2, value=compo["nombre"]).font = data_font
            ws.cell(row=fila, column=3, value=compo["promedio"]).font = data_font
            ws.cell(row=fila, column=4, value=compo["porcentaje"]).font = data_font
            fila += 1
        fila_fin = fila - 1

        if fila_fin >= fila_ini:
            chart = BarChart()
            chart.type = "bar"
            chart.title = f"Componentes - {materia}"
            chart.y_axis.title = "Porcentaje"
            chart.height = 12
            chart.width = 18
            chart.grouping = "clustered"

            data = Reference(ws, min_col=4, min_row=fila_ini, max_row=fila_fin)
            cats = Reference(ws, min_col=1, min_row=fila_ini, max_row=fila_fin)
            chart.add_data(data, titles_from_data=False)
            chart.set_categories(cats)

            colores_barras = generar_colores(fila_fin-fila_ini+1, base_color=color_materia)
            serie = chart.series[0]
            for i, s in enumerate(serie.dPt):
                s.graphicalProperties.solidFill = colores_barras[i % len(colores_barras)]
                s.dLbls = DataLabelList()
                s.dLbls.showVal = True
                s.dLbls.dLblPos = 'ctr'
                s.dLbls.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=1000, b=True)))])

            ws.add_chart(chart, f"M{fila_ini - 15 if fila_ini > 15 else fila_ini}")

        fila += 4


def validar_datos(df):
    """Valida que los datos sean numéricos y no contengan valores nulos"""
    columnas_numericas = [
        "Puntaje Total",
        "Lectura Crítica",
        "Matemáticas",
        "Ciencias Naturales",
        "Sociales",
        "Inglés",
    ]

    for col in columnas_numericas:
        if col not in df.columns:
            continue

        df[col] = pd.to_numeric(df[col], errors="coerce")

        if df[col].isnull().any():
            print(
                f"Advertencia: La columna '{col}' contiene valores no numéricos que serán tratados como cero"
            )
            df[col] = df[col].fillna(0)

    return df

def generar_analisis_general(df, nombre_colegio):
    promedio_total = df["Puntaje Total"].mean()
    desviacion_total = df["Puntaje Total"].std()
    
    # Determinar colores según niveles
    if promedio_total < 250:
        color_promedio = "C00000"  # Rojo
        mensaje_promedio = "Por debajo del promedio nacional (Alerta Roja)"
    elif 251 <= promedio_total <= 300:
        color_promedio = "FFC000"  # Amarillo
        mensaje_promedio = "Dentro del promedio nacional (Alerta Amarilla)"
    else:
        color_promedio = "00B050"  # Verde
        mensaje_promedio = "Mayor al promedio nacional (Alerta Verde)"
    
    if desviacion_total > 10:
        color_desviacion = "C00000"
        mensaje_desviacion = "Dispersión alta del grupo (Alerta Roja)"
    elif desviacion_total <= 5:
        color_desviacion = "00B050"
        mensaje_desviacion = "Dispersión óptima del grupo (Alerta Verde)"
    else:
        color_desviacion = "FFC000"
        mensaje_desviacion = "Dispersión promedio respecto a la nación (Alerta Amarilla)"
    
    def analizar_area(area):
        promedio_area = df[area].mean()
        if promedio_area < 50:
            return f"{promedio_area:.1f} - Se necesita atención y más concentración en este área."
        else:
            return f"{promedio_area:.1f} - Los promedios obtenidos en el área son óptimos."

    analisis_texto = f"""
    ANÁLISIS GENERAL - {nombre_colegio.upper()}

    RESULTADO GLOBAL:
    - Puntaje promedio: {promedio_total:.1f} → {mensaje_promedio}
    - Desviación estándar: {desviacion_total:.1f} → {mensaje_desviacion}

    TENDENCIAS POR ÁREA:
    - Lectura Crítica: {analizar_area("Lectura Crítica")}
    - Matemáticas: {analizar_area("Matemáticas")}
    - Ciencias Naturales: {analizar_area("Ciencias Naturales")}
    - Sociales: {analizar_area("Sociales")}
    - Inglés: {analizar_area("Inglés")}

    OBSERVACIONES GENERALES:
    - Áreas por debajo de 50 requieren estrategias pedagógicas diferenciadas.
    - La dispersión del grupo es un factor clave para evaluar el trabajo colaborativo y la equidad en los aprendizajes.
    """
    
    return analisis_texto, color_promedio, color_desviacion

def crear_informe_excel(df, nombre_salida="InformeFinal.xlsx"):
    """
    Genera un informe en Excel a partir de un DataFrame.
    
    Parámetros:
        df (pd.DataFrame): DataFrame con los datos a exportar.
        nombre_salida (str): Nombre del archivo Excel de salida.
    """
    try:
        # Guardar el DataFrame en un archivo Excel con openpyxl
        df.to_excel(nombre_salida, index=False, engine="openpyxl")
        print(f"✅ Informe generado correctamente: {nombre_salida}")
    except Exception as e:
        print(f"❌ Error al generar el informe: {e}")


if __name__ == "__main__":
    # Nombre del archivo de entrada (cámbialo por el tuyo)
    archivo_entrada = "InformePuntajes.xlsx"

    # Cargar el Excel en un DataFrame
    df = pd.read_excel(archivo_entrada)

    # Llamar al método pasándole el DataFrame
    crear_informe_excel(df)
    try:
        nombre_salida = "InformeFinal.xlsx"
        # Guardar el DataFrame en un archivo Excel
        df.to_excel(nombre_salida, index=False)
        print(f"✅ Informe generado correctamente: {nombre_salida}")
    except Exception as e:
        print(f"❌ Error al generar el informe: {e}")


if __name__ == "__main__":
    # Nombre del archivo de entrada (cámbialo por el tuyo)
    archivo_entrada = "informePuntajes.xlsx"

    # Cargar el Excel en un DataFrame
    df = pd.read_excel(archivo_entrada)

    # Llamar al método pasándole el DataFrame
    crear_informe_excel(df)
    try:
        with pd.ExcelWriter(nombre_archivo, engine="xlsxwriter") as writer:
            # --------------------------
            # 1. Datos completos
            # --------------------------
            df.to_excel(writer, sheet_name="Datos completos", index=False)
            workbook  = writer.book
            worksheet = writer.sheets["Datos completos"]

            # Formatos
            bold = workbook.add_format({"bold": True})
            title_format = workbook.add_format({
                "bold": True, "font_size": 14, "align": "center", "valign": "vcenter"
            })

            # Ajustar ancho de columnas
            for i, col in enumerate(df.columns):
                max_len = max(df[col].astype(str).map(len).max(), len(col)) + 2
                worksheet.set_column(i, i, max_len)

            # --------------------------
            # 2. Estadísticas descriptivas
            # --------------------------
            hoja_stats = "Estadísticas"
            numeric_cols = df.select_dtypes(include="number").columns

            if len(numeric_cols) > 0:
                stats = df[numeric_cols].agg(["mean", "std"]).T
                stats.rename(columns={"mean": "Promedio", "std": "Desviación estándar"}, inplace=True)
                stats.to_excel(writer, sheet_name=hoja_stats)

                ws_stats = writer.sheets[hoja_stats]
                ws_stats.write(0, 0, "Estadísticas descriptivas", title_format)
                ws_stats.set_row(0, 20)
                for i, col in enumerate(stats.reset_index().columns):
                    max_len = max(stats.reset_index()[col].astype(str).map(len).max(), len(col)) + 2
                    ws_stats.set_column(i, i, max_len)

            # --------------------------
            # 3. Gráficos (ejemplo: histograma de la primera columna numérica)
            # --------------------------
            if len(numeric_cols) > 0:
                chart_sheet = "Gráficos"
                df[numeric_cols].to_excel(writer, sheet_name=chart_sheet, index=False)
                ws_chart = writer.sheets[chart_sheet]

                chart = workbook.add_chart({"type": "column"})
                chart.add_series({
                    "name":       numeric_cols[0],
                    "categories": [chart_sheet, 1, 0, len(df), 0],
                    "values":     [chart_sheet, 1, 0, len(df), 0],
                })
                chart.set_title({"name": f"Distribución de {numeric_cols[0]}"})
                ws_chart.insert_chart("E5", chart)

        print(f"✅ Informe generado correctamente: {nombre_archivo}")

    except Exception as e:
        print(f"❌ Error al crear el informe: {e}")

    try:
        if not os.path.exists("Informepuntajes.xlsx"):
            raise FileNotFoundError(
                "El archivo 'Informepuntajes.xlsx' no se encuentra en el directorio actual."
            )

        df = pd.read_excel("Informepuntajes.xlsx", engine="openpyxl")
        df = validar_datos(df)

        columnas_requeridas = [
            "Puntaje Total",
            "Lectura Crítica",
            "Matemáticas",
            "Ciencias Naturales",
            "Sociales",
            "Inglés",
        ]
        for col in columnas_requeridas:
            if col not in df.columns:
                raise ValueError(
                    f"La columna '{col}' no se encuentra en el archivo."
                )

        nombre_colegio = input("Por favor ingrese el nombre del colegio: ").strip()
        while not nombre_colegio:
            print("El nombre del colegio no puede estar vacío.")
            nombre_colegio = input("Por favor ingrese el nombre del colegio: ").strip()

        UMBRALES = {
            "Puntaje Total": {"N4": 355, "N3": 255, "N2": 180, "N1": 0},
            "Lectura Crítica": {"N4": 71, "N3": 51, "N2": 36, "N1": 0},
            "Matemáticas": {"N4": 71, "N3": 51, "N2": 36, "N1": 0},
            "Ciencias Naturales": {"N4": 71, "N3": 51, "N2": 36, "N1": 0},
            "Sociales": {"N4": 71, "N3": 51, "N2": 36, "N1": 0},
            "Inglés": {"N4": 71, "N3": 51, "N2": 36, "N1": 0},
        }

        wb = openpyxl.Workbook()
        
        # ===== ESTILOS MEJORADOS =====
        # Fuentes
        title_font = Font(bold=True, size=16, color="FFFFFF")
        subtitle_font = Font(bold=True, size=12, color="FFFFFF")
        header_font = Font(bold=True, color="FFFFFF", size=10)
        data_font = Font(size=10)
        analisis_font = Font(size=11, bold=True)  # Negrilla para análisis
        
        # Colores corporativos
        color_primary = "4F81BD"  # Azul principal
        color_secondary = "9BBB59"  # Verde
        color_tertiary = "8064A2"  # Morado
        color_alert_red = "C00000"
        color_alert_yellow = "FFC000"
        color_alert_green = "00B050"
        
        # Rellenos
        title_fill = PatternFill(start_color=color_primary, end_color=color_primary, fill_type="solid")
        subtitle_fill = PatternFill(start_color=color_secondary, end_color=color_secondary, fill_type="solid")
        header_fill = PatternFill(start_color=color_tertiary, end_color=color_tertiary, fill_type="solid")
        
        # Bordes
        thick_border = Border(
            left=Side(style="medium"),
            right=Side(style="medium"),
            top=Side(style="medium"),
            bottom=Side(style="medium")
        )
        thin_border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin")
        )
        
        # Alineaciones
        align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

        # --- HOJA 1: RESUMEN EJECUTIVO ---
        ws_resumen = wb.active
        ws_resumen.title = "Resultados Globales"

        # Ficha Técnica con texto blanco
        ws_resumen.merge_cells("A1:D1")
        cell = ws_resumen['A1']
        cell.value = "FICHA TÉCNICA"
        cell.font = title_font
        cell.fill = title_fill
        cell.alignment = align_center
        cell.border = thick_border

        datos_colegio = {
            "Colegio": nombre_colegio,
            "Ciudad": "Magdalena",
            "Carácter": "Oficial",
            "Convención de Colores": "Verde: Nivel 4 (71-100) - Azul: Nivel 3 (51-70) - Amarillo: Nivel 2 (36-50) - Rojo: Nivel 1 (0-35)",
            "Número de Estudiantes": len(df),
            "Tipo de Simulacro": "Básico",
            "Fecha de Aplicación": datetime.now().strftime("%Y-%m-%d"),
        }

        # Ajuste de columnas
        ws_resumen.column_dimensions["A"].width = 25
        ws_resumen.column_dimensions["B"].width = 80
        ws_resumen.column_dimensions["C"].width = 5
        ws_resumen.column_dimensions["D"].width = 5

        # Estilo alineado
        row = 3
        for key, value in datos_colegio.items():
            ws_resumen.merge_cells(f"B{row}:D{row}")  # Permite texto largo

            celda_key = ws_resumen[f"A{row}"]
            celda_val = ws_resumen[f"B{row}"]

            # Estilo para columna A (clave)
            celda_key.value = key
            celda_key.font = Font(bold=True, color="FFFFFF")  # Texto blanco
            celda_key.alignment = align_center
            celda_key.fill = header_fill
            celda_key.border = thin_border

            # Estilo para columna B (valor)
            if key == "Convención de Colores":
                texto = str(value)
                # No hay rich text, pero resaltamos por palabra clave
                colores = {
                    "Verde": "008000",     # Verde
                    "Azul": "0070C0",      # Azul
                    "Amarillo": "FFD700",  # Amarillo
                    "Rojo": "FF0000"       # Rojo
                }

                # Texto formateado (fallback sin color real)
                for palabra, hex_color in colores.items():
                    if palabra in texto:
                        texto = texto.replace(palabra, f"{palabra.upper()}")  # Se verá en mayúscula como énfasis

                celda_val.value = texto
            else:
                celda_val.value = str(value)

            celda_val.font = Font()
            celda_val.alignment = align_center
            celda_val.fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            celda_val.border = thin_border

            row += 1

        # 2. RESULTADOS GLOBALES
        titulo_resultados_row = row + 2
        headers = list(df.columns)
        
        # Título de la sección
        ws_resumen.merge_cells(f"A{titulo_resultados_row}:{openpyxl.utils.get_column_letter(len(headers))}{titulo_resultados_row}")
        cell = ws_resumen[f'A{titulo_resultados_row}']
        cell.value = f"RESULTADOS GLOBALES - {nombre_colegio.upper()}"
        cell.font = title_font
        cell.fill = title_fill
        cell.alignment = align_center
        cell.border = thick_border

        # Subtítulo con información resumida
        ws_resumen.merge_cells(f"A{titulo_resultados_row+1}:{openpyxl.utils.get_column_letter(len(headers))}{titulo_resultados_row+1}")
        cell = ws_resumen[f'A{titulo_resultados_row+1}']
        cell.value = f"Total estudiantes: {len(df)} | Fecha: {datetime.now().strftime('%d/%m/%Y')}"
        cell.font = subtitle_font
        cell.fill = subtitle_fill
        cell.alignment = align_center
        cell.border = Border(bottom=Side(style="thin"))

        # Tabla de resultados (encabezado)
        start_row = titulo_resultados_row + 2
        for col_num, header in enumerate(headers, 1):
            col_letter = openpyxl.utils.get_column_letter(col_num)
            ws_resumen.column_dimensions[col_letter].width = max(len(header) + 2, 15)
            
            cell = ws_resumen.cell(row=start_row, column=col_num, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = align_center
            cell.border = thin_border

        # Datos de estudiantes
        for r_idx, row_data in enumerate(df.values, start=start_row + 1):
            for c_idx, cell_value in enumerate(row_data, 1):
                celda = ws_resumen.cell(row=r_idx, column=c_idx, value=cell_value)
                celda.border = thin_border
                celda.alignment = align_center
                celda.font = data_font

        # ESTADÍSTICAS
        stats_row = r_idx + 2
        ws_resumen.merge_cells(f"A{stats_row}:B{stats_row}")
        cell = ws_resumen[f'A{stats_row}']
        cell.value = "ESTADÍSTICAS"
        cell.font = Font(bold=True, size=12)
        cell.fill = PatternFill(start_color="D3DEF1", end_color="D3DEF1", fill_type="solid")
        cell.alignment = align_center
        cell.border = thin_border

        # Etiquetas: Promedios y Desviación estándar
        ws_resumen.merge_cells(f"A{stats_row+1}:B{stats_row+1}")
        cell_prom = ws_resumen[f"A{stats_row+1}"]
        cell_prom.value = "Promedios:"
        cell_prom.font = Font(bold=True)
        cell_prom.alignment = align_center
        cell_prom.border = thin_border

        ws_resumen.merge_cells(f"A{stats_row+2}:B{stats_row+2}")
        cell_std = ws_resumen[f"A{stats_row+2}"]
        cell_std.value = "Desviación Estándar:"
        cell_std.font = Font(bold=True)
        cell_std.alignment = align_center
        cell_std.border = thin_border

        # Valores de estadísticas por columna
        columnas_numericas = [
            col for col in df.columns if col not in [
                "Documento", "Primer Apellido", "Segundo Apellido",
                "Primer Nombre", "Segundo Nombre", "Puesto"
            ]
        ]
        
        for c_idx, col_name in enumerate(columnas_numericas, 3):
            col_letter = openpyxl.utils.get_column_letter(c_idx)

            # Título de la columna
            cell = ws_resumen[f"{col_letter}{stats_row}"]
            cell.value = col_name
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="D3DEF1", end_color="D3DEF1", fill_type="solid")
            cell.alignment = align_center
            cell.border = thin_border

            # Promedio
            promedio = df[col_name].mean()
            cell = ws_resumen.cell(row=stats_row + 1, column=c_idx, value=promedio)
            cell.alignment = align_center
            cell.border = thin_border
            cell.font = data_font

            # Desviación estándar
            desviacion = df[col_name].std()
            cell = ws_resumen.cell(row=stats_row + 2, column=c_idx, value=desviacion)
            cell.alignment = align_center
            cell.border = thin_border
            cell.font = data_font

        analisis_row = stats_row + 4
        
        # --- Análisis General Dinámico ---
        analisis_texto, color_promedio, color_desviacion = generar_analisis_general(df, nombre_colegio)
        
        try:
            # Estilo de la celda combinada
            analisis_fill = PatternFill(start_color="E8F6F3", end_color="E8F6F3", fill_type="solid")
            analisis_font = Font(size=11, color="333333")

            # Define el rango de celdas combinadas
            merge_range = f"B{analisis_row}:F{analisis_row + 15}"
            ws_resumen.merge_cells(merge_range)

            # Asignar el texto completo del análisis
            cell = ws_resumen[f"B{analisis_row}"]
            cell.value = analisis_texto.strip()
            cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")  # Centrado y alineado al medio
            cell.font = analisis_font
            cell.fill = analisis_fill
            cell.border = thin_border  # Todos los bordes

            # Aplicar bordes a todo el rango combinado
            for r in range(analisis_row, analisis_row + 16):
                for c in ['B', 'C', 'D', 'E', 'F']:
                    ws_resumen[f"{c}{r}"].border = thin_border

            # Ajustar altura de la fila combinada
            for i in range(analisis_row, analisis_row + 16):
                ws_resumen.row_dimensions[i].height = 20

        except Exception as e:
            print(f"ERROR en ANÁLISIS GENERAL (rango {merge_range}): {str(e)}")
            print(f"Fila analisis_row: {analisis_row}")
            raise

        # --- HOJA 2: REFERENTES Y COMPARATIVOS - GRÁFICAS MEJORADAS ---
        ws_comp = wb.create_sheet("Referentes y Comparativos")

        # Configurar anchos de columna
        ws_comp.column_dimensions['A'].width = 25  # Indicador
        ws_comp.column_dimensions['B'].width = 15  # Colegios
        ws_comp.column_dimensions['C'].width = 15  # SanAndres (o Pudi)
        ws_comp.column_dimensions['D'].width = 15  # Colombia
        ws_comp.column_dimensions['E'].width = 15  # Desv. Colegios
        ws_comp.column_dimensions['F'].width = 15  # Desv. SanAndres
        ws_comp.column_dimensions['G'].width = 15  # Desv. Colombia

        # Datos comparativos (dinámicos desde el DataFrame)
        datos_comparativos = [
            [
                "Indicador",
                "Simulacro",
                "Region",
                "Colombia",
                "Desv. Simulacro",
                "Desv. Region",
                "Desv. Colombia",
            ],
            [
                "Puntaje General",
                df["Puntaje Total"].mean(),
                243,  # Ejemplo estático (reemplazar con tus datos)
                260,
                round(df["Puntaje Total"].std(), 2),  # Máximo 2 decimales
                52,
                52,
            ],
            [
                "Lectura Crítica",
                df["Lectura Crítica"].mean(),
                52,
                50,
                round(df["Lectura Crítica"].std(), 2),
                11,
                10,
            ],
            [
                "Matemáticas",
                df["Matemáticas"].mean(),
                47,
                48,
                round(df["Matemáticas"].std(), 2),
                12,
                13,
            ],
            [
                "Ciencias Naturales",
                df["Ciencias Naturales"].mean(),
                47,
                47,
                round(df["Ciencias Naturales"].std(), 2),
                11,
                11,
            ],
            [
                "Ciencias Sociales",
                df["Sociales"].mean(),
                46,
                47,
                round(df["Sociales"].std(), 2),
                13,
                12,
            ],
            [
                "Inglés",
                df["Inglés"].mean(),
                58,
                46,
                round(df["Inglés"].std(), 2),
                14,
                13,
            ],
        ]

        # Escribir datos en la hoja
        for row in datos_comparativos:
            ws_comp.append(row)

        # Aplicar estilos a los encabezados y bordes a toda la tabla
        for r in range(1, len(datos_comparativos) + 1):
            for c in range(1, 8):
                cell = ws_comp.cell(row=r, column=c)
                cell.border = thin_border  # Todos los bordes
                if r == 1:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
                    cell.alignment = Alignment(horizontal="center")

        # --- GRÁFICO 1: COMPARATIVO DE PROMEDIOS (TODAS LAS ÁREAS) ---
        chart_prom = BarChart()
        chart_prom.type = "col"
        chart_prom.title = f"Comparativo de Promedios - {nombre_colegio}"
        chart_prom.y_axis.title = "Puntaje"
        chart_prom.width = 25  # Menos grande
        chart_prom.height = 12  # Menos grande
        chart_prom.grouping = "clustered"

        # Datos: Columnas B (Colegios), C (SanAndres), D (Colombia)
        data_prom = Reference(ws_comp, min_col=2, min_row=1, max_col=4, max_row=7)
        cats_prom = Reference(ws_comp, min_col=1, min_row=2, max_row=7)  # Nombres de áreas

        chart_prom.add_data(data_prom, titles_from_data=True)
        chart_prom.set_categories(cats_prom)

        # Colores de las series (azul, verde, morado)
        colors = ["4F81BD", "9BBB59", "8064A2"]
        for i, serie in enumerate(chart_prom.series):
            serie.graphicalProperties.solidFill = colors[i]

        # Configurar eje Y (rango dinámico)
        chart_prom.y_axis.scaling.min = 0
        chart_prom.y_axis.scaling.max = 350  # Primera versión

        # Posicionar gráfico
        ws_comp.add_chart(chart_prom, "A10")  # Debajo de la tabla

        # --- GRÁFICO 2: COMPARATIVO DE DESVIACIONES (TODAS LAS ÁREAS) ---
        chart_desv = BarChart()
        chart_desv.type = "col"
        chart_desv.title = f"Comparativo de Desviaciones - {nombre_colegio}"
        chart_desv.y_axis.title = "Desviación Estándar"
        chart_desv.width = 25  # Menos grande
        chart_desv.height = 12  # Menos grande
        chart_desv.grouping = "clustered"

        # Datos: Columnas E (Desv. Colegios), F (Desv. SanAndres), G (Desv. Colombia)
        data_desv = Reference(ws_comp, min_col=5, min_row=1, max_col=7, max_row=7)
        cats_desv = Reference(ws_comp, min_col=1, min_row=2, max_row=7)  # Mismas categorías

        chart_desv.add_data(data_desv, titles_from_data=True)
        chart_desv.set_categories(cats_desv)

        # Mismos colores que el gráfico anterior
        for i, serie in enumerate(chart_desv.series):
            serie.graphicalProperties.solidFill = colors[i]

        # Configurar eje Y
        chart_desv.y_axis.scaling.min = 0
        chart_desv.y_axis.scaling.max = 40  # Primera versión

        # Posicionar gráfico debajo de 4 celdas de la primera
        ws_comp.add_chart(chart_desv, "A36")  # A30 +4 = A34 approx

        # --- ANÁLISIS COMPARATIVO ---
        def generar_mensaje_analisis(area, puntaje_colegio, puntaje_bogota, puntaje_sipe):
            diferencia_bogota = puntaje_colegio - puntaje_bogota
            
            if area == "Puntaje General":
                if puntaje_colegio < 250:
                    nivel = "BAJO"
                    fill_style = PatternFill(start_color=color_alert_red, end_color=color_alert_red, fill_type="solid")
                elif 251 <= puntaje_colegio <= 300:
                    nivel = "REGULAR"
                    fill_style = PatternFill(start_color=color_alert_yellow, end_color=color_alert_yellow, fill_type="solid")
                else:
                    nivel = "BUENO"
                    fill_style = PatternFill(start_color=color_alert_green, end_color=color_alert_green, fill_type="solid")
            else:
                if puntaje_colegio < 50:
                    nivel = "BAJO"
                    fill_style = PatternFill(start_color=color_alert_red, end_color=color_alert_red, fill_type="solid")
                elif 50 <= puntaje_colegio < 70:
                    nivel = "REGULAR"
                    fill_style = PatternFill(start_color=color_alert_yellow, end_color=color_alert_yellow, fill_type="solid")
                else:
                    nivel = "BUENO"
                    fill_style = PatternFill(start_color=color_alert_green, end_color=color_alert_green, fill_type="solid")

            mensaje = f"Análisis ({nivel}): Desempeño {'bajo' if nivel == 'BAJO' else 'regular' if nivel == 'REGULAR' else 'bueno'} en {area} con {puntaje_colegio:.1f} puntos. "
            mensaje += f"Está {abs(diferencia_bogota):.1f} puntos por {'debajo' if diferencia_bogota < 0 else 'encima'} del promedio de Bogotá."

            return mensaje, fill_style

        # Añadir análisis para cada área
        chart_start_row = 10  # Fila inicial para los análisis en columna K
        areas_analisis = [
            "Puntaje General",
            "Lectura Crítica",
            "Matemáticas",
            "Ciencias Naturales",
            "Ciencias Sociales",
            "Inglés"
        ]

        analisis_font_bold = Font(name='Calibri', size=11, b=True) 
        for i, area in enumerate(areas_analisis, 1):
            mensaje, fill_style = generar_mensaje_analisis(
                area,
                datos_comparativos[i][1],  # Puntaje Colegios
                datos_comparativos[i][2],  # Puntaje SanAndres
                datos_comparativos[i][3]   # Puntaje Colombia
            )

            ws_comp.merge_cells(f"K{chart_start_row}:N{chart_start_row + 5}")
            ws_comp[f"K{chart_start_row}"] = mensaje
            ws_comp[f"K{chart_start_row}"].font = analisis_font_bold
            ws_comp[f"K{chart_start_row}"].fill = fill_style
            ws_comp[f"K{chart_start_row}"].alignment = Alignment(
                wrapText=True, vertical="top"
            )

            chart_start_row += 7  # Espacio entre análisis

        # --- HOJA 3: DISTRIBUCIÓN POR NIVELES - GRÁFICA MEJORADA ---
        ws_niveles = wb.create_sheet("Distribución por Niveles")

        areas = [
            "Puntaje Total",
            "Lectura Crítica",
            "Matemáticas",
            "Ciencias Naturales",
            "Sociales",
            "Inglés",
        ]
        distribucion = []

        for area in areas:
            n4 = len(df[df[area] >= UMBRALES[area]["N4"]])
            n3 = len(df[(df[area] >= UMBRALES[area]["N3"]) & (df[area] < UMBRALES[area]["N4"])])
            n2 = len(df[(df[area] >= UMBRALES[area]["N2"]) & (df[area] < UMBRALES[area]["N3"])])
            n1 = len(df[df[area] < UMBRALES[area]["N2"]])
            distribucion.append([area, n4, n3, n2, n1])

        # Crear tabla de distribución
        ws_niveles.append(["Área", "Nivel 4", "Nivel 3", "Nivel 2", "Nivel 1"])
        for row in distribucion:
            ws_niveles.append(row)
            
        level_colors = {
            "Nivel 4": "008000",  # Verde
            "Nivel 3": "0000FF",  # Azul
            "Nivel 2": "FFFF00",  # Amarillo
            "Nivel 1": "FF0000",  # Rojo
        }

        # Aplicar estilos a la tabla
        for col in range(1, 6):
            ws_niveles.cell(row=1, column=col).font = header_font
            ws_niveles.cell(row=1, column=col).fill = header_fill
            ws_niveles.cell(row=1, column=col).alignment = align_center
            ws_niveles.cell(row=1, column=col).border = thin_border
            ws_niveles.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 18
            
            if col > 1:
                nivel = ws_niveles.cell(row=1, column=col).value
                if nivel in level_colors:
                    cell.fill = PatternFill(start_color=level_colors[nivel],
                                            end_color=level_colors[nivel],
                                            fill_type="solid")
                else:
                    cell.fill = header_fill

        for row in range(2, len(distribucion) + 2):
            for col in range(1, 6):
                ws_niveles.cell(row=row, column=col).border = thin_border
                if col > 1:  # Alinear números al centro
                    ws_niveles.cell(row=row, column=col).alignment = align_center
                ws_niveles.cell(row=row, column=col).font = data_font

        # Crear gráfico de distribución mejorado
        chart_dist = BarChart()
        chart_dist.type = "col"
        chart_dist.title = f"Distribución por Niveles - {nombre_colegio}"
        chart_dist.y_axis.title = "Cantidad de estudiantes"
        chart_dist.x_axis.title = "Áreas"
        chart_dist.width = 25
        chart_dist.height = 15
        chart_dist.grouping = "clustered"

        # Referencias de datos
        data = Reference(
            ws_niveles,
            min_col=2,
            max_col=5,
            min_row=1,
            max_row=len(distribucion)+1
        )

        cats = Reference(
            ws_niveles,
            min_col=1,
            min_row=2,
            max_row=len(distribucion)+1
        )

        chart_dist.add_data(data, titles_from_data=True)
        chart_dist.set_categories(cats)

        # SOLUCIÓN 1: Configurar tabla de datos (versión compatible)
        # Primero verifica si el atributo existe para mantener compatibilidad
        if hasattr(chart_dist, 'dataTable'):
            chart_dist.showDataTable = True
            chart_dist.dataTable.showHorzBorder = True
            chart_dist.dataTable.showVertBorder = True
            chart_dist.dataTable.showOutline = True
            chart_dist.dataTable.showKeys = True
        else:
            print("Advertencia: La versión de openpyxl no soporta dataTable directamente")

        # SOLUCIÓN 2: Alternativa para mostrar tabla de datos
        # Podemos crear una tabla de datos manual debajo del gráfico
        table_start_cell = f"G{20 + len(distribucion)*2}"  # Ajusta según necesidad
        for i, row in enumerate(distribucion):
            for j, value in enumerate(row):
                ws_niveles[f"{chr(71+j)}{20+i}"] = value

        # Configurar colores y etiquetas
        colors = ["008000", "0000FF", "FFFF00", "FF0000"]
        for j, serie in enumerate(chart_dist.series):
            serie.graphicalProperties.solidFill = colors[j]
            
            # Configurar etiquetas CENTRADAS
            serie.dLbls = DataLabelList()
            serie.dLbls.showVal = True
            serie.dLbls.showSerName = False
            serie.dLbls.showCatName = False
            serie.dLbls.showPercent = False
            serie.dLbls.showLeaderLines = False
            
            # POSICIÓN CORREGIDA (centro de la barra)
            serie.dLbls.dLblPos = 'outEnd'  # 'ctr' = centro, 'inEnd' = dentro al final
            
            # Formato de texto mejorado
            serie.dLbls.txPr = RichText(
                p=[Paragraph(
                    pPr=ParagraphProperties(
                        defRPr=CharacterProperties(sz=1000, b=True)  # 10pt, negrita
                    )
                )]
            )

        # Posicionar gráfico
        ws_niveles.add_chart(chart_dist, "G2")

        # --- HOJA 4: ANALISIS DE COMPONENTES Y COMPETENCIAS ---
        ws_rec = wb.create_sheet("Comp y Competencias")
        
        # Configurar anchos de columna
        ws_rec.column_dimensions['A'].width = 50  # Competencia/Componente
        ws_rec.column_dimensions['B'].width = 15  # Promedio
        ws_rec.column_dimensions['C'].width = 15  # Porcentaje
        
        ruta_pdf = "INFORME RESULTADOS.pdf"
        materias_pdf = extraer_datos_pdf(ruta_pdf)
        insertar_analisis_componentes_y_graficas(ws_rec, materias_pdf)

        # Guardar archivo
        nombre_archivo = f"Informe_Resultados_{nombre_colegio.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        wb.save(nombre_archivo)
        print(f"\nInforme generado exitosamente: {nombre_archivo}")

        if os.name == "nt":
            os.startfile(nombre_archivo)

    except Exception as e:
        print("\n" + "="*50)
        print("ERROR DETALLADO:")
        print(f"Tipo de error: {type(e).__name__}")
        print(f"Mensaje: {str(e)}")
        print("\nVARIABLES RELEVANTES EN EL MOMENTO DEL ERROR:")
        print(f"Nombre colegio: {nombre_colegio}")
        print(f"Fila stats_row: {stats_row if 'stats_row' in locals() else 'N/A'}")
        print(f"Fila analisis_row: {analisis_row if 'analisis_row' in locals() else 'N/A'}")
        print("="*50 + "\n")
        print(f"\nError: {str(e)}")
        with open("error_log.txt", "a") as f:
            f.write(f"{datetime.now()}: {str(e)}\n")
        raise

if __name__ == "__main__":
    crear_informe_excel()