from datetime import datetime
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from models import PlanOrganizacion
from config import NOMBRE_REPORTE_EXCEL

def generar_reporte_excel(directorio_fuente: Path, plan: PlanOrganizacion, nombre_excel: str = NOMBRE_REPORTE_EXCEL) -> Path:
    wb = Workbook()
    
    fuente_titulo = Font(name="Calibri", size=14, bold=True, color="1F497D")
    fuente_encabezado = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    relleno_encabezado = PatternFill(start_color="2B579A", end_color="2B579A", fill_type="solid")
    borde_fino = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    alineacion_centro = Alignment(horizontal="center", vertical="center")
    alineacion_izq = Alignment(horizontal="left", vertical="center")
    alineacion_der = Alignment(horizontal="right", vertical="center")

    # HOJA 1: RESUMEN POR CARPETAS
    ws_resumen = wb.active
    ws_resumen.title = "Resumen por Carpetas"

    ws_resumen["A1"] = f"Reporte de Organización: {directorio_fuente.name}"
    ws_resumen["A1"].font = fuente_titulo
    ws_resumen["A2"] = f"Fecha de generación: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws_resumen["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    for col_num, enc in enumerate(["Carpeta Destino", "Cantidad de Archivos"], 1):
        celda = ws_resumen.cell(row=4, column=col_num, value=enc)
        celda.font = fuente_encabezado
        celda.fill = relleno_encabezado
        celda.alignment = alineacion_centro

    conteo = {}
    for accion in plan.acciones:
        conteo[accion.carpeta_destino] = conteo.get(accion.carpeta_destino, 0) + 1

    fila = 5
    for carpeta, total in sorted(conteo.items()):
        ws_resumen.cell(row=fila, column=1, value=carpeta).alignment = alineacion_izq
        ws_resumen.cell(row=fila, column=2, value=total).alignment = alineacion_centro
        for c in (1, 2):
            ws_resumen.cell(row=fila, column=c).border = borde_fino
        fila += 1

    ws_resumen.cell(row=fila, column=1, value="Total Archivos Organizados").font = Font(bold=True)
    ws_resumen.cell(row=fila, column=2, value=len(plan.acciones)).font = Font(bold=True)
    ws_resumen.cell(row=fila, column=2).alignment = alineacion_centro

    # HOJA 2: DETALLE COMPLETO
    ws_detalle = wb.create_sheet(title="Detalle de Archivos")
    encabezados_detalle = [
        "Nombre del Archivo", "Carpeta Destino", "Extensión", 
        "Tamaño (KB)", "Última Modificación", "Motivo de Clasificación"
    ]
    
    for col_num, enc in enumerate(encabezados_detalle, 1):
        celda = ws_detalle.cell(row=1, column=col_num, value=enc)
        celda.font = fuente_encabezado
        celda.fill = relleno_encabezado
        celda.alignment = alineacion_centro

    fila_detalle = 2
    for accion in plan.acciones:
        ruta = directorio_fuente / accion.nombre_archivo
        if ruta.exists():
            st = ruta.stat()
            tamano_kb = round(st.st_size / 1024, 2)
            fecha_mod = datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        else:
            tamano_kb, fecha_mod = 0.0, "Desconocida"

        ws_detalle.cell(row=fila_detalle, column=1, value=accion.nombre_archivo).alignment = alineacion_izq
        ws_detalle.cell(row=fila_detalle, column=2, value=accion.carpeta_destino).alignment = alineacion_izq
        ws_detalle.cell(row=fila_detalle, column=3, value=ruta.suffix.lower() or "Sin ext").alignment = alineacion_centro
        ws_detalle.cell(row=fila_detalle, column=4, value=tamano_kb).alignment = alineacion_der
        ws_detalle.cell(row=fila_detalle, column=5, value=fecha_mod).alignment = alineacion_centro
        ws_detalle.cell(row=fila_detalle, column=6, value=accion.motivo).alignment = alineacion_izq

        for c in range(1, 7):
            ws_detalle.cell(row=fila_detalle, column=c).border = borde_fino
        fila_detalle += 1

    for ws in (ws_resumen, ws_detalle):
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = max(max_len + 4, 12)

    ruta_salida = directorio_fuente / nombre_excel
    wb.save(str(ruta_salida))
    return ruta_salida