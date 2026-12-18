import io
import json
import os
import shutil
import time
import zipfile
from datetime import datetime
from pathlib import Path

import docx
from google import genai
from google.genai import types
from google.genai.errors import ServerError
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from PIL import Image
from pydantic import BaseModel, Field
import py7zr
import rarfile

# Configuración opcional para WinRAR si está instalado
RUTA_UNRAR = r"C:\Program Files\WinRAR\UnRAR.exe"
if os.path.exists(RUTA_UNRAR):
    rarfile.UNRAR_TOOL = RUTA_UNRAR

NOMBRE_HISTORIAL = ".historial_movimientos.json"

# ==============================================================================
# 1. ESQUEMAS DE DATOS (PYDANTIC) - DEBEN DEFINIRSE ANTES QUE LAS FUNCIONES
# ==============================================================================
class AccionArchivo(BaseModel):
    nombre_archivo: str = Field(description="Nombre exacto del archivo analizado")
    carpeta_destino: str = Field(description="Nombre de la carpeta de destino")
    motivo: str = Field(description="Breve justificación de la clasificación")

class PlanOrganizacion(BaseModel):
    acciones: list[AccionArchivo]

# ==============================================================================
# 2. GENERADOR DE REPORTES EXCEL
# ==============================================================================
def generar_reporte_excel(directorio_fuente: Path, plan: PlanOrganizacion, nombre_excel: str = "Resumen_Organizacion.xlsx"):
    """Genera un archivo Excel profesional con el resumen y fecha de modificación de los archivos."""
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

    # =============================================================
    # HOJA 1: RESUMEN POR CARPETAS
    # =============================================================
    ws_resumen = wb.active
    ws_resumen.title = "Resumen por Carpetas"

    ws_resumen["A1"] = f"Reporte de Organización: {directorio_fuente.name}"
    ws_resumen["A1"].font = fuente_titulo
    ws_resumen["A2"] = f"Fecha de generación: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws_resumen["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    encabezados_resumen = ["Carpeta Destino", "Cantidad de Archivos"]
    for col_num, enc in enumerate(encabezados_resumen, 1):
        celda = ws_resumen.cell(row=4, column=col_num, value=enc)
        celda.font = fuente_encabezado
        celda.fill = relleno_encabezado
        celda.alignment = alineacion_centro

    conteo_carpetas = {}
    for accion in plan.acciones:
        conteo_carpetas[accion.carpeta_destino] = conteo_carpetas.get(accion.carpeta_destino, 0) + 1

    fila_actual = 5
    for carpeta, total in sorted(conteo_carpetas.items()):
        ws_resumen.cell(row=fila_actual, column=1, value=carpeta).alignment = alineacion_izq
        ws_resumen.cell(row=fila_actual, column=2, value=total).alignment = alineacion_centro
        for col in (1, 2):
            ws_resumen.cell(row=fila_actual, column=col).border = borde_fino
        fila_actual += 1

    ws_resumen.cell(row=fila_actual, column=1, value="Total Archivos Organizados").font = Font(bold=True)
    ws_resumen.cell(row=fila_actual, column=2, value=len(plan.acciones)).font = Font(bold=True)
    ws_resumen.cell(row=fila_actual, column=2).alignment = alineacion_centro

    # =============================================================
    # HOJA 2: DETALLE COMPLETO (INCLUYE ÚLTIMA MODIFICACIÓN)
    # =============================================================
    ws_detalle = wb.create_sheet(title="Detalle de Archivos")
    
    encabezados_detalle = [
        "Nombre del Archivo",
        "Carpeta Destino",
        "Extensión",
        "Tamaño (KB)",
        "Última Modificación",
        "Motivo de Clasificación"
    ]
    for col_num, enc in enumerate(encabezados_detalle, 1):
        celda = ws_detalle.cell(row=1, column=col_num, value=enc)
        celda.font = fuente_encabezado
        celda.fill = relleno_encabezado
        celda.alignment = alineacion_centro

    fila_detalle = 2
    for accion in plan.acciones:
        ruta_archivo = directorio_fuente / accion.nombre_archivo
        
        # Metadatos del archivo
        if ruta_archivo.exists():
            stats = ruta_archivo.stat()
            tamano_kb = round(stats.st_size / 1024, 2)
            # Conversión de timestamp a formato año-mes-día hora:minuto:segundo
            fecha_mod = datetime.fromtimestamp(stats.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
        else:
            tamano_kb = 0.0
            fecha_mod = "Desconocida"

        ext = ruta_archivo.suffix.lower() if ruta_archivo.suffix else "Sin extensión"

        ws_detalle.cell(row=fila_detalle, column=1, value=accion.nombre_archivo).alignment = alineacion_izq
        ws_detalle.cell(row=fila_detalle, column=2, value=accion.carpeta_destino).alignment = alineacion_izq
        ws_detalle.cell(row=fila_detalle, column=3, value=ext).alignment = alineacion_centro
        ws_detalle.cell(row=fila_detalle, column=4, value=tamano_kb).alignment = alineacion_der
        ws_detalle.cell(row=fila_detalle, column=5, value=fecha_mod).alignment = alineacion_centro
        ws_detalle.cell(row=fila_detalle, column=6, value=accion.motivo).alignment = alineacion_izq

        for col in range(1, 7):
            ws_detalle.cell(row=fila_detalle, column=col).border = borde_fino
        fila_detalle += 1

    # Autoajuste automático de anchos de columna
    for ws in (ws_resumen, ws_detalle):
        for col in ws.columns:
            longitud_maxima = max(len(str(cell.value or '')) for cell in col)
            nombre_columna = col[0].column_letter
            ws.column_dimensions[nombre_columna].width = max(longitud_maxima + 4, 12)

    ruta_salida = directorio_fuente / nombre_excel
    wb.save(str(ruta_salida))
    print(f"\n[OK] Reporte Excel generado exitosamente en: '{ruta_salida.name}'")
# ==============================================================================
# 3. INSPECTORES DE ARCHIVOS (IMÁGENES, COMPRIMIDOS, DOCUMENTOS)
# ==============================================================================
def describir_imagen_con_ia(cliente: genai.Client, ruta_imagen: Path) -> str:
    try:
        with Image.open(ruta_imagen) as img:
            img.thumbnail((800, 800))
            buffer = io.BytesIO()
            img.convert("RGB").save(buffer, format="JPEG")
            datos_imagen = buffer.getvalue()

        resultado = cliente.models.generate_content(
            model="gemini-3.8-flash",
            contents=[
                "Describe brevemente en una sola frase qué muestra esta imagen o documento escaneado.",
                types.Part.from_bytes(data=datos_imagen, mime_type="image/jpeg")
            ]
        )
        return f"Descripción visual: {resultado.text.strip()}"
    except Exception as e:
        return f"Imagen no legible ({e})"

def listar_contenido_zip(ruta_zip: Path, max_elementos: int = 6) -> str:
    try:
        with zipfile.ZipFile(ruta_zip, 'r') as zf:
            nombres = [n for n in zf.namelist() if not n.endswith('/') and not n.startswith('__MACOSX')]
            if not nombres:
                return "ZIP vacío."
            total = len(nombres)
            resumen = f"ZIP con {total} archivo(s): {', '.join(nombres[:max_elementos])}"
            if total > max_elementos:
                resumen += f" ... y {total - max_elementos} más."
            return resumen
    except Exception as e:
        return f"Error leyendo ZIP ({e})"

def listar_contenido_7z(ruta_7z: Path, max_elementos: int = 6) -> str:
    try:
        with py7zr.SevenZipFile(ruta_7z, mode='r') as archive:
            nombres = archive.getnames()
            if not nombres:
                return "7z vacío."
            total = len(nombres)
            resumen = f"7z con {total} archivo(s): {', '.join(nombres[:max_elementos])}"
            if total > max_elementos:
                resumen += f" ... y {total - max_elementos} más."
            return resumen
    except Exception as e:
        return f"Error leyendo 7z ({e})"

def listar_contenido_rar(ruta_rar: Path, max_elementos: int = 6) -> str:
    try:
        with rarfile.RarFile(ruta_rar, 'r') as rf:
            nombres = [item.filename for item in rf.infolist() if not item.isdir()]
            if not nombres:
                return "RAR vacío."
            total = len(nombres)
            resumen = f"RAR con {total} archivo(s): {', '.join(nombres[:max_elementos])}"
            if total > max_elementos:
                resumen += f" ... y {total - max_elementos} más."
            return resumen
    except Exception as e:
        return f"Error leyendo RAR ({e})"

def obtener_muestra_archivo(ruta_archivo: Path, cliente: genai.Client, max_caracteres: int = 300) -> str:
    extension = ruta_archivo.suffix.lower()
    try:
        if extension in [".txt", ".md", ".csv", ".json", ".py", ".html", ".dart", ".sql"]:
            with open(ruta_archivo, "r", encoding="utf-8", errors="ignore") as f:
                return f.read(max_caracteres).strip()
        
        elif extension == ".pdf":
            import pypdf
            lector = pypdf.PdfReader(str(ruta_archivo))
            if lector.pages:
                return (lector.pages[0].extract_text() or "")[:max_caracteres].strip()

        elif extension == ".docx":
            doc = docx.Document(str(ruta_archivo))
            parrafos = [p.text for p in doc.paragraphs if p.text.strip()]
            return " ".join(parrafos)[:max_caracteres].strip()

        elif extension in [".jpg", ".jpeg", ".png", ".webp"]:
            return describir_imagen_con_ia(cliente, ruta_archivo)

        elif extension == ".zip":
            return listar_contenido_zip(ruta_archivo)

        elif extension == ".7z":
            return listar_contenido_7z(ruta_archivo)

        elif extension == ".rar":
            return listar_contenido_rar(ruta_archivo)

    except Exception as e:
        return f"No se pudo extraer muestra ({e})"

    return "Archivo binario/desconocido. Clasificar por nombre y extensión."

# ==============================================================================
# 4. CONSULTA A GEMINI CON REINTENTOS
# ==============================================================================
def pedir_plan_a_la_ia(directorio_fuente: Path) -> PlanOrganizacion:
    cliente = genai.Client()
    
    lista_archivos = []
    for item in directorio_fuente.iterdir():
        if item.is_file() and not item.name.startswith(".") and not item.name.endswith(".xlsx"):
            print(f"Examinando: {item.name}")
            muestra = obtener_muestra_archivo(item, cliente)
            lista_archivos.append(
                f"- Archivo: {item.name}\n  Extensión: {item.suffix}\n  Contexto: {muestra}\n"
            )

    if not lista_archivos:
        print("No se encontraron archivos sueltos para organizar en esta carpeta.")
        return PlanOrganizacion(acciones=[])

    print("\nConsultando a la IA para armar el plan...")

    prompt = f"""
    Eres un asistente organizador de sistemas de archivos.
    A continuación tienes una lista de archivos con sus detalles.
    Sugiéreme una carpeta lógica de destino para cada uno.
    
    Archivos:
qw    {''.join(lista_archivos)}
    """

    config = types.GenerateContentConfig(
        response_mime_type="application/json",
        response_schema=PlanOrganizacion,
        temperature=0.1,
    )

    max_intentos = 3
    for intento in range(1, max_intentos + 1):
        try:
            print(f"Enviando solicitud a gemini-3.8-flash (intento {intento}/{max_intentos})...")
            respuesta = cliente.models.generate_content(
                model="gemini-3.8-flash",
                contents=prompt,
                config=config,
            )
            return PlanOrganizacion.model_validate_json(respuesta.text)
        except ServerError as e:
            if intento < max_intentos and ("503" in str(e) or "high demand" in str(e).lower()):
                tiempo_espera = intento * 3
                print(f"Aviso: Servidor ocupado. Reintentando en {tiempo_espera}s...")
                time.sleep(tiempo_espera)
            else:
                raise e

# ==============================================================================
# 5. EJECUCIÓN Y ROLLBACK
# ==============================================================================
def ejecutar_plan(directorio_fuente: Path, plan: PlanOrganizacion):
    if not plan.acciones:
        return

    # Generar el Excel antes de pedir confirmación
    generar_reporte_excel(directorio_fuente, plan)

    print("\n--- PLAN PROPUESTO POR LA IA ---")
    for accion in plan.acciones:
        print(f"• {accion.nombre_archivo} -> [{accion.carpeta_destino}]")
        print(f"  Motivo: {accion.motivo}")

    decision = input("\n¿Deseas aplicar estos movimientos en el disco? (s/n): ").strip().lower()
    if decision != "s":
        print("Operación cancelada. El reporte Excel se conservó para tu consulta.")
        return

    movimientos_realizados = []

    for accion in plan.acciones:
        ruta_origen = directorio_fuente / accion.nombre_archivo
        carpeta_destino = directorio_fuente / accion.carpeta_destino
        carpeta_destino.mkdir(parents=True, exist_ok=True)
        
        ruta_destino = carpeta_destino / accion.nombre_archivo

        if ruta_destino.exists():
            ruta_destino = carpeta_destino / f"copia_{accion.nombre_archivo}"

        if ruta_origen.exists():
            shutil.move(str(ruta_origen), str(ruta_destino))
            print(f"Movido: {accion.nombre_archivo} -> {accion.carpeta_destino}/")
            
            movimientos_realizados.append({
                "original": str(ruta_origen.resolve()),
                "actual": str(ruta_destino.resolve()),
                "nombre": accion.nombre_archivo
            })

    if movimientos_realizados:
        archivo_log = directorio_fuente / NOMBRE_HISTORIAL
        registro = {
            "fecha": datetime.now().isoformat(),
            "movimientos": movimientos_realizados
        }
        with open(archivo_log, "w", encoding="utf-8") as f:
            json.dump(registro, f, indent=2, ensure_ascii=False)
            
        print(f"\n¡Organización completada! Historial guardado para rollback.")

def deshacer_organizacion(directorio_fuente: Path):
    archivo_log = directorio_fuente / NOMBRE_HISTORIAL
    
    if not archivo_log.exists():
        print(f"\nNo se encontró historial previo en '{directorio_fuente}'.")
        return

    with open(archivo_log, "r", encoding="utf-8") as f:
        registro = json.load(f)

    movimientos = registro.get("movimientos", [])
    if not movimientos:
        print("No hay movimientos registrados para revertir.")
        return

    print(f"\nSe encontraron {len(movimientos)} archivo(s) organizados el {registro.get('fecha')}.")
    confirmacion = input("¿Confirmas que deseas revertir todos los archivos a su lugar original? (s/n): ").strip().lower()
    
    if confirmacion != "s":
        print("Reversión cancelada.")
        return

    carpetas_afectadas = set()

    for item in movimientos:
        ruta_actual = Path(item["actual"])
        ruta_original = Path(item["original"])

        if ruta_actual.exists():
            carpetas_afectadas.add(ruta_actual.parent)
            shutil.move(str(ruta_actual), str(ruta_original))
            print(f"Restaurado: {item['nombre']}")
        else:
            print(f"Aviso: No se encontró '{ruta_actual.name}' en su ubicación de destino.")

    for carpeta in carpetas_afectadas:
        try:
            carpeta.rmdir()
            print(f"Carpeta vacía eliminada: {carpeta.name}/")
        except OSError:
            pass

    archivo_log.unlink()
    print("\n¡Rollback completado con éxito!")

# ==============================================================================
# 6. MENÚ PRINCIPAL
# ==============================================================================
if __name__ == "__main__":
    CARPETA_OBJETIVO = Path("./carpeta_de_prueba")
    
    if not CARPETA_OBJETIVO.exists():
        CARPETA_OBJETIVO.mkdir()
        (CARPETA_OBJETIVO / "factura_internet.txt").write_text("Recibo de servicio por $45.")
        (CARPETA_OBJETIVO / "algoritmo.py").write_text("def quicksort(arr): return arr")
        (CARPETA_OBJETIVO / "apuntes_historia.txt").write_text("Resumen de historia.")
        print(f"Se inicializó '{CARPETA_OBJETIVO}' con 3 archivos de prueba.")

    print("\n" + "=" * 45)
    print("      GESTOR DE ARCHIVOS CON IA")
    print("=" * 45)
    print("1. Organizar archivos con IA")
    print("2. Deshacer última organización (Rollback)")
    print("3. Salir")
    
    opcion = input("\nElige una opción (1/2/3): ").strip()
    
    if opcion == "1":
        plan = pedir_plan_a_la_ia(CARPETA_OBJETIVO)
        ejecutar_plan(CARPETA_OBJETIVO, plan)
    elif opcion == "2":
        deshacer_organizacion(CARPETA_OBJETIVO)
    else:
        print("Saliendo del programa.")