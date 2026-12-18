import os
import time
from pathlib import Path
from google import genai
from google.genai import types
from google.genai.errors import ServerError

from config import CARPETAS_EXCLUIDAS, MODELO_GEMINI
from models import PlanOrganizacion
from inspectors import obtener_muestra_archivo

def _es_ruta_excluida(ruta_relativa: Path) -> bool:
    return any(parte in CARPETAS_EXCLUIDAS for parte in ruta_relativa.parts)


def pedir_plan_a_la_ia(directorio_fuente: Path, recursivo: bool = False) -> PlanOrganizacion:
    api_key = os.environ.get("GEMINI_API_KEY")
    cliente = genai.Client(api_key=api_key)

    candidatos = directorio_fuente.rglob("*") if recursivo else directorio_fuente.iterdir()
    lista_archivos = []

    for item in candidatos:
        if not item.is_file():
            continue

        ruta_rel = item.relative_to(directorio_fuente)
        if recursivo and _es_ruta_excluida(ruta_rel):
            continue

        if item.name.startswith(".") or item.name.endswith(".xlsx"):
            continue

        identificador = ruta_rel.as_posix()
        print(f"Examinando: {identificador}")
        muestra = obtener_muestra_archivo(item, cliente)
        lista_archivos.append(
            f"- Archivo: {identificador}\n  Extensión: {item.suffix}\n  Contexto: {muestra}\n"
        )

    if not lista_archivos:
        return PlanOrganizacion(acciones=[])

    print("\nConsultando a la IA para armar el plan...")

    prompt = f"""
    Eres un asistente organizador de sistemas de archivos.
    A continuación tienes una lista de archivos con sus rutas relativas, extensiones y detalles.
    Devuelve en 'nombre_archivo' EXACTAMENTE el valor del campo 'Archivo' indicado en cada entrada.
    Sugiéreme una carpeta lógica de destino para cada uno.

    Archivos:
    {''.join(lista_archivos)}
    """

    config = types.GenerateContentConfig(
        response_mime_type="application/json",
        response_schema=PlanOrganizacion,
        temperature=0.1,
    )

    max_intentos = 3
    for intento in range(1, max_intentos + 1):
        try:
            print(f"Enviando solicitud a {MODELO_GEMINI} (intento {intento}/{max_intentos})...")
            respuesta = cliente.models.generate_content(
                model=MODELO_GEMINI,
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