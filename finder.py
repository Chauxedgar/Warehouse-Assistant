import os
import time
from pathlib import Path
from google import genai
from google.genai import types
from google.genai.errors import ServerError

from config import CARPETAS_EXCLUIDAS, MODELO_GEMINI
from inspectors import obtener_muestra_archivo
from models import ResultadoBusqueda


def _es_ruta_excluida(ruta_relativa: Path) -> bool:
    return any(parte in CARPETAS_EXCLUIDAS for parte in ruta_relativa.parts)


def buscar_archivo_por_descripcion(
    directorio_fuente: Path,
    descripcion: str,
    recursivo: bool = True,
    max_archivos: int = 80,
) -> ResultadoBusqueda:
    """Busca archivos que coincidan con una descripción en lenguaje natural."""
    descripcion_limpia = descripcion.strip()
    if not descripcion_limpia:
        return ResultadoBusqueda(resultados=[])

    api_key = os.environ.get("GEMINI_API_KEY")
    cliente = genai.Client(api_key=api_key)

    candidatos = directorio_fuente.rglob("*") if recursivo else directorio_fuente.iterdir()
    fichas_archivos = []

    for item in candidatos:
        if not item.is_file():
            continue

        ruta_rel = item.relative_to(directorio_fuente)
        if recursivo and _es_ruta_excluida(ruta_rel):
            continue

        if item.name.startswith(".") or item.name.endswith(".xlsx"):
            continue

        identificador = ruta_rel.as_posix()
        carpeta = ruta_rel.parent.as_posix() if ruta_rel.parent.as_posix() != "." else "(Raíz)"
        muestra = obtener_muestra_archivo(item, cliente, max_caracteres=250)

        fichas_archivos.append(
            f"- Ruta: {identificador}\n"
            f"  Carpeta: {carpeta}\n"
            f"  Extensión: {item.suffix}\n"
            f"  Contexto: {muestra}\n"
        )

        if len(fichas_archivos) >= max_archivos:
            break

    if not fichas_archivos:
        return ResultadoBusqueda(resultados=[])

    prompt = f"""
    Eres un asistente de localización de archivos en un PC.
    El usuario está buscando un archivo con esta descripción:
    "{descripcion_limpia}"

    Revisa la siguiente lista de archivos disponibles y devuelve los que mejor coincidan,
    ordenados de mayor a menor relevancia. Si ninguno encaja bien, devuelve una lista vacía.
    Usa exactamente los valores de 'Ruta' y 'Carpeta' que aparecen en el listado.

    Archivos disponibles:
    {''.join(fichas_archivos)}
    """

    config = types.GenerateContentConfig(
        response_mime_type="application/json",
        response_schema=ResultadoBusqueda,
        temperature=0.1,
    )

    max_intentos = 3
    for intento in range(1, max_intentos + 1):
        try:
            respuesta = cliente.models.generate_content(
                model=MODELO_GEMINI,
                contents=prompt,
                config=config,
            )
            return ResultadoBusqueda.model_validate_json(respuesta.text)
        except ServerError as e:
            if intento < max_intentos and ("503" in str(e) or "high demand" in str(e).lower()):
                time.sleep(intento * 3)
            else:
                raise e