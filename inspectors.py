import io
import zipfile
from pathlib import Path
import docx
import pypdf
import py7zr
import rarfile
from PIL import Image
from google import genai
from google.genai import types

from config import HAY_UNRAR, RUTA_UNRAR, MODELO_GEMINI

if HAY_UNRAR:
    rarfile.UNRAR_TOOL = RUTA_UNRAR

def describir_imagen_con_ia(cliente: genai.Client, ruta_imagen: Path) -> str:
    try:
        with Image.open(ruta_imagen) as img:
            img.thumbnail((800, 800))
            buffer = io.BytesIO()
            img.convert("RGB").save(buffer, format="JPEG")
            datos_imagen = buffer.getvalue()

        resultado = cliente.models.generate_content(
            model=MODELO_GEMINI,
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