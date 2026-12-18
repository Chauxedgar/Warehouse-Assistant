import json
import shutil
from datetime import datetime
from pathlib import Path

from config import NOMBRE_HISTORIAL
from models import PlanOrganizacion


def aplicar_plan_en_disco(directorio_fuente: Path, plan: PlanOrganizacion) -> list[dict]:
    movimientos_realizados = []
    raiz_resuelta = directorio_fuente.resolve()

    for accion in plan.acciones:
        ruta_origen = directorio_fuente / accion.nombre_archivo
        carpeta_destino = directorio_fuente / accion.carpeta_destino
        carpeta_destino.mkdir(parents=True, exist_ok=True)

        # Conservamos solo el nombre base del archivo en la carpeta destino
        nombre_base = Path(accion.nombre_archivo).name
        ruta_destino = carpeta_destino / nombre_base
        if ruta_destino.exists():
            ruta_destino = carpeta_destino / f"copia_{nombre_base}"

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

    return movimientos_realizados


def deshacer_organizacion(directorio_fuente: Path) -> bool:
    archivo_log = directorio_fuente / NOMBRE_HISTORIAL
    if not archivo_log.exists():
        print(f"\nNo se encontró historial previo en '{directorio_fuente}'.")
        return False

    with open(archivo_log, "r", encoding="utf-8") as f:
        registro = json.load(f)

    movimientos = registro.get("movimientos", [])
    if not movimientos:
        return False

    carpetas_afectadas: set[Path] = set()
    raiz_resuelta = directorio_fuente.resolve()

    for item in movimientos:
        ruta_actual = Path(item["actual"])
        ruta_original = Path(item["original"])

        if ruta_actual.exists():
            carpetas_afectadas.add(ruta_actual.parent.resolve())
            ruta_original.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(ruta_actual), str(ruta_original))
            print(f"Restaurado: {item['nombre']}")

    # Ordenamos de más profunda a menos profunda para limpiar subcarpetas vacías
    for carpeta in sorted(carpetas_afectadas, key=lambda p: len(p.parts), reverse=True):
        if carpeta == raiz_resuelta:
            continue
        try:
            carpeta.rmdir()
            print(f"Carpeta vacía eliminada: {carpeta.name}/")
        except OSError:
            pass

    archivo_log.unlink()
    return True