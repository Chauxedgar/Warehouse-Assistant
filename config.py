import os

# Herramienta externa para descompresión RAR si existe
RUTA_UNRAR = r"C:\Program Files\WinRAR\UnRAR.exe"
HAY_UNRAR = os.path.exists(RUTA_UNRAR)

NOMBRE_HISTORIAL = ".historial_movimientos.json"
NOMBRE_REPORTE_EXCEL = "Resumen_Organizacion.xlsx"
MODELO_GEMINI = "gemini-3.8-flash"

# Carpetas que conviene omitir al recorrer subcarpetas
CARPETAS_EXCLUIDAS = {
    ".git",
    "__pycache__",
    "venv",
    ".venv",
    "node_modules",
    "$RECYCLE.BIN",
    "System Volume Information",
}