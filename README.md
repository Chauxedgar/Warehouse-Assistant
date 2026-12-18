# Warehouse-Assistant

Solución inteligente de gestión documental impulsada por Inteligencia Artificial, diseñada para optimizar la administración de archivos dentro de entornos corporativos y locales. El sistema permite organizar carpetas de forma asistida, generar reportes auditables en Excel, revertir cambios con seguridad, localizar documentos mediante lenguaje natural sin conocer su ubicación exacta y lanzarse en Windows como un programa de escritorio.

## Características principales

* **Clasificación multimodal con IA:** Analiza contenido textual (`.txt`, `.md`, `.csv`, `.json`, `.py`, `.html`, `.dart`, `.sql`), documentos PDF (`pypdf`), Word (`python-docx`), imágenes reducidas con descripción visual de Gemini y listados internos de comprimidos (`.zip`, `.7z`, `.rar` con soporte opcional para `UnRAR.exe`), con respaldo en nombre y extensión cuando no hay extractor específico.
* **Alcance configurable (primer nivel o recursivo):** Por defecto opera sobre el primer nivel de la carpeta seleccionada y ofrece un checkbox explícito para recorrer subcarpetas hasta el último nivel, omitiendo carpetas técnicas o de entornos configuradas en `CARPETAS_EXCLUIDAS`.
* **Búsqueda por descripción en lenguaje natural (`finder.py`):** Pestaña dedicada a ubicar archivos a partir de lo que el usuario recuerda de su contenido, tema o aspecto visual, devolviendo ruta relativa, carpeta contenedora, ruta completa, nivel de confianza y motivo sin mover archivos.
* **Reportes Excel de doble hoja (`reporter.py`):** Genera `Resumen_Organizacion.xlsx` con métricas consolidadas y detalle de movimientos (incluyendo tamaños y fechas de última modificación).
* **Auditoría y rollback (`file_ops.py`):** Registra cada movimiento en `.historial_movimientos.json` con rutas resueltas y permite restaurar los archivos a su ubicación original, limpiando subcarpetas vacías anidadas de forma segura.
* **Interfaz web y selector nativo de Windows (`app.py`):** Interfaz en Streamlit con selector de carpetas mediante `tkinter`, vista previa de archivos, revisión del plan antes de ejecutar y zona de reversión.
* **Lanzador de escritorio para Windows (`iniciar_organizador.bat` + `.lnk`):** Muestra un aviso de inicio, espera a que el puerto `8501` responda `200` antes de abrir el navegador (evitando pantallas en blanco al arrancar), muestra logs/errores en la misma ventana y detiene el árbol de procesos de Streamlit al cerrar la consola.

## Arquitectura del proyecto

```text
organizador_ia/
├── app.py                  # Interfaz web en Streamlit (Organizar y Buscar por descripción)
├── main.py                 # Punto de entrada alternativo por consola
├── agent.py                # Recorrido de archivos, reintentos ante 503 y solicitud de plan a Gemini
├── finder.py               # Búsqueda semántica por descripción en lenguaje natural
├── inspectors.py           # Extractores por formato (texto, PDF, DOCX, imágenes, ZIP/7z/RAR)
├── file_ops.py             # Ejecución de movimientos, historial JSON, colisiones y rollback
├── reporter.py             # Generación de reportes Excel (.xlsx)
├── models.py               # Esquemas Pydantic (PlanOrganizacion, ResultadoBusqueda, etc.)
├── config.py               # Modelo Gemini, rutas de historial/reporte, UnRAR y exclusiones
├── iniciar_organizador.bat # Lanzador Windows con espera de puerto, logs y cierre limpio
├── manual_de_usuario.md    # Guía de uso para usuarios no técnicos
└── .gitignore              # Exclusiones de entorno, cachés, reportes, historial y pruebas
