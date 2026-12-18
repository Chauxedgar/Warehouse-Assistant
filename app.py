from pathlib import Path
import tkinter as tk
from tkinter import filedialog

import pandas as pd
import streamlit as st

from agent import pedir_plan_a_la_ia
from config import CARPETAS_EXCLUIDAS, NOMBRE_HISTORIAL
from file_ops import aplicar_plan_en_disco, deshacer_organizacion
from finder import buscar_archivo_por_descripcion
from models import PlanOrganizacion, ResultadoBusqueda
from reporter import generar_reporte_excel


def seleccionar_carpeta_windows(ruta_inicial: str = "") -> str:
    root = tk.Tk()
    root.withdraw()
    root.wm_attributes("-topmost", 1)

    directorio_elegido = filedialog.askdirectory(
        title="Selecciona la carpeta que deseas organizar o buscar",
        initialdir=ruta_inicial if Path(ruta_inicial).exists() else str(Path.home())
    )
    root.destroy()
    return directorio_elegido


def _es_ruta_excluida(ruta_relativa: Path) -> bool:
    return any(parte in CARPETAS_EXCLUIDAS for parte in ruta_relativa.parts)


def obtener_archivos_elegibles(directorio: Path, recursivo: bool) -> list[Path]:
    candidatos = directorio.rglob("*") if recursivo else directorio.iterdir()
    encontrados = []
    for item in candidatos:
        if not item.is_file():
            continue
        ruta_rel = item.relative_to(directorio)
        if recursivo and _es_ruta_excluida(ruta_rel):
            continue
        if item.name.startswith(".") or item.name.endswith(".xlsx"):
            continue
        encontrados.append(item)
    return encontrados


st.set_page_config(
    page_title="Organizador Inteligente de Archivos",
    page_icon="📂",
    layout="wide"
)

st.title("📂 Gestor y Buscador de Archivos con IA")
st.caption("Organiza o localiza archivos en carpetas locales mediante análisis multimodal con Gemini.")

if "ruta_seleccionada" not in st.session_state:
    st.session_state.ruta_seleccionada = str(Path("./carpeta_de_prueba").resolve())

if "plan_actual" not in st.session_state:
    st.session_state.plan_actual = None

if "resultados_busqueda" not in st.session_state:
    st.session_state.resultados_busqueda = None

with st.sidebar:
    st.header("⚙️ Configuración")

    if st.button("📁 Examinar carpeta...", use_container_width=True):
        carpeta_desde_dialogo = seleccionar_carpeta_windows(st.session_state.ruta_seleccionada)
        if carpeta_desde_dialogo:
            st.session_state.ruta_seleccionada = str(Path(carpeta_desde_dialogo).resolve())
            st.session_state.plan_actual = None
            st.session_state.resultados_busqueda = None
            st.rerun()

    ruta_input = st.text_input(
        "Ruta del directorio:",
        value=st.session_state.ruta_seleccionada,
        help="Puedes seleccionar con el botón superior o escribirla directamente."
    )
    if ruta_input != st.session_state.ruta_seleccionada:
        st.session_state.ruta_seleccionada = ruta_input
        st.session_state.plan_actual = None
        st.session_state.resultados_busqueda = None

    directorio_fuente = Path(st.session_state.ruta_seleccionada)
    carpeta_valida = directorio_fuente.exists() and directorio_fuente.is_dir()

    if not carpeta_valida:
        st.error("⚠️ La ruta no existe o no corresponde a una carpeta.")
    else:
        st.success("Directorio listo para inspección.")

    st.divider()
    st.subheader("Alcance de Búsqueda")

    modo_recursivo = st.checkbox(
        "Buscar / organizar hasta el último nivel (subcarpetas)",
        value=False,
        help="Si está desactivado, solo revisa el primer nivel de la carpeta."
    )

    if carpeta_valida and modo_recursivo and directorio_fuente.name.lower() in {"documents", "documentos"}:
        st.warning(
            "Estás apuntando a **Documentos** en modo recursivo. Revisa bien antes de aplicar movimientos."
        )

    st.divider()
    st.subheader("Zona de Reversión")

    archivo_historial = directorio_fuente / NOMBRE_HISTORIAL if carpeta_valida else None
    tiene_historial = archivo_historial and archivo_historial.exists()

    if st.button("⏪ Deshacer última organización", disabled=not tiene_historial, use_container_width=True):
        with st.spinner("Restaurando archivos a sus posiciones originales..."):
            if deshacer_organizacion(directorio_fuente):
                st.session_state.plan_actual = None
                st.success("¡Archivos restaurados correctamente!")
                st.rerun()
            else:
                st.warning("No se pudieron revertir los cambios.")

if carpeta_valida:
    tab_organizar, tab_buscar = st.tabs(["🗂️ Organizar carpeta", "🔎 Buscar archivo por descripción"])

    # -------------------------------------------------------------------------
    # PESTAÑA 1: ORGANIZAR CARPETA
    # -------------------------------------------------------------------------
    with tab_organizar:
        archivos_sueltos = obtener_archivos_elegibles(directorio_fuente, modo_recursivo)
        etiqueta_modo = "hasta el último nivel" if modo_recursivo else "solo primer nivel"

        st.subheader(f"Archivos detectados ({len(archivos_sueltos)}) — {etiqueta_modo}")

        if archivos_sueltos:
            datos_tabla = [{
                "Archivo": f.relative_to(directorio_fuente).as_posix(),
                "Extensión": f.suffix.lower() if f.suffix else "(Sin extensión)",
                "Tamaño (KB)": round(f.stat().st_size / 1024, 2)
            } for f in archivos_sueltos]

            st.dataframe(pd.DataFrame(datos_tabla), use_container_width=True, height=220)

            col_analizar, _ = st.columns([1, 4])
            with col_analizar:
                if st.button("🔍 Analizar y Proponer Plan", type="primary"):
                    with st.spinner("Gemini está examinando contenidos, imágenes y comprimidos..."):
                        try:
                            st.session_state.plan_actual = pedir_plan_a_la_ia(
                                directorio_fuente,
                                recursivo=modo_recursivo
                            )
                            st.success("¡Plan de organización generado!")
                        except Exception as e:
                            st.error(f"Error al consultar el modelo: {e}")
        else:
            st.info("No se encontraron archivos para organizar con el alcance seleccionado.")

        plan: PlanOrganizacion = st.session_state.plan_actual

        if plan and plan.acciones:
            st.divider()
            st.subheader("📋 Plan de Organización Propuesto")

            filas_plan = [{
                "Archivo": acc.nombre_archivo,
                "Carpeta Sugerida": acc.carpeta_destino,
                "Motivo de Clasificación": acc.motivo
            } for acc in plan.acciones]

            st.dataframe(pd.DataFrame(filas_plan), use_container_width=True)

            col_excel, col_ejecutar = st.columns(2)

            with col_excel:
                if st.button("📊 Generar Reporte Excel (.xlsx)", use_container_width=True):
                    ruta_excel = generar_reporte_excel(directorio_fuente, plan)
                    st.info(f"Reporte guardado en: '{ruta_excel.name}'")

            with col_ejecutar:
                if st.button("🚀 Aplicar Movimientos Físicos en Disco", type="primary", use_container_width=True):
                    with st.spinner("Moviendo archivos y generando reporte..."):
                        aplicar_plan_en_disco(directorio_fuente, plan)
                        generar_reporte_excel(directorio_fuente, plan)
                        st.success("¡Organización completada y reporte Excel generado!")
                        st.session_state.plan_actual = None
                        st.rerun()

    # -------------------------------------------------------------------------
    # PESTAÑA 2: BUSCAR ARCHIVO POR DESCRIPCIÓN
    # -------------------------------------------------------------------------
    with tab_buscar:
        st.subheader("Localiza un archivo describiendo lo que recuerdas de él")
        st.caption(
            "Puedes describir su contenido, tema, tipo de documento o lo que se ve en la imagen. "
            "No mueve ningún archivo."
        )

        descripcion_usuario = st.text_input(
            "¿Qué archivo estás buscando?",
            placeholder="Ej: un documento sobre prácticas de 2019, una foto de visita de pares, un zip con código..."
        )

        limite_escaneo = st.slider(
            "Máximo de archivos a inspeccionar en esta búsqueda",
            min_value=10,
            max_value=200,
            value=80,
            step=10,
            help="Limitar el escaneo ayuda a responder más rápido en carpetas grandes."
        )

        if st.button("🔎 Buscar ubicación del archivo", type="primary"):
            if not descripcion_usuario.strip():
                st.warning("Escribe primero una descripción del archivo que buscas.")
            else:
                with st.spinner("Buscando y revisando archivos..."):
                    try:
                        st.session_state.resultados_busqueda = buscar_archivo_por_descripcion(
                            directorio_fuente=directorio_fuente,
                            descripcion=descripcion_usuario,
                            recursivo=modo_recursivo,
                            max_archivos=limite_escaneo,
                        )
                    except Exception as e:
                        st.error(f"Error durante la búsqueda: {e}")

        busqueda: ResultadoBusqueda = st.session_state.resultados_busqueda
        if busqueda is not None:
            if busqueda.resultados:
                st.success(f"Se encontraron {len(busqueda.resultados)} coincidencia(s):")
                for item in busqueda.resultados:
                    ruta_completa = (directorio_fuente / item.ruta_archivo).resolve()
                    with st.container(border=True):
                        st.markdown(f"**Archivo:** `{item.ruta_archivo}` — **Confianza:** `{item.confianza}`")
                        st.markdown(f"**Carpeta:** `{item.carpeta_contenedora}`")
                        st.markdown(f"**Ruta completa:** `{ruta_completa}`")
                        st.caption(f"Motivo: {item.coincidencia}")
            else:
                st.info("No se encontraron archivos que coincidan con esa descripción.")