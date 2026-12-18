from pathlib import Path
from agent import pedir_plan_a_la_ia
from reporter import generar_reporte_excel
from file_ops import aplicar_plan_en_disco, deshacer_organizacion

if __name__ == "__main__":
    CARPETA_OBJETIVO = Path("./carpeta_de_prueba")
    
    if not CARPETA_OBJETIVO.exists():
        CARPETA_OBJETIVO.mkdir()
        (CARPETA_OBJETIVO / "factura_internet.txt").write_text("Recibo de servicio por $45.")
        (CARPETA_OBJETIVO / "algoritmo.py").write_text("def quicksort(arr): return arr")
        (CARPETA_OBJETIVO / "apuntes_historia.txt").write_text("Resumen de historia.")
        print(f"Se inicializó '{CARPETA_OBJETIVO}' con archivos de prueba.")

    print("\n" + "=" * 45)
    print("      GESTOR DE ARCHIVOS CON IA")
    print("=" * 45)
    print("1. Organizar archivos con IA")
    print("2. Deshacer última organización (Rollback)")
    print("3. Salir")
    
    opcion = input("\nElige una opción (1/2/3): ").strip()
    
    if opcion == "1":
        plan = pedir_plan_a_la_ia(CARPETA_OBJETIVO)
        if plan.acciones:
            ruta_excel = generar_reporte_excel(CARPETA_OBJETIVO, plan)
            print(f"\n[OK] Reporte Excel generado en: '{ruta_excel.name}'")
            print("\n--- PLAN PROPUESTO POR LA IA ---")
            for accion in plan.acciones:
                print(f"• {accion.nombre_archivo} -> [{accion.carpeta_destino}] ({accion.motivo})")

            if input("\n¿Deseas aplicar estos movimientos? (s/n): ").strip().lower() == "s":
                aplicar_plan_en_disco(CARPETA_OBJETIVO, plan)
                print("\n¡Organización completada!")
    elif opcion == "2":
        if input("¿Confirmas revertir todos los cambios? (s/n): ").strip().lower() == "s":
            if deshacer_organizacion(CARPETA_OBJETIVO):
                print("\n¡Rollback completado con éxito!")
    else:
        print("Saliendo del programa.")