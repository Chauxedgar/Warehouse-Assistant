from pydantic import BaseModel, Field

class AccionArchivo(BaseModel):
    nombre_archivo: str = Field(description="Nombre exacto del archivo analizado")
    carpeta_destino: str = Field(description="Nombre de la carpeta de destino")
    motivo: str = Field(description="Breve justificación de la clasificación")

class PlanOrganizacion(BaseModel):
    acciones: list[AccionArchivo]

class CoincidenciaArchivo(BaseModel):
    ruta_archivo: str = Field(description="Ruta relativa o nombre exacto del archivo encontrado")
    carpeta_contenedora: str = Field(description="Carpeta donde se encuentra actualmente el archivo")
    coincidencia: str = Field(description="Por qué este archivo coincide con la descripción del usuario")
    confianza: str = Field(description="Alta, Media o Baja")

class ResultadoBusqueda(BaseModel):
    resultados: list[CoincidenciaArchivo]