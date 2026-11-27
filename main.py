"""Orquestador AFG1: datos raw -> INE-CONAF -> NASA -> modelamiento."""
from pathlib import Path
from utils.unificacion import main as ejecutar_unificacion
from utils.nasa import descargar_todas_variables_nasa_valparaiso
from utils.actualizar_afg1_clima_valparaiso import ejecutar as actualizar_clima
from AFG1_pipeline.pipeline_afg1 import main as ejecutar_modelo

ROOT = Path(__file__).resolve().parent


def main():
    print("[1/4] Unificación INE-CONAF", flush=True)
    ejecutar_unificacion([])
    print("[2/4] Descarga NASA", flush=True)
    descargar_todas_variables_nasa_valparaiso('20150101', '20241231')
    print("[3/4] Integración climática Valparaíso", flush=True)
    actualizar_clima()
    print("[4/4] Modelamiento y validación temporal", flush=True)
    ejecutar_modelo(["--config", str(ROOT / "AFG1_pipeline" / "configuracion.json")])


if __name__ == "__main__":
    main()
