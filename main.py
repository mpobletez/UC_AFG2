<<<<<<< Updated upstream
from util.nasa import descargar_todas_variables_nasa_valparaiso

descargar_todas_variables_nasa_valparaiso('20150101','20241231')
=======
"""Punto de entrada para el EDA y el modelamiento de incendios."""
import argparse
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CONFIGURACION_DEFAULT = ROOT / "AFG1_pipeline" / "configuracion.json"


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        description="Ejecuta el EDA y el entrenamiento usando una base ya preparada."
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=CONFIGURACION_DEFAULT,
        help="Ruta a la configuración del pipeline.",
    )
    args = parser.parse_args(argv)
    configuracion = args.config.expanduser().resolve()
    if not configuracion.is_file():
        raise FileNotFoundError(f"No se encontró la configuración: {configuracion}")

    from AFG1_pipeline.pipeline_afg1 import main as ejecutar_analisis

    print("Iniciando EDA y modelamiento con los datos preparados...", flush=True)
    ejecutar_analisis(["--config", str(configuracion)])


if __name__ == "__main__":
    main()
>>>>>>> Stashed changes
