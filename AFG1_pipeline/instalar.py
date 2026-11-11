import sys
import subprocess

print(f"Este es el Python que VS Code está usando: {sys.executable}")
print("Forzando la instalación de openpyxl aquí...")

try:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "xgboost"])
    print("\n¡Instalación exitosa! Ya puedes volver a tu código original.")
except Exception as e:
    print(f"\nHubo un error: {e}")