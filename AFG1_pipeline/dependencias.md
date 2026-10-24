# Documentación de Instalación y Dependencias - Pipeline AFG1

Este documento detalla todas las herramientas, bibliotecas y dependencias que fue necesario instalar en el entorno para ejecutar correctamente el script `pipeline_afg1.py`.

---

## 1. Gestor de Paquetes de Python (`pip`)
Es fundamental contar con la versión más reciente de `pip` para evitar problemas de compatibilidad al instalar los paquetes:
```bash
pip3 install --upgrade pip
```

---

## 2. Bibliotecas de Python (`requirements.txt`)
Las siguientes bibliotecas de Python son utilizadas por el script para el procesamiento de datos, manejo de rutas, métricas y entrenamiento de modelos de Machine Learning:

*   **Scikit-learn** (Nota: el paquete obsoleto `sklearn` fue reemplazado por `scikit-learn`):
    ```bash
    pip3 install scikit-learn
    ```
*   **XGBoost** (Para el modelo de Gradient Boosting):
    ```bash
    pip3 install xgboost
    ```

---

## 3. Dependencias del Sistema operativo (macOS)
Dado que XGBoost requiere soporte para paralelización en macOS, fue necesario instalar el runtime de OpenMP (`libomp`):

1.  **Instalación y configuración de Homebrew** (en caso de no estar disponible en el sistema):
    ```bash
    /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
    ```
    *Configurar las variables de entorno en Zsh (para Apple Silicon M1/M2/M3/M4):*
    ```bash
    echo 'eval "$(/opt/homebrew/bin/brew shellenv)"' >> ~/.zshrc
    eval "$(/opt/homebrew/bin/brew shellenv)"
    ```

2.  **Instalación de OpenMP (`libomp`):**
    ```bash
    brew install libomp
    ```

---

## 4. Ejecución del Pipeline
Una vez satisfechas todas las dependencias anteriores, el pipeline se puede ejecutar ubicándose en la carpeta correspondiente:
```bash
cd AFG1_pipeline
python3 pipeline_afg1.py