# Convertidor de resultados CAST

Esta aplicación web construida con Streamlit permite procesar y formatear archivos de resultados de modelos de bielas y tirantes exportados desde CAST/CATS a un formato Excel estandarizado.

## Requisitos previos

- Python 3.8 o superior.
- Pip (gestor de paquetes de Python).

## Instalación

1. Clona o descarga este repositorio en tu máquina local.
2. Abre una terminal y navega hasta el directorio `cast_converter`.
3. Instala las dependencias necesarias ejecutando el siguiente comando:

   ```bash
   pip install -r requirements.txt
   ```

## Ejecución

Para iniciar la aplicación, ejecuta:

```bash
streamlit run app.py
```

Esto abrirá automáticamente la aplicación en tu navegador predeterminado (usualmente en `http://localhost:8501`).

## Uso

1. Sube un archivo Excel (.xls o .xlsx) exportado desde CAST.
2. Revisa la tabla de resumen y la vista previa de los datos procesados.
3. Haz clic en "Descargar Excel formateado" para obtener tu archivo final.
