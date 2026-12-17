# C.R. England · Follow-ups

## Publicar en Streamlit

1. Descomprime el ZIP. Sube a la raíz de un repositorio de GitHub los archivos app.py, core.py, requirements.txt y la carpeta .streamlit con config.toml. Usa un repositorio privado y excluye los reportes de trabajo.
2. En Streamlit Community Cloud, crea una app desde ese repositorio y selecciona app.py como archivo principal. La versión probada de Python es 3.12.
3. Usa un entorno autorizado para los datos de la empresa. Restringe el acceso al personal autorizado antes de compartir el enlace.

## Probar en Windows con Python 3.12

Desde la carpeta descomprimida en PowerShell, ejecuta

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py
```

## Uso diario

Sube la exportación original de Orders Followup Hist Detail en formato .xlsx de un solo corte. Las filas ocultas también se incluyen. El programa verifica los totales VALID e INVALID del sistema antes de generar las descargas. Conserva el orden de cada grupo y todas las filas repetidas.

- Sin selección, descarga el Excel general o un ZIP con un Excel por responsable.
- Con una persona, descarga únicamente sus órdenes.
- Con varias, descarga un Excel conjunto o el ZIP individual de la selección.

El desglose opcional muestra el total por responsable. El contador antes de VALID se recalcula para cada archivo y se omite si no hay órdenes válidas. El programa no envía correos. Los datos se procesan en la memoria del servidor de Streamlit. El código no guarda los Excel en disco ni en una base de datos.
