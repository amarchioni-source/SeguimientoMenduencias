# Seguimiento de menudencias

App web (Flask) con contraseña. `/` muestra el dashboard; `/actualizar` permite subir los archivos del día, cambiar la faena y publicar.

El cálculo corre en el navegador de quien sube los archivos (`actualizar.py` vía Pyodide): los Excel no se envían al servidor. Al publicar, el servidor cambia solo los datos de `index.html`, `plan_faena.json` y `excluir.json`, en un único commit. Para volver atrás, revertir ese commit.

- `actualizar.py`: el cálculo. También se puede usar desde una PC: `python actualizar.py STOCK.xlsx VENTAS.xlsx --corte AAAA-MM-DD`
- `motor/motor.py`: controles, comparación con lo publicado y carga manual
- `web/actualizar.html`: la página del equipo
- `prod_hgr.json`: producción semanal fija de huesos y grasa (se cambia a mano)

## Render
Se crea con `render.yaml` (Blueprint). Variables:
- `APP_PASSWORD`: contraseña de acceso (usuario: cualquiera). Quien la tiene puede ver y publicar.
- `GITHUB_TOKEN`: token de GitHub limitado a este repositorio, con permiso Contents: Read and write. Sin él se puede calcular pero no publicar.
