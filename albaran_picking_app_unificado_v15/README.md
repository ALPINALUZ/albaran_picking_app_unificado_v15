# Picking Alpinaluz Unificado V14

App local Streamlit para generar picking desde:

- albaranes PDF de Odoo Web
- CSV exportado de Sendcloud
- o ambos a la vez

## Mejoras V14

- Modo compacto continuo para muchas referencias.
- Rellena primero columna izquierda, después columna derecha y después pasa a la siguiente página.
- Reduce espacio entre filas para que listados grandes ocupen menos hojas.
- Referencias numéricas/EAN13 se agrupan como `CDISCOUNT/EAN13` o `OTROS` para no mezclarlas con familias normales.
- Imágenes centradas mediante ancla con offset interno.

## Ejecutar

```bash
cd ~/Downloads
unzip -o albaran_picking_app_unificado_v14.zip
cd albaran_picking_app_unificado_v14

rm -rf .venv
python3 -m venv .venv
source .venv/bin/activate

python -m pip install --upgrade pip
python -m pip install -r requirements.txt

python -m streamlit run app.py
```

## Imágenes locales

Por defecto busca en:

```text
~/Downloads/imagenes_picking
```

Nombre recomendado:

```text
WL043-REC-NQ.jpg
CL025-D150-6K.png
```
