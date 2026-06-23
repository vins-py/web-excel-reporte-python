# Mini Web para Generar Reportes Excel con Python

Este proyecto es una aplicación web local hecha con Flask.

Permite subir un archivo Excel o CSV con datos de ventas, procesarlo con Python y descargar un reporte Excel automático.

## Funciones principales

- Carga archivos `.xlsx` o `.csv`.
- Limpia nombres de columnas.
- Valida columnas necesarias.
- Limpia productos.
- Convierte fechas, cantidades y precios.
- Separa filas con error.
- Calcula subtotal, IVA y total.
- Genera reporte Excel descargable.
- Crea hojas de resumen, datos limpios, errores, ventas por producto y ventas por día.

## Columnas necesarias

El archivo debe tener estas columnas:

- `fecha`
- `producto`
- `cantidad`
- `precio`

## Archivos principales

- `app.py`: aplicación principal con Flask.
- `templates/index.html`: página web para subir archivos.
- `requirements.txt`: librerías necesarias.
- `.gitignore`: evita subir archivos temporales.

## Tecnologías usadas

- Python
- Flask
- Pandas
- OpenPyXL
- HTML
- CSS

## Cómo ejecutar

Instalar dependencias:

```bash
python -m pip install -r requirements.txt