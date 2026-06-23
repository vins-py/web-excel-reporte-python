from flask import Flask, render_template, request, send_file
from pathlib import Path
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment


app = Flask(__name__)

CARPETA_UPLOADS = Path("uploads")
CARPETA_REPORTES = Path("reportes")

CARPETA_UPLOADS.mkdir(exist_ok=True)
CARPETA_REPORTES.mkdir(exist_ok=True)

EXTENSIONES_PERMITIDAS = [".xlsx", ".csv"]


def limpiar_columnas(tabla):
    tabla.columns = (
        tabla.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
    )

    return tabla


def leer_archivo(ruta_archivo):
    extension = ruta_archivo.suffix.lower()

    if extension == ".xlsx":
        tabla = pd.read_excel(ruta_archivo)
    elif extension == ".csv":
        tabla = pd.read_csv(ruta_archivo)
    else:
        raise ValueError("Formato no permitido. Usa .xlsx o .csv")

    return tabla


def preparar_datos(tabla):
    tabla = limpiar_columnas(tabla)

    columnas_necesarias = ["fecha", "producto", "cantidad", "precio"]

    for columna in columnas_necesarias:
        if columna not in tabla.columns:
            raise ValueError(
                f"Falta la columna: {columna}. "
                "El archivo debe tener fecha, producto, cantidad y precio."
            )

    tabla["producto"] = (
        tabla["producto"]
        .astype(str)
        .str.strip()
        .str.title()
    )

    tabla["cantidad"] = pd.to_numeric(tabla["cantidad"], errors="coerce")
    tabla["precio"] = pd.to_numeric(tabla["precio"], errors="coerce")
    tabla["fecha"] = pd.to_datetime(tabla["fecha"], errors="coerce")

    filas_error = tabla[
        tabla["fecha"].isna()
        | tabla["producto"].isna()
        | tabla["cantidad"].isna()
        | tabla["precio"].isna()
    ].copy()

    tabla_limpia = tabla.dropna(
        subset=["fecha", "producto", "cantidad", "precio"]
    ).copy()

    tabla_limpia["cantidad"] = tabla_limpia["cantidad"].astype(int)
    tabla_limpia["fecha"] = tabla_limpia["fecha"].dt.strftime("%Y-%m-%d")

    tabla_limpia["subtotal"] = tabla_limpia["cantidad"] * tabla_limpia["precio"]
    tabla_limpia["iva"] = tabla_limpia["subtotal"] * 0.16
    tabla_limpia["total"] = tabla_limpia["subtotal"] + tabla_limpia["iva"]

    tabla_limpia = tabla_limpia.drop_duplicates()

    resumen = pd.DataFrame({
        "Dato": [
            "Filas originales",
            "Filas limpias",
            "Filas con error",
            "Cantidad total vendida",
            "Total vendido"
        ],
        "Valor": [
            len(tabla),
            len(tabla_limpia),
            len(filas_error),
            tabla_limpia["cantidad"].sum(),
            tabla_limpia["total"].sum()
        ]
    })

    ventas_por_producto = (
        tabla_limpia.groupby("producto", as_index=False)
        .agg({
            "cantidad": "sum",
            "total": "sum"
        })
        .sort_values("total", ascending=False)
    )

    ventas_por_dia = (
        tabla_limpia.groupby("fecha", as_index=False)
        .agg({
            "cantidad": "sum",
            "total": "sum"
        })
        .sort_values("fecha")
    )

    return resumen, tabla_limpia, filas_error, ventas_por_producto, ventas_por_dia


def crear_reporte_excel(resumen, tabla_limpia, filas_error, ventas_por_producto, ventas_por_dia):
    fecha_archivo = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    ruta_reporte = CARPETA_REPORTES / f"reporte_web_{fecha_archivo}.xlsx"

    with pd.ExcelWriter(ruta_reporte, engine="openpyxl") as writer:
        resumen.to_excel(writer, sheet_name="Resumen", index=False)
        tabla_limpia.to_excel(writer, sheet_name="Datos limpios", index=False)
        filas_error.to_excel(writer, sheet_name="Filas con error", index=False)
        ventas_por_producto.to_excel(writer, sheet_name="Ventas por producto", index=False)
        ventas_por_dia.to_excel(writer, sheet_name="Ventas por dia", index=False)

    dar_formato_excel(ruta_reporte)

    return ruta_reporte


def dar_formato_excel(ruta_reporte):
    libro = load_workbook(ruta_reporte)

    for hoja in libro.worksheets:
        hoja.freeze_panes = "A2"

        for celda in hoja[1]:
            celda.font = Font(bold=True)
            celda.alignment = Alignment(horizontal="center")

        for columna in hoja.columns:
            ancho_maximo = 0
            letra = columna[0].column_letter

            for celda in columna:
                if celda.value is not None:
                    ancho_maximo = max(ancho_maximo, len(str(celda.value)))

                encabezado = hoja.cell(row=1, column=celda.column).value

                if encabezado in ["precio", "subtotal", "iva", "total", "Valor"]:
                    if isinstance(celda.value, (int, float)):
                        celda.number_format = '$#,##0.00'

            hoja.column_dimensions[letra].width = ancho_maximo + 6

    libro.save(ruta_reporte)


@app.route("/", methods=["GET", "POST"])
def inicio():
    if request.method == "POST":
        archivo = request.files.get("archivo")

        if not archivo or archivo.filename == "":
            return render_template(
                "index.html",
                error="No seleccionaste ningún archivo."
            )

        nombre_archivo = archivo.filename
        extension = Path(nombre_archivo).suffix.lower()

        if extension not in EXTENSIONES_PERMITIDAS:
            return render_template(
                "index.html",
                error="Formato no permitido. Sube un archivo .xlsx o .csv."
            )

        ruta_upload = CARPETA_UPLOADS / nombre_archivo
        archivo.save(ruta_upload)

        try:
            tabla = leer_archivo(ruta_upload)
            resumen, tabla_limpia, filas_error, ventas_por_producto, ventas_por_dia = preparar_datos(tabla)

            ruta_reporte = crear_reporte_excel(
                resumen,
                tabla_limpia,
                filas_error,
                ventas_por_producto,
                ventas_por_dia
            )

            return send_file(
                ruta_reporte,
                as_attachment=True,
                download_name=ruta_reporte.name
            )

        except Exception as error:
            return render_template(
                "index.html",
                error=str(error)
            )

    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)