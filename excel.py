from pathlib import Path
from numbers import Integral, Real
from typing import TypeAlias
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


# La ruta se calcula respecto al proyecto, no respecto al directorio desde
# el que se ejecuta el comando.
RUTA_EXCEL = Path(__file__).resolve().parent / "data" / "inventario.xlsx"

COLUMNAS = [
    "ID",
    "Producto",
    "Categoria",
    "Precio",
    "Stock",
]
HOJA_ESPERADA = "Sheet1"

Producto: TypeAlias = list[object]


def _validar_producto(producto: Producto, ids: set[str]) -> None:
    """Valida y normaliza una fila para evitar errores aguas abajo."""
    identificador = producto[0]
    nombre = producto[1]
    categoria = producto[2]

    if identificador is None or str(identificador).strip() == "":
        raise ValueError("Existe un producto sin ID.")
    identificador = str(identificador).strip()
    if identificador in ids:
        raise ValueError(f"El ID de producto está repetido: {identificador}.")
    if not isinstance(nombre, str) or not nombre.strip():
        raise ValueError("Existe un producto sin nombre.")
    if not isinstance(categoria, str) or not categoria.strip():
        raise ValueError("Existe un producto sin categoria.")

    precio, stock = producto[3], producto[4]
    precio_entero = (
        isinstance(precio, Integral)
        or isinstance(precio, Real) and precio.is_integer()
    )
    stock_entero = (
        isinstance(stock, Integral)
        or isinstance(stock, Real) and stock.is_integer()
    )
    if (
        isinstance(precio, bool)
        or isinstance(stock, bool)
        or not precio_entero
        or not stock_entero
    ):
        raise ValueError(
            f"Precio o stock invalido en producto {identificador}."
        )
    if precio < 0 or stock < 0:
        raise ValueError(
            f"Precio o stock negativo en producto {identificador}."
        )

    producto[0] = identificador
    producto[1] = nombre.strip()
    producto[2] = categoria.strip()
    producto[3] = int(precio)
    producto[4] = int(stock)
    ids.add(identificador)


def cargar_inventario() -> list[Producto]:
    """Lee, valida y devuelve el inventario como filas normalizadas."""
    if not RUTA_EXCEL.exists():
        raise FileNotFoundError(
            f"No se encontro el archivo Excel: {RUTA_EXCEL}"
        )

    try:
        libro = load_workbook(RUTA_EXCEL, read_only=True, data_only=True)
    except (OSError, BadZipFile, InvalidFileException) as error:
        raise ValueError("El archivo Excel no se puede leer.") from error

    try:
        if HOJA_ESPERADA not in libro.sheetnames:
            raise ValueError(
                f"Falta la hoja requerida: {HOJA_ESPERADA}."
            )

        hoja = libro[HOJA_ESPERADA]
        filas = list(hoja.iter_rows(values_only=True))
        if not filas:
            raise ValueError("El Excel no contiene encabezados.")

        encabezados = [
            str(valor).strip() if valor is not None else ""
            for valor in filas[0]
        ]
        if encabezados != COLUMNAS:
            raise ValueError(
                f"El Excel debe contener estas columnas: {COLUMNAS}"
            )

        datos = [
            list(fila[:len(COLUMNAS)])
            for fila in filas[1:]
            if any(valor is not None for valor in fila)
        ]
        if len(datos) < 5:
            raise ValueError(
                "El Excel debe contener al menos 5 registros de productos."
            )

        ids: set[str] = set()
        for producto in datos:
            if len(producto) != len(COLUMNAS) or any(
                valor is None
                or (isinstance(valor, str) and not valor.strip())
                for valor in producto
            ):
                raise ValueError("El Excel contiene celdas vacias.")
            _validar_producto(producto, ids)

        return datos
    finally:
        libro.close()
