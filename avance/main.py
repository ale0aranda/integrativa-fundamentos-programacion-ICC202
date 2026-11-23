from rich import box
from openpyxl import load_workbook
from pathlib import Path
from rich.console import Console
from rich.panel import Panel
from rich.table import Table


console = Console()

RUTA_EXCEL = Path(__file__).resolve().parent.parent / "data" / "inventario.xlsx"

inventario = [
    ["001", "Teclado mecanico", "Perifericos", 25000, 12],
    ["002", "Mouse Logitech", "Perifericos", 15000, 8],
    ["003", "Monitor Samsung", "Monitores", 120000, 3],
    ["004", "Cable HDMI", "Accesorios", 5000, 25],
    ["005", "Notebook Lenovo", "Computadores", 450000, 2],
]


def formato_pesos(valor: int) -> str:
    return f"${valor:,.0f}".replace(",", ".")


def mostrar_menu() -> str:
    console.clear()

    console.print(
        Panel(
            "[bold white]INVENTARIO[/bold white] [cyan]/[/cyan] ICC202\n"
            "[dim]Avance del proyecto integrativo[/dim]",
            border_style="cyan",
            box=box.ROUNDED,
        )
    )

    tabla = Table(
        box=box.ROUNDED,
        border_style="bright_black",
        header_style="bold cyan",
    )
    tabla.add_column("#", justify="center", style="cyan", width=4)
    tabla.add_column("OPERACION", style="bold white")
    tabla.add_row("01", "Ver inventario")
    tabla.add_row("02", "Buscar producto")
    tabla.add_row("03", "Ver estadisticas simples")
    tabla.add_row("04", "Cargar inventario desde Excel")
    tabla.add_row("00", "Salir")

    console.print(tabla)
    return console.input("\n[bold cyan]›[/bold cyan] Opcion: ").strip()


def mostrar_inventario() -> None:
    tabla = Table(
        title="INVENTARIO DE EJEMPLO",
        box=box.ROUNDED,
        border_style="cyan",
    )
    tabla.add_column("ID", style="cyan", justify="center")
    tabla.add_column("PRODUCTO", style="bold white")
    tabla.add_column("CATEGORIA")
    tabla.add_column("PRECIO", justify="right")
    tabla.add_column("STOCK", justify="center")

    for producto in inventario:
        tabla.add_row(
            producto[0],
            producto[1],
            producto[2],
            formato_pesos(producto[3]),
            str(producto[4]),
        )

    console.print(tabla)


def buscar_producto() -> None:
    criterio = console.input(
        "\n[cyan]Ingrese ID o nombre:[/cyan] "
    ).strip().lower()

    if not criterio:
        console.print("[red]Debe ingresar un criterio.[/red]")
        return

    encontrados = []
    for producto in inventario:
        identificador = str(producto[0]).lower()
        nombre = str(producto[1]).lower()
        if criterio == identificador or criterio in nombre:
            encontrados.append(producto)

    if not encontrados:
        console.print("[red]No se encontraron productos.[/red]")
        return

    tabla = Table(
        title="RESULTADOS",
        box=box.ROUNDED,
        border_style="green",
    )
    tabla.add_column("ID", style="cyan")
    tabla.add_column("PRODUCTO")
    tabla.add_column("PRECIO", justify="right")
    tabla.add_column("STOCK", justify="center")

    for producto in encontrados:
        tabla.add_row(
            producto[0],
            producto[1],
            formato_pesos(producto[3]),
            str(producto[4]),
        )

    console.print(tabla)


def mostrar_estadisticas() -> None:
    total_unidades = 0
    suma_precios = 0

    for producto in inventario:
        suma_precios += producto[3]
        total_unidades += producto[4]

    promedio = suma_precios / len(inventario)

    console.print(
        Panel(
            f"[bold cyan]Productos registrados[/bold cyan]: {len(inventario)}\n"
            f"[bold cyan]Unidades disponibles[/bold cyan]: {total_unidades}\n"
            f"[bold cyan]Precio promedio[/bold cyan]: {formato_pesos(round(promedio))}",
            title="ESTADISTICAS SIMPLES",
            border_style="cyan",
            box=box.ROUNDED,
        )
    )


def cargar_desde_excel() -> None:
    global inventario

    try:
        libro = load_workbook(RUTA_EXCEL, read_only=True, data_only=True)
        hoja = libro["Sheet1"]
        filas = list(hoja.iter_rows(values_only=True))
        libro.close()

        if len(filas) < 2:
            console.print("[red]El Excel no contiene productos.[/red]")
            return

        inventario = [
            list(fila[:5])
            for fila in filas[1:]
            if all(valor is not None for valor in fila[:5])
        ]
        console.print(
            f"[green]{len(inventario)} productos cargados desde Excel.[/green]"
        )
    except (OSError, KeyError):
        console.print("[red]No se pudo cargar el archivo Excel.[/red]")


def main() -> None:
    while True:
        opcion = mostrar_menu()

        if opcion == "00":
            console.print("\n[bold cyan]Avance finalizado.[/bold cyan]")
            break

        if opcion == "01":
            mostrar_inventario()
        elif opcion == "02":
            buscar_producto()
        elif opcion == "03":
            mostrar_estadisticas()
        elif opcion == "04":
            cargar_desde_excel()
        else:
            console.print("\n[red]Opcion invalida.[/red]")

        console.input("\n[dim]ENTER para continuar...[/dim]")


if __name__ == "__main__":
    main()
