# Dependencias de interfaz en consola (Rich) y modulos locales del proyecto

from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from rich import box

from excel import cargar_inventario
from inventario import (
    mostrar_inventario,
    buscar_producto,
    analizar_columna,
    mostrar_resumen_categorias,
    filtrar_inventario,
    mostrar_estadisticas,
    ordenar_inventario,
)

console = Console()

# Limpia la pantalla, dibuja el menu principal y captura la opcion del usuario
def mostrar_menu() -> str:
    console.clear()

    encabezado = Panel(
        "[bold white]INVENTARIO[/bold white] [cyan]/[/cyan] ICC202\n"
        "[dim]Sistema de gestion de inventario[/dim]",
        border_style="cyan",
        box=box.ROUNDED,
        padding=(1, 2),
    )

    tabla = Table(
        box=box.ROUNDED,
        border_style="bright_black",
        header_style="bold cyan",
        padding=(0, 1),
    )

    tabla.add_column("#", justify="center", style="cyan", width=4)
    tabla.add_column("OPERACION", style="bold white")

    opciones = [
        ("01", "Ver inventario"),
        ("02", "Analisis numerico"),
        ("03", "Resumen por categoria"),
        ("04", "Buscar producto"),
        ("05", "Filtrar inventario"),
        ("06", "Estadisticas generales"),
        ("07", "Ordenar inventario"),
    ]

    for numero, nombre in opciones:
        tabla.add_row(numero, nombre)

    console.print(encabezado)
    console.print(tabla)
    console.print("[dim]00[/dim]  [red]Salir[/red]\n")

    return console.input("[bold cyan]›[/bold cyan] Opcion: ").strip()

# Ejecuta la operacion elegida y retorna False solo cuando se solicita salir
def ejecutar_opcion(opcion: str, inventario: list[list[object]]) -> bool:
    # Despacho de funciones diferidas (lambda) indexadas por codigo de menu
    acciones = {
        "01": lambda: mostrar_inventario(inventario),
        "02": lambda: analizar_columna(inventario),
        "03": lambda: mostrar_resumen_categorias(inventario),
        "04": lambda: buscar_producto(inventario),
        "05": lambda: filtrar_inventario(inventario),
        "06": lambda: mostrar_estadisticas(inventario),
        "07": lambda: ordenar_inventario(inventario),
    }

    if opcion == "00":
        console.print("\n[bold cyan]Sesion finalizada.[/bold cyan]")
        return False

    accion = acciones.get(opcion)

    if accion is None:
        console.print("\n[red]Opcion invalida.[/red]")
        return True

    accion()
    return True

# Flujo principal: carga los datos, mantiene el ciclo interactivo y controla excepciones
def main() -> None:
    try:
        # Carga inicial en memoria desde el archivo Excel
        inventario = cargar_inventario()

        console.print(
            "[green]Inventario cargado correctamente.[/green]"
        )

        while True:
            opcion = mostrar_menu()

            if not ejecutar_opcion(opcion, inventario):
                break

            console.input("\n[dim]ENTER para continuar...[/dim]")
    # Manejo de salida manual (Ctrl+C) y errores de lectura o dependencias
    except KeyboardInterrupt:
        console.print("\n\n[bold cyan]Sesion finalizada.[/bold cyan]")

    except (ValueError, OSError, ImportError) as error:
        console.print(
            f"\n[bold red]Error:[/bold red] {error}"
        )

    finally:
        console.print("[dim]Hasta pronto.[/dim]")

# Punto de entrada al ejecutar el archivo directamente
if __name__ == "__main__":
    main()
