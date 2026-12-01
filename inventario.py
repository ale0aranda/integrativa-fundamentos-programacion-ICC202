from rich.console import Console
from rich.table import Table
from rich.panel import Panel
from rich import box

from excel import Producto

console = Console()

# Formatea valores numericos como moneda con separador de miles por punto
def formato_pesos(valor: int | float) -> str:
    return f"${valor:,.0f}".replace(",", ".")


def ordenar_matriz(
    inventario: list[Producto],
    indice: int,
    descendente: bool = False,
) -> list[Producto]:
    """Ordena una copia de la matriz mediante bubble sort."""
    # Copia superficial por fila para evitar mutar la matriz original
    ordenada = [producto[:] for producto in inventario]
    for limite in range(len(ordenada) - 1, 0, -1):
        hubo_cambio = False
        for posicion in range(limite):
            izquierda = ordenada[posicion][indice]
            derecha = ordenada[posicion + 1][indice]
            debe_intercambiar = (
                izquierda < derecha
                if descendente
                else izquierda > derecha
            )
            if debe_intercambiar:
                ordenada[posicion], ordenada[posicion + 1] = (
                    ordenada[posicion + 1],
                    ordenada[posicion],
                )
                hubo_cambio = True
        # Detiene el ciclo anticipadamente si ya no hubo intercambios
        if not hubo_cambio:
            break
    return ordenada


def ordenar_inventario(inventario: list[Producto]) -> None:
    """Muestra una copia ordenada sin alterar la matriz original."""
    if not inventario:
        console.print("[yellow]No hay productos registrados.[/yellow]")
        return

    campo = console.input(
        "\n[cyan]Ordenar por (precio/stock):[/cyan] "
    ).strip().lower()
    indice = {"precio": 3, "stock": 4}.get(campo)
    if indice is None:
        console.print("[red]Debe elegir Precio o Stock.[/red]")
        return

    direccion = console.input(
        "[cyan]Orden (ascendente/descendente):[/cyan] "
    ).strip().lower()
    if direccion not in {"ascendente", "descendente"}:
        console.print("[red]Orden invalido.[/red]")
        return

    ordenada = ordenar_matriz(
        inventario,
        indice,
        descendente=direccion == "descendente",
    )
    mostrar_inventario(ordenada)

# Renderiza la lista de productos en una tabla formateada con valor total calculado
def mostrar_inventario(inventario: list[Producto]) -> None:
    if not inventario:
        console.print("[yellow]No hay productos registrados.[/yellow]")
        return

    tabla = Table(
        title="INVENTARIO DE PRODUCTOS",
        box=box.ROUNDED,
        border_style="cyan",
    )

    tabla.add_column("ID", style="cyan", justify="center")
    tabla.add_column("PRODUCTO", style="bold white")
    tabla.add_column("CATEGORIA")
    tabla.add_column("PRECIO", justify="right")
    tabla.add_column("STOCK", justify="center")
    tabla.add_column("VALOR TOTAL", justify="right", style="green")

    for producto in inventario:
        valor_total = producto[3] * producto[4]

        tabla.add_row(
            producto[0],
            producto[1],
            producto[2],
            formato_pesos(producto[3]),
            str(producto[4]),
            formato_pesos(valor_total),
        )

    console.print(tabla)


def buscar_producto(inventario: list[Producto]) -> None:
    if not inventario:
        console.print("[yellow]No hay productos registrados.[/yellow]")
        return

    busqueda = console.input(
        "\n[cyan]Ingrese el ID o nombre del producto:[/cyan] "
    ).strip().lower()

    if not busqueda:
        console.print("[red]Debe ingresar un criterio de busqueda.[/red]")
        return

    encontrados = []

    for indice, producto in enumerate(inventario):
        identificador = str(producto[0]).lower()
        nombre = str(producto[1]).lower()

        if busqueda == identificador or busqueda in nombre:
            encontrados.append((indice, producto))

    if not encontrados:
        console.print("[red]No se encontraron productos.[/red]")
        return

    for indice, producto in encontrados:
        fila = indice + 2
        tabla = Table(
            title="PRODUCTO ENCONTRADO",
            box=box.ROUNDED,
            border_style="green",
        )

        tabla.add_column("ATRIBUTO", style="cyan")
        tabla.add_column("VALOR", style="white")

        tabla.add_row("ID", producto[0])
        tabla.add_row("Ubicacion", f"fila {fila}, columnas 1 a 5")
        tabla.add_row("Producto", producto[1])
        tabla.add_row("Categoria", producto[2])
        tabla.add_row("Precio", formato_pesos(producto[3]))
        tabla.add_row("Stock", str(producto[4]))
        tabla.add_row(
            "Valor total",
            formato_pesos(producto[3] * producto[4]),
        )

        console.print(tabla)


def analizar_columna(inventario: list[Producto]) -> None:
    """Calcula una operacion seleccionada sobre una columna numerica."""
    if not inventario:
        console.print("[yellow]No hay productos registrados.[/yellow]")
        return

    columna = console.input(
        "\n[cyan]Columna numerica (Precio/Stock):[/cyan] "
    ).strip().lower()
    indices = {"precio": 3, "stock": 4}
    indice = indices.get(columna)
    if indice is None:
        console.print("[red]Debe elegir Precio o Stock.[/red]")
        return

    operacion = console.input(
        "[cyan]Operacion (suma/promedio/minimo/maximo):[/cyan] "
    ).strip().lower()
    valores = []
    for producto in inventario:
        valores.append(producto[indice])

    suma = 0
    minimo = valores[0]
    maximo = valores[0]
    for valor in valores:
        suma += valor
        if valor < minimo:
            minimo = valor
        if valor > maximo:
            maximo = valor

    if operacion == "suma":
        resultado = suma
    elif operacion == "promedio":
        resultado = suma / len(valores)
    elif operacion == "minimo":
        resultado = minimo
    elif operacion == "maximo":
        resultado = maximo
    else:
        console.print("[red]Operacion invalida.[/red]")
        return

    texto = formato_pesos(resultado) if columna == "precio" else str(resultado)
    console.print(f"[green]{operacion.title()} de {columna}: {texto}[/green]")


def mostrar_resumen_categorias(inventario: list[Producto]) -> None:
    """Agrupa la matriz por categoria y calcula totales."""
    if not inventario:
        console.print("[yellow]No hay productos registrados.[/yellow]")
        return

    resumen: dict[str, list[int]] = {}
    for producto in inventario:
        categoria = producto[2]
        if categoria not in resumen:
            resumen[categoria] = [0, 0, 0]
        resumen[categoria][0] += 1
        resumen[categoria][1] += producto[3] * producto[4]
        resumen[categoria][2] += producto[4]

    tabla = Table(title="RESUMEN POR CATEGORIA", box=box.ROUNDED)
    tabla.add_column("CATEGORIA", style="cyan")
    tabla.add_column("PRODUCTOS", justify="right")
    tabla.add_column("UNIDADES", justify="right")
    tabla.add_column("VALOR TOTAL", justify="right")
    for categoria, valores in resumen.items():
        tabla.add_row(
            categoria,
            str(valores[0]),
            str(valores[2]),
            formato_pesos(valores[1]),
        )
    console.print(tabla)


def filtrar_inventario(inventario: list[Producto]) -> None:
    """Filtra la matriz usando una condicion ingresada por el usuario."""
    if not inventario:
        console.print("[yellow]No hay productos registrados.[/yellow]")
        return

    campo = console.input(
        "\n[cyan]Campo (categoria/stock/precio):[/cyan] "
    ).strip().lower()
    operadores = {"igual": "==", "mayor": ">", "menor": "<"}
    operador = console.input(
        "[cyan]Condicion (igual/mayor/menor):[/cyan] "
    ).strip().lower()
    if campo not in {"categoria", "stock", "precio"} or operador not in operadores:
        console.print("[red]Campo o condicion invalida.[/red]")
        return
    if campo == "categoria" and operador != "igual":
        console.print("[red]La categoria solo admite la condicion igual.[/red]")
        return

    valor = console.input("[cyan]Valor a comparar:[/cyan] ").strip()
    indice = {"categoria": 2, "precio": 3, "stock": 4}[campo]
    try:
        esperado: object = int(valor) if campo != "categoria" else valor.lower()
    except ValueError:
        console.print("[red]El valor numerico es invalido.[/red]")
        return

    encontrados = []
    for producto in inventario:
        actual = producto[indice]
        if campo == "categoria":
            actual = str(actual).lower()
        cumple = (
            (operador == "==" and actual == esperado)
            or (operador == ">" and actual > esperado)
            or (operador == "<" and actual < esperado)
        )
        if cumple:
            encontrados.append(producto)

    if not encontrados:
        console.print("[yellow]No hay registros que cumplan la condicion.[/yellow]")
        return
    mostrar_inventario(encontrados)


def mostrar_estadisticas(inventario: list[Producto]) -> None:
    if not inventario:
        console.print("[yellow]No hay productos registrados.[/yellow]")
        return

    mayor_stock = inventario[0]
    menor_stock = inventario[0]

    total_unidades = 0
    suma_precios = 0
    valor_total = 0

    for producto in inventario:
        precio = producto[3]
        stock = producto[4]

        total_unidades += stock
        suma_precios += precio
        valor_total += precio * stock

        if stock > mayor_stock[4]:
            mayor_stock = producto

        if stock < menor_stock[4]:
            menor_stock = producto

    precio_promedio = suma_precios / len(inventario)

    console.print(
        Panel(
            f"[bold cyan]PRODUCTOS REGISTRADOS[/bold cyan]: "
            f"{len(inventario)}\n"
            f"[bold cyan]UNIDADES DISPONIBLES[/bold cyan]: "
            f"{total_unidades}\n"
            f"[bold cyan]PRECIO PROMEDIO[/bold cyan]: "
            f"{formato_pesos(precio_promedio)}\n"
            f"[bold cyan]VALOR DEL INVENTARIO[/bold cyan]: "
            f"{formato_pesos(valor_total)}\n\n"
            f"[green]MAYOR STOCK[/green]: "
            f"{mayor_stock[1]} ({mayor_stock[4]} unidades)\n"
            f"[red]MENOR STOCK[/red]: "
            f"{menor_stock[1]} ({menor_stock[4]} unidades)",
            title="ESTADISTICAS GENERALES",
            border_style="cyan",
            box=box.ROUNDED,
        )
    )
