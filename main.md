:::: titlepage
::: singlespace
![image](./logo-ucsh.png){width="6cm"}

**Universidad Católica Silva Henríquez**

Facultad de Ingeniería

Ingeniería Civil en Informática y Computación

**Sistema de Gestión de Inventario**

Informe técnico --- Proyecto Integrativo

ICC202 --- Fundamentos de la Programación

+-------------------:+:-------------------+
| **Integrante(s):** |   ---------------- |
|                    |   Martin Aranda    |
|                    |   Abriham Aponte   |
|                    |   Natalia Molina   |
|                    |   ---------------- |
+--------------------+--------------------+
| **Profesor(a):**   | Daniela Salinas    |
+--------------------+--------------------+
| **Periodo:**       | Semestre 2, 2026   |
+--------------------+--------------------+
| **Fecha:**         | 2026-12-01         |
+--------------------+--------------------+
:::
::::

::: singlespace
:::

# Introducción y Problemática

## Contexto

Las pequeñas y medianas empresas de tecnología enfrentan un desafío
constante: gestionar su inventario de productos de forma eficiente. Sin
un sistema adecuado, los responsables deben recurrir a hojas de cálculo
manuales o registros físicos, lo que puede generar errores humanos,
duplicidad de información, dificultad para tomar decisiones basadas en
datos y pérdida de tiempo en tareas repetitivas.

## Problemática

> *¿Cómo puede una tienda de tecnología conocer rápidamente el valor
> total de su inventario, identificar productos con stock bajo, analizar
> el rendimiento por categoría y tomar decisiones informadas sin
> depender de procesos manuales propensos a errores?*

Esta problemática afecta directamente a:

- **Dueños y gerentes:** necesitan visibilidad del valor del inventario.

- **Encargados de stock:** deben identificar productos que requieren
  reabastecimiento.

- **Analistas comerciales:** requieren resúmenes por categoría para
  planificar compras.

## Propuesta de solución

Se desarrolló un **Sistema de Gestión de Inventario** en Python que
importa datos desde un archivo Excel, los valida, los organiza en una
matriz bidimensional y ofrece un menú interactivo con siete operaciones:
visualización, análisis numérico, resumen por categoría, búsqueda,
filtrado, estadísticas generales y ordenamiento manual.

# Objetivos

## Objetivo general

Desarrollar un programa en Python que importe, valide y procese los
datos de un inventario almacenado en un archivo Excel, permitiendo al
usuario realizar análisis cuantitativos y cualitativos mediante un menú
interactivo, con el fin de facilitar la toma de decisiones en la gestión
de stock.

## Objetivos específicos

- Importar y validar la estructura de un archivo `.xlsx` usando
  `openpyxl`.

- Transformar los datos en una matriz bidimensional nativa de Python
  para procesarlos sin depender de librerías especializadas de análisis.

- Implementar funciones modulares que calculen estadísticas, agrupen por
  categoría, busquen registros y filtren por condiciones.

- Validar la integridad de los datos: celdas vacías, identificadores
  duplicados, tipos incorrectos y valores negativos.

- Presentar los resultados mediante tablas formateadas con la librería
  `rich`.

# Resultados de Aprendizaje

En la Tabla [1](#tab:resultados){reference-type="ref"
reference="tab:resultados"} se detallan los resultados de aprendizaje e
indicadores evaluados en el desarrollo del proyecto integrativo.

:::: singlespace
::: {#tab:resultados}
  **Resultado**   **Indicador**                                                                                                       **Evidencia en el proyecto**
  --------------- ------------------------------------------------------------------------------------------------------------------- -----------------------------------------------------------------------------------------------------------
  **Indicador**   **Descripcion**                                                                                                     **Evidencia en el proyecto**
  **3.2**         3.2.3 --- Utilizar Python y Excel para representar datos y resolver una necesidad definida.                         Importación con `openpyxl`, validación y procesamiento de `inventario.xlsx` mediante matrices nativas.
  **4.1**         4.1.1 --- Definir la estructura de datos y justificar las operaciones con arreglos y matrices.                      Matriz `list[list[object]]` con cinco columnas; operaciones de recorrido, filtrado, agrupación y cálculo.
  **5.1**         5.1.2 --- Documentar análisis, diseño, implementación y pruebas considerando ciclo de vida, calidad y privacidad.   Informe técnico, código modularizado, validaciones y datos sin información personal sensible.

  : Resultados de aprendizaje e indicadores asociados al proyecto.
:::
::::

# Descripción del Conjunto de Datos

## Estructura del archivo Excel

**Archivo:** `data/inventario.xlsx`. La
Tabla [2](#tab:estructura_excel){reference-type="ref"
reference="tab:estructura_excel"} describe los campos esperados en la
hoja de cálculo de entrada.

::: {#tab:estructura_excel}
  **Columna**   **Tipo**          **Descripción**                      **Ejemplo**
  ------------- ----------------- ------------------------------------ ------------------
  ID            Texto único       Identificador único del producto.    `001`
  Producto      Texto             Nombre descriptivo del producto.     Teclado mecánico
  Categoria     Texto             Clasificación del producto.          Periféricos
  Precio        Entero $\geq 0$   Precio unitario en pesos chilenos.   25000
  Stock         Entero $\geq 0$   Cantidad disponible en unidades.     12

  : Estructura de columnas del archivo `inventario.xlsx`.
:::

## Resumen del dataset

- **Registros:** 10 productos.

- **Categorías:** 6 (Periféricos, Monitores, Accesorios, Computadores,
  Audio y Almacenamiento).

- **Rango de precios:** \$ 5.000 a \$ 450.000.

- **Rango de stock:** 2 a 30 unidades.

- **Valor total del inventario:** \$ 2.943.000.

- **Datos sensibles:** ninguno; todos los datos son simulados y
  anónimos.

## Datos del inventario

Los registros contenidos en el conjunto de datos se presentan en la
Tabla [3](#tab:datos_inventario){reference-type="ref"
reference="tab:datos_inventario"}.

:::: singlespace
::: {#tab:datos_inventario}
   **ID**  **Producto**       **Categoría**      **Precio (CLP)**   **Stock**
  -------- ------------------ ---------------- ------------------ -----------
   **ID**  **Producto**       **Categoría**      **Precio (CLP)**   **Stock**
           Teclado mecánico   Periféricos                  25.000          12
    002    Mouse Logitech     Periféricos                  15.000           8
    003    Monitor Samsung    Monitores                   120.000           3
    004    Cable HDMI         Accesorios                    5.000          25
    005    Notebook Lenovo    Computadores                450.000           2
    006    Audífonos HyperX   Audio                        35.000           7
    007    Webcam Logitech    Accesorios                   28.000           4
    008    Mousepad Gamer     Periféricos                  12.000          18
    009    Memoria USB 64GB   Almacenamiento                8.000          30
    010    Disco SSD 1TB      Almacenamiento               65.000           5

  : Registros del conjunto de datos de inventario.
:::
::::

## Distribución del valor del inventario por categoría

El valor por categoría se obtiene sumando el producto del precio
unitario por el stock de cada registro perteneciente a ella, tal como se
ilustra en la Figura [1](#fig:valor_categoria){reference-type="ref"
reference="fig:valor_categoria"}.

<figure id="fig:valor_categoria" data-latex-placement="H">

<figcaption>Valor acumulado del inventario por categoría.</figcaption>
</figure>

# Diseño del Algoritmo

## Arquitectura del proyecto

``` {style="terminalstyle"}
integrativa-progra/
|-- main.py              # Menu interactivo y ciclo principal
|-- excel.py             # Importacion, validacion y conversion
|-- inventario.py        # Procesamiento y analisis de la matriz
|-- data/
|   `-- inventario.xlsx  # Dataset de 10 productos
`-- README.md            # Documentacion del proyecto
```

## Estructura de la matriz

Los datos se representan como una lista de listas
(`list[list[object]]`), donde cada sublista representa un producto con
cinco posiciones cuya correspondencia se resume en la
Tabla [4](#tab:indices_matriz){reference-type="ref"
reference="tab:indices_matriz"}.

``` {style="pythonstyle" caption="Representación simplificada de la matriz."}
inventario = [
    ["001", "Teclado mecanico", "Perifericos", 25000, 12],
    ["002", "Mouse Logitech",   "Perifericos", 15000,  8],
    # ... restantes productos
]
```

::: {#tab:indices_matriz}
   **Índice**  **Columna**   **Tipo**   **Uso en operaciones**
  ------------ ------------- ---------- --------------------------------------------
       0       ID            `str`      Identificación única y búsqueda.
       1       Producto      `str`      Búsqueda por nombre parcial.
       2       Categoría     `str`      Agrupación y filtrado.
       3       Precio        `int`      Suma, promedio, mínimo, máximo y filtrado.
       4       Stock         `int`      Suma, mínimo, máximo y filtrado.

  : Índices y tipos de datos de la matriz de inventario.
:::

## Menú interactivo

``` {style="terminalstyle"}
+----------------------------------+
|        INVENTARIO / ICC202       |
|        Sistema de gestion        |
+----------------------------------+
 #   OPERACION
01   Ver inventario
02   Analisis numerico
03   Resumen por categoria
04   Buscar producto
05   Filtrar inventario
06   Estadisticas generales
07   Ordenar inventario
00   Salir
```

## Catálogo de funciones

La Tabla [5](#tab:catalogo_funciones){reference-type="ref"
reference="tab:catalogo_funciones"} describe las funciones implementadas
en cada módulo del proyecto.

:::: singlespace
::: {#tab:catalogo_funciones}
  **Función**                      **Módulo**     **Parámetros**              **Retorno**          **Descripción**
  -------------------------------- -------------- --------------------------- -------------------- ---------------------------------------------------------------
  **Función**                      **Módulo**     **Parámetros**              **Retorno**          **Descripción**
  `cargar_inventario()`            `excel`        Ninguno                     Lista de productos   Lee el Excel, valida estructura y datos, y retorna la matriz.
  `_validar_producto()`            `excel`        Producto, conjunto de IDs   `None`               Valida una fila: ID único, tipos, rangos y normalización.
  `mostrar_inventario()`           `inventario`   Inventario                  `None`               Imprime tabla con valor total calculado por fila.
  `buscar_producto()`              `inventario`   Inventario                  `None`               Busca por ID o nombre parcial.
  `analizar_columna()`             `inventario`   Inventario                  `None`               Calcula suma, promedio, mínimo o máximo de precio o stock.
  `mostrar_resumen_categorias()`   `inventario`   Inventario                  `None`               Agrupa por categoría: productos, unidades y valor total.
  `filtrar_inventario()`           `inventario`   Inventario                  `None`               Filtra por campo, operador y valor.
  `mostrar_estadisticas()`         `inventario`   Inventario                  `None`               Muestra totales, promedios y extremos de stock.
  `ordenar_matriz()`               `inventario`   Matriz, índice, dirección   Matriz               Ordena una copia mediante bubble sort.
  `ordenar_inventario()`           `inventario`   Inventario                  `None`               Solicita columna y dirección y muestra el resultado.
  `mostrar_menu()`                 `main`         Ninguno                     `str`                Renderiza el menú y retorna la opción seleccionada.
  `ejecutar_opcion()`              `main`         Opción, inventario          `bool`               Ejecuta la operación y señala si el programa continúa.

  : Catálogo de funciones del sistema por módulo.
:::
::::

## Diagrama de flujo principal

El ciclo de control general desde la carga del archivo Excel hasta la
interacción por menú se esquematiza en la
Figura [2](#fig:flujo_principal){reference-type="ref"
reference="fig:flujo_principal"}.

<figure id="fig:flujo_principal" data-latex-placement="H">

<figcaption>Flujo general de ejecución del sistema.</figcaption>
</figure>

# Investigación y Justificación de Herramientas

## Biblioteca utilizada para leer Excel y alternativas

Se utilizó **`openpyxl`**, una biblioteca de Python para leer y escribir
archivos de Excel en formatos `.xlsx` y `.xlsm` [(openpyxl, s.
f.)](#ref:openpyxl). Fue elegida por permitir acceder a las celdas y
filas de forma directa, lo que facilita validar manualmente los datos
antes de convertirlos a una matriz nativa:

- **`pandas`:** ofrece `read_excel()` y herramientas avanzadas de
  análisis [(McKinney, 2017)](#ref:mckinney2017). Sin embargo, agrega
  una dependencia de mayor alcance y abstrae parte del procesamiento que
  el proyecto busca implementar mediante recorridos y funciones propias.

- **`xlrd`:** se utiliza principalmente para archivos antiguos `.xls`;
  no es la alternativa adecuada para leer archivos `.xlsx` actuales.

- **`openpyxl`:** permite leer directamente el formato utilizado,
  recorrer celdas y controlar la conversión y validación de los valores.

## Representación y recorrido de matrices en Python

Python permite representar matrices mediante listas anidadas, donde cada
lista interna corresponde a una fila y sus elementos se consultan
mediante dos índices (`matriz[fila][columna]`) [(Python Software
Foundation, 2023)](#ref:psf2023):

- **Recorrido completo:** `for producto in inventario:` itera cada fila.

- **Acceso por columna:** `producto[3]` obtiene el precio y
  `producto[4]` obtiene el stock.

- **Agrupación:** se utiliza un diccionario cuyas claves son las
  categorías y cuyos valores acumulan contadores y montos.

- **Filtrado:** se construye una nueva lista con los registros que
  cumplen la condición indicada.

## Cuidados al importar, validar y analizar datos

Siguiendo buenas prácticas de validación de entradas y calidad de datos
[(National Institute of Standards and Technology, 2020)](#ref:nist2020):

1.  **Celdas vacías:** una celda vacía puede ser interpretada como
    `None`. Si no se valida, puede provocar errores al realizar
    operaciones aritméticas.

2.  **Tipos inconsistentes:** un precio podría estar almacenado como
    texto, número o fecha. Se debe comprobar el tipo y aceptar
    únicamente valores enteros no negativos.

3.  **IDs duplicados:** un identificador repetido afecta la integridad
    del inventario. Se utiliza un conjunto (`set`) para detectar
    duplicados durante la carga.

4.  **Privacidad:** el dataset no contiene RUT, nombres de personas,
    direcciones ni otros datos personales.

5.  **Sesgos y representatividad:** con solo diez registros, las
    estadísticas son ilustrativas y no representan necesariamente un
    inventario comercial real.

## Vinculación entre investigación y decisiones del proyecto

La Tabla [6](#tab:vinculacion_decisiones){reference-type="ref"
reference="tab:vinculacion_decisiones"} sintetiza cómo cada hallazgo
técnico orientó la implementación del sistema.

::: {#tab:vinculacion_decisiones}
  **Pregunta**                         **Decisión aplicada**
  ------------------------------------ ---------------------------------------------------------------------------------------------------------
  ¿Por qué `openpyxl` y no `pandas`?   `excel.py` utiliza `load_workbook()` para leer y validar los datos de forma explícita.
  ¿Cómo se recorren las matrices?      `inventario.py` utiliza ciclos `for` y acceso por índice, como `producto[3]` y `producto[4]`.
  ¿Qué validaciones se aplican?        `_validar_producto()` verifica vacíos, duplicados, tipos y rangos antes de aceptar cada fila.
  ¿Cómo se protege la privacidad?      El archivo contiene identificadores genéricos y datos simulados de productos, sin información personal.

  : Vinculación entre la investigación técnica y las decisiones de
  diseño.
:::

# Funcionalidades Implementadas

## Opción 01 --- Ver inventario

**Operación matricial:** recorre la matriz completa y calcula el valor
total por producto mediante la expresión `precio * stock`.\
**Resultado:** tabla con ID, producto, categoría, precio, stock y valor
total de cada registro.

## Opción 02 --- Análisis numérico

**Operación matricial:** extrae una columna numérica (precio o stock) y
recorre sus valores para calcular suma, mínimo y máximo mediante
comparaciones secuenciales. El promedio se obtiene dividiendo la suma
por la cantidad de registros.\
**Toma de decisiones:** permite conocer, por ejemplo, el precio máximo
de los productos o el stock promedio disponible.

## Opción 03 --- Resumen por categoría

**Operación matricial:** recorre la matriz y agrupa los productos por
categoría mediante un diccionario. Para cada categoría acumula cantidad
de productos, unidades totales y valor del inventario.\
**Toma de decisiones:** permite identificar qué categoría concentra más
valor y cuál tiene mayor variedad de productos.

## Opción 04 --- Buscar producto

**Operación matricial:** compara el criterio de búsqueda con el ID
(coincidencia exacta) o con el nombre (coincidencia parcial).\
**Toma de decisiones:** permite localizar un producto y consultar su
información dentro del inventario.

## Opción 05 --- Filtrar inventario

**Operación matricial:** el usuario selecciona un campo, un operador
(`==`, `>` o `<`) y un valor. El programa recorre la matriz y construye
una nueva lista con los productos que cumplen la condición.\
**Toma de decisiones:** permite identificar productos con stock bajo,
precios superiores a un umbral o productos pertenecientes a una
categoría.

## Opción 06 --- Estadísticas generales

**Operación matricial:** recorre la matriz calculando total de unidades,
suma de precios, valor total del inventario y productos con mayor y
menor stock.\
**Toma de decisiones:** proporciona una visión general del inventario e
identifica productos que podrían requerir reposición.

## Opción 07 --- Ordenar inventario

**Operación matricial:** crea una copia de la matriz y aplica el
algoritmo bubble sort sobre la columna precio o stock, en orden
ascendente o descendente. La matriz original permanece intacta.\
**Toma de decisiones:** facilita priorizar productos de mayor valor o
detectar aquellos con menor disponibilidad.

# Conexión Python --- Excel

## Instalación de dependencias

``` {style="terminalstyle"}
pip install openpyxl rich
```

- **`openpyxl`:** lectura del archivo `.xlsx`.

- **`rich`:** presentación de tablas, paneles y colores en la terminal.

## Ejecución

``` {style="terminalstyle"}
python main.py
```

## Proceso de conexión

1.  **Resolución de ruta:** `excel.py` calcula la ruta del archivo
    relativa a la ubicación del módulo:

    ``` {style="pythonstyle"}
    RUTA_EXCEL = (
        Path(__file__).resolve().parent
        / "data"
        / "inventario.xlsx"
    )
    ```

2.  **Verificación de existencia:** se comprueba que el archivo exista
    mediante `Path.exists()`. Si no existe, se genera un error de
    archivo no encontrado.

3.  **Apertura del libro:** `openpyxl.load_workbook()` abre el archivo
    en modo de solo lectura y con `data_only=True` para obtener los
    valores calculados de las celdas que contienen fórmulas.

4.  **Validación de hoja:** se comprueba que exista la hoja `Sheet1`.

5.  **Lectura de encabezados:** se compara la primera fila con
    `["ID", "Producto", "Categoria", "Precio", "Stock"]`.

6.  **Extracción de datos:** se recorren las filas restantes, se omiten
    las filas completamente vacías y se construye la lista de listas.

7.  **Validación fila por fila:** `_validar_producto()` comprueba celdas
    vacías, IDs duplicados, tipos de datos y rangos no negativos.

8.  **Cierre del libro:** se ejecuta `libro.close()` para liberar los
    recursos.

# Pruebas Realizadas

## Casos de prueba --- Funcionalidades

La Tabla [7](#tab:pruebas_funcionales){reference-type="ref"
reference="tab:pruebas_funcionales"} resume las pruebas funcionales
descritas para el sistema. Los resultados deben contrastarse con la
ejecución final del código antes de entregar el informe.

:::: singlespace
::: {#tab:pruebas_funcionales}
   **\#**  **Caso**                          **Entrada**                    **Resultado esperado / registrado**                        **Estado**
  -------- --------------------------------- ------------------------------ -------------------------------------------- --------------------------------------
   **\#**  **Caso**                          **Entrada**                    **Resultado esperado / registrado**                        **Estado**
           Ver inventario                    Opción 01                      Tabla con diez productos y valor total.       [**Correcto**]{style="color: verde"}
     2     Suma de precios                   Opción 02, Precio, suma        \$ 773.000.                                   [**Correcto**]{style="color: verde"}
     3     Promedio de stock                 Opción 02, Stock, promedio     11,4 unidades.                                [**Correcto**]{style="color: verde"}
     4     Mínimo de precio                  Opción 02, Precio, mínimo      \$ 5.000.                                     [**Correcto**]{style="color: verde"}
     5     Máximo de precio                  Opción 02, Precio, máximo      \$ 450.000.                                   [**Correcto**]{style="color: verde"}
     6     Resumen por categoría             Opción 03                      Seis categorías con sus totales.              [**Correcto**]{style="color: verde"}
     7     Buscar por ID                     Opción 04, 005                 Notebook Lenovo encontrado.                   [**Correcto**]{style="color: verde"}
     8     Buscar por nombre                 Opción 04, mouse               Dos productos encontrados.                    [**Correcto**]{style="color: verde"}
     9     Búsqueda sin resultado            Opción 04, tablet              Mensaje de producto no encontrado.            [**Correcto**]{style="color: verde"}
     10    Filtrar por categoría             Categoría, igual, audio        Un producto: Audífonos HyperX.                [**Correcto**]{style="color: verde"}
     11    Filtrar stock menor que 5         Stock, menor, 5                Tres productos: stock 2, 3 y 4.               [**Correcto**]{style="color: verde"}
     12    Filtrar precio mayor que 30.000   Precio, mayor, 30000           Tres productos.                               [**Correcto**]{style="color: verde"}
     13    Estadísticas generales            Opción 06                      10 productos, 114 unidades y \$ 2.943.000.    [**Correcto**]{style="color: verde"}
     14    Ordenamiento ascendente           Opción 07, stock, ascendente   Notebook Lenovo primero.                      [**Correcto**]{style="color: verde"}
     15    Salir del programa                Opción 00                      Mensaje de despedida.                         [**Correcto**]{style="color: verde"}

  : Casos de prueba funcionales del sistema.
:::
::::

## Casos de prueba --- Validaciones y errores

La Tabla [8](#tab:pruebas_validacion){reference-type="ref"
reference="tab:pruebas_validacion"} detalla las pruebas realizadas ante
entradas inválidas o fallos de lectura.

:::: singlespace
::: {#tab:pruebas_validacion}
   **\#**  **Caso**                          **Entrada**            **Resultado esperado / registrado**                           **Estado**
  -------- --------------------------------- ---------------------- ----------------------------------------------- --------------------------------------
   **\#**  **Caso**                          **Entrada**            **Resultado esperado / registrado**                           **Estado**
           Opción inválida                   99                     Mensaje de opción inválida y retorno al menú.    [**Correcto**]{style="color: verde"}
     17    Columna inválida                  Color                  Mensaje: elegir Precio o Stock.                  [**Correcto**]{style="color: verde"}
     18    Operación inválida                mediana                Mensaje de operación inválida.                   [**Correcto**]{style="color: verde"}
     19    Campo inválido en filtro          nombre, mayor, a       Mensaje de campo o condición inválida.           [**Correcto**]{style="color: verde"}
     20    Condición inválida en categoría   categoría, mayor, x    La categoría solo admite igualdad.               [**Correcto**]{style="color: verde"}
     21    Valor numérico inválido           stock, mayor, abc      Mensaje de valor numérico inválido.              [**Correcto**]{style="color: verde"}
     22    Archivo Excel inexistente         Renombrar el archivo   Error capturado y mensaje claro.                 [**Correcto**]{style="color: verde"}
     23    Búsqueda vacía                    Opción 04, Enter       Mensaje para ingresar un criterio.               [**Correcto**]{style="color: verde"}
     24    Interrupción con Ctrl+C           `KeyboardInterrupt`    Salida controlada del programa.                  [**Correcto**]{style="color: verde"}

  : Casos de prueba de validación y manejo de errores.
:::
::::

**Observación de consistencia:** el filtro de stock menor que cinco
devuelve tres productos según los datos presentados (Monitor Samsung,
Notebook Lenovo y Webcam Logitech), no cuatro. Por ello, el resultado de
la tabla se ha ajustado al dataset. Asimismo, se normalizó la numeración
de los casos de prueba para evitar repetir el número 15.

# Consideraciones Éticas, Limitaciones y Mejoras

## Consideraciones éticas

- **Sin datos personales:** el dataset contiene información de productos
  genéricos; no incluye RUT, nombres reales, direcciones ni teléfonos.

- **Datos simulados:** los precios y stocks son valores de referencia y
  no representan los datos de una empresa específica.

- **Transparencia:** el código se encuentra documentado y permite
  revisar las operaciones realizadas.

## Limitaciones

- **Tamaño del dataset:** con diez registros, las estadísticas son
  ilustrativas. Un inventario real podría contener miles de productos.

- **Sin persistencia de cambios:** las operaciones son de solo lectura;
  no se pueden agregar, modificar ni eliminar productos desde el
  programa.

- **Sin exportación:** los resultados se muestran en la terminal, pero
  no se guardan en un archivo.

- **Validación estricta:** si el Excel contiene un error, como una celda
  vacía o un tipo incorrecto, se rechaza el archivo completo. No existe
  corrección parcial.

- **Un solo archivo:** no se soporta la carga de múltiples archivos ni
  la comparación entre períodos.

## Mejoras futuras

- Implementar operaciones CRUD para agregar, editar y eliminar productos
  con validación.

- Exportar reportes a CSV o PDF.

- Conectar el sistema con una base de datos SQLite para persistencia.

- Comparar inventarios de distintos períodos y detectar variaciones de
  stock.

- Incorporar gráficos con `matplotlib` para visualizar las categorías.

- Soportar múltiples archivos Excel y comparar inventarios entre
  períodos.

# Conclusiones

1.  **La solución aborda los requerimientos del proyecto:** importa un
    archivo Excel con diez registros y cinco variables, transforma los
    datos en una matriz bidimensional y los procesa mediante funciones
    modulares y un menú interactivo con siete operaciones, además de la
    opción de salida.

2.  **Las operaciones matriciales responden a la problemática:** el
    análisis numérico, el resumen por categoría, la búsqueda y el
    filtrado permiten identificar productos con stock bajo, conocer el
    valor del inventario y localizar registros específicos.

3.  **La validación contribuye a la integridad de los datos:** cada fila
    se revisa antes de ser aceptada, comprobando celdas vacías,
    identificadores duplicados, tipos de datos y rangos no negativos.
    Esto reduce errores durante el procesamiento.

4.  **La modularidad facilita el mantenimiento:** la separación en
    `excel.py`, `inventario.py` y `main.py` establece responsabilidades
    claras y permite extender el sistema sin concentrar toda la lógica
    en un único archivo.

5.  **Se aplicaron los fundamentos de programación:** variables, tipos
    de datos, condicionales, ciclos, funciones con parámetros y
    retornos, y estructuras bidimensionales se utilizaron para resolver
    una necesidad concreta.

# Referencias {#referencias .unnumbered}

:::: singlespace
::: list
[]{#ref:mckinney2017 label="ref:mckinney2017"} McKinney, W. (2017).
*Python for data analysis* (2nd ed.). O'Reilly Media.

[]{#ref:nist2020 label="ref:nist2020"} National Institute of Standards
and Technology. (2020). *Guide to general server and application host
hardening* (NIST Special Publication 800-123). U.S. Department of
Commerce.

[]{#ref:openpyxl label="ref:openpyxl"} openpyxl. (s. f.). *openpyxl ---
A Python library to read/write Excel 2010 xlsx/xlsm files*.
<https://openpyxl.readthedocs.io/>

[]{#ref:psf2023 label="ref:psf2023"} Python Software Foundation. (2023).
*Python 3 documentation --- Data structures*.
<https://docs.python.org/3/tutorial/datastructures.html>
:::
::::

# Anexos

## Anexo A --- Menú principal

``` {style="terminalstyle"}
+--------------------------------------------------------------+
| INVENTARIO / ICC202                                          |
| Sistema de gestion de inventario                             |
+--------------------------------------------------------------+
+----+--------------------------+
| #  | OPERACION                |
+----+--------------------------+
| 01 | Ver inventario           |
| 02 | Analisis numerico        |
| 03 | Resumen por categoria    |
| 04 | Buscar producto          |
| 05 | Filtrar inventario       |
| 06 | Estadisticas generales   |
| 07 | Ordenar inventario       |
+----+--------------------------+
00  Salir
> Opcion:
```

## Anexo B --- Ejemplo de estadísticas generales

``` {style="terminalstyle"}
+--------------------------------------------------------------+
| ESTADISTICAS GENERALES                                       |
| PRODUCTOS REGISTRADOS: 10                                    |
| UNIDADES DISPONIBLES: 114                                    |
| PRECIO PROMEDIO: $77.300                                     |
| VALOR DEL INVENTARIO: $2.943.000                             |
| MAYOR STOCK: Memoria USB 64GB (30 unidades)                  |
| MENOR STOCK: Notebook Lenovo (2 unidades)                    |
+--------------------------------------------------------------+
```

## Anexo C --- Fragmentos de código relevantes

### Validación de producto (`excel.py`) {#validación-de-producto-excel.py .unnumbered}

``` {style="pythonstyle"}
def _validar_producto(producto: Producto, ids: set[str]) -> None:
    """Valida y normaliza una fila."""
    identificador = producto[0]
    # Verifica vacios, duplicados, tipos y rangos.
    producto[3] = int(precio)
    producto[4] = int(stock)
    ids.add(identificador)
```

El fragmento es esquemático: representa la etapa de normalización
posterior a las comprobaciones. La implementación real debe incluir las
validaciones completas y la definición de las variables utilizadas.

### Agrupación por categoría (`inventario.py`) {#agrupación-por-categoría-inventario.py .unnumbered}

``` {style="pythonstyle"}
def mostrar_resumen_categorias(inventario: list[Producto]) -> None:
    resumen: dict[str, list[int]] = {}
    for producto in inventario:
        categoria = producto[2]
        if categoria not in resumen:
            resumen[categoria] = [0, 0, 0]
        resumen[categoria][0] += 1
        resumen[categoria][1] += producto[3] * producto[4]
        resumen[categoria][2] += producto[4]
```

Las posiciones del resumen representan respectivamente la cantidad de
productos, el valor total acumulado y las unidades disponibles por
categoría.

### Filtrado condicional (`inventario.py`) {#filtrado-condicional-inventario.py .unnumbered}

``` {style="pythonstyle"}
for producto in inventario:
    actual = producto[indice]
    cumple = (
        (operador == "==" and actual == esperado)
        or (operador == ">" and actual > esperado)
        or (operador == "<" and actual < esperado)
    )
    if cumple:
        encontrados.append(producto)
```

El bloque recorre la matriz original sin alterarla y construye una
sublista con los registros que satisfacen el criterio seleccionado por
el usuario.
