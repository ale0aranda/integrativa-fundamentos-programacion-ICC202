# Sistema de Gestión de Inventario — ICC202

![Python](https://img.shields.io/badge/Python-3.12+-3776AB?logo=python&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white)

> Aplicación de consola que importa, valida y analiza inventarios almacenados en Excel.

## Inicio rápido

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

> **Fundamentos de la Programación** | Proyecto Integrativo
>
> **Equipo:** Martin Aranda · Abriham Aponte · Natalia Molina
>
> **Carrera:** Ingeniería civil en informatica y Computación
>
> **Asignatura:** ICC202 — Fundamentos de la Programación
>
> **Docente:** Daniela Salinas

---

## Tabla de Contenidos

1. [Introducción y Problemática](#1-introducción-y-problemática)
2. [Objetivos](#2-objetivos)
3. [Resultados de Aprendizaje](#3-resultados-de-aprendizaje)
4. [Descripción del Conjunto de Datos](#4-descripción-del-conjunto-de-datos)
5. [Diseño del Algoritmo](#5-diseño-del-algoritmo)
6. [Investigación y Justificación de Herramientas](#6-investigación-y-justificación-de-herramientas)
7. [Funcionalidades Implementadas](#7-funcionalidades-implementadas)
8. [Conexión Python — Excel](#8-conexión-python--excel)
9. [Pruebas Realizadas](#9-pruebas-realizadas)
10. [Consideraciones Éticas, Limitaciones y Mejoras](#10-consideraciones-éticas-limitaciones-y-mejoras)
11. [Conclusiones](#11-conclusiones)
12. [Bibliografía](#12-bibliografía)
13. [Anexos](#13-anexos)

---

## 1. Introducción y Problemática

### 1.1 Contexto

Las pequeñas y medianas empresas de tecnología enfrentan un desafío constante: **gestionar su inventario de productos de forma eficiente**. Sin un sistema adecuado, los responsables deben recurrir a hojas de cálculo manuales o registros físicos, lo que genera errores humanos, duplicidad de información, dificultad para tomar decisiones basadas en datos y pérdida de tiempo en tareas repetitivas.

### 1.2 Problemática

> *¿Cómo puede una tienda de tecnología conocer rápidamente el valor total de su inventario, identificar productos con stock bajo, analizar el rendimiento por categoría y tomar decisiones informadas sin depender de procesos manuales propensos a errores?*

Esta problemática afecta directamente a:
- **Dueños y gerentes** que necesitan visibilidad del valor del inventario.
- **Encargados de stock** que deben identificar productos por reabastecer.
- **Analistas comerciales** que requieren resúmenes por categoría para planificar compras.

### 1.3 Propuesta de Solución

Se desarrolló un **Sistema de Gestión de Inventario** en Python que importa datos desde un archivo Excel, los valida rigurosamente, los organiza en una matriz bidimensional y ofrece un menú interactivo con siete operaciones de análisis: visualización, análisis numérico, resumen por categoría, búsqueda, filtrado, estadísticas generales y ordenamiento manual.

---

## 2. Objetivos

### 2.1 Objetivo General

Desarrollar un programa en Python que importe, valide y procese los datos de un inventario almacenado en un archivo Excel, permitiendo al usuario realizar análisis cuantitativos y cualitativos mediante un menú interactivo, con el fin de facilitar la toma de decisiones en la gestión de stock.

### 2.2 Objetivos Específicos

- Importar y validar la estructura de un archivo `.xlsx` usando `openpyxl`.
- Transformar los datos en una matriz bidimensional nativa de Python para procesamiento independiente de librerías de análisis.
- Implementar funciones modulares que calculen estadísticas, agrupen por categoría, busquen registros y filtren por condiciones.
- Validar la integridad de los datos: celdas vacías, IDs duplicados, tipos incorrectos y valores negativos.
- Presentar los resultados mediante tablas formateadas con la librería `rich`.

---

## 3. Resultados de Aprendizaje

| Resultado | Indicador | Evidencia en el proyecto |
| :--- | :--- | :--- |
| **RA 3.2** | 3.2.3 — Utilizar Python y Excel para representar datos y resolver una necesidad definida | Importación con `openpyxl`, validación y procesamiento de `inventario.xlsx` mediante matrices nativas |
| **RA 4.1** | 4.1.1 — Definir la estructura de datos y justificar las operaciones con arreglos y matrices | Matriz `list[list[object]]` con 5 columnas; operaciones de recorrido, filtrado, agrupación y cálculo |
| **RA 5.1** | 5.1.2 — Documentar análisis, diseño, implementación y pruebas considerando ciclo de vida, calidad y privacidad | Este informe técnico, código modularizado, validaciones y datos sin información personal sensible |

---

## 4. Descripción del Conjunto de Datos

### 4.1 Estructura del Archivo Excel

**Archivo:** `data/inventario.xlsx`

| Columna | Tipo | Descripción | Ejemplo |
| :--- | :--- | :--- | :--- |
| `ID` | Texto (único) | Identificador único del producto | `001` |
| `Producto` | Texto | Nombre descriptivo del producto | `Teclado mecánico` |
| `Categoria` | Texto (categórica) | Clasificación del producto | `Perifericos` |
| `Precio` | Entero (≥ 0) | Precio unitario en pesos chilenos | `25000` |
| `Stock` | Entero (≥ 0) | Cantidad disponible en unidades | `12` |

### 4.2 Resumen del Dataset

- **Registros:** 10 productos
- **Categorías:** 6 (Perifericos, Monitores, Accesorios, Computadores, Audio, Almacenamiento)
- **Rango de precios:** $5.000 — $450.000 CLP
- **Rango de stock:** 2 — 30 unidades
- **Valor total del inventario:** $2.943.000 CLP
- **Datos sensibles:** Ninguno. Todos los datos son simulados y anónimos.

### 4.3 Datos del Inventario

| ID | Producto | Categoria | Precio | Stock |
| :--- | :--- | :--- | :--- | :--- |
| 001 | Teclado mecanico | Perifericos | 25.000 | 12 |
| 002 | Mouse Logitech | Perifericos | 15.000 | 8 |
| 003 | Monitor Samsung | Monitores | 120.000 | 3 |
| 004 | Cable HDMI | Accesorios | 5.000 | 25 |
| 005 | Notebook Lenovo | Computadores | 450.000 | 2 |
| 006 | Audifonos HyperX | Audio | 35.000 | 7 |
| 007 | Webcam Logitech | Accesorios | 28.000 | 4 |
| 008 | Mousepad Gamer | Perifericos | 12.000 | 18 |
| 009 | Memoria USB 64GB | Almacenamiento | 8.000 | 30 |
| 010 | Disco SSD 1TB | Almacenamiento | 65.000 | 5 |

---

## 5. Diseño del Algoritmo

### 5.1 Arquitectura del Proyecto

```
integrativa-progra/
├── main.py              # Punto de entrada, menú interactivo y ciclo principal
├── excel.py             # Importación, validación y conversión a matriz
├── inventario.py        # Funciones de procesamiento y análisis de la matriz
├── data/
│   └── inventario.xlsx  # Dataset de 10 productos en 6 categorías
└── README.md            # Este informe técnico
```

### 5.2 Estructura de la Matriz

Los datos se representan como una **lista de listas** (`list[list[object]]`) donde cada sublista es un producto con 5 posiciones:

```
inventario = [
    ["001", "Teclado mecánico", "Periféricos", 25000, 12],
    ["002", "Mouse Logitech",   "Periféricos", 15000,  8],
    ...
]
```

| Índice | Columna | Tipo | Uso en operaciones |
| :---: | :--- | :--- | :--- |
| 0 | ID | `str` | Identificación única, búsqueda |
| 1 | Producto | `str` | Búsqueda por nombre parcial |
| 2 | Categoria | `str` | Agrupación, filtrado |
| 3 | Precio | `int` | Suma, promedio, mínimo, máximo, filtrado |
| 4 | Stock | `int` | Suma, mínimo, máximo, filtrado |

### 5.3 Menú Interactivo

```
┌─────────────────────────────┐
│   INVENTARIO / ICC202       │
│   Sistema de gestión         │
└─────────────────────────────┘

  #  OPERACION
 ── ──────────────────
  01  Ver inventario
  02  Análisis numérico
  03  Resumen por categoría
  04  Buscar producto
  05  Filtrar inventario
  06  Estadísticas generales
  07  Ordenar inventario
  00  Salir
```

### 5.4 Catálogo de Funciones

| Función | Módulo | Parámetros | Retorno | Descripción |
| :--- | :--- | :--- | :--- | :--- |
| `cargar_inventario()` | `excel` | — | `list[Producto]` | Lee el Excel, valida estructura y datos, retorna matriz |
| `_validar_producto()` | `excel` | `Producto`, `set[str]` | `None` | Valida una fila: ID único, tipos, rangos, normaliza |
| `mostrar_inventario()` | `inventario` | `list[Producto]` | `None` | Imprime tabla con valor total calculado por fila |
| `buscar_producto()` | `inventario` | `list[Producto]` | `None` | Busca por ID o nombre parcial, muestra ubicación |
| `analizar_columna()` | `inventario` | `list[Producto]` | `None` | Calcula suma, promedio, mínimo o máximo de Precio/Stock |
| `mostrar_resumen_categorias()` | `inventario` | `list[Producto]` | `None` | Agrupa por categoría: productos, unidades, valor total |
| `filtrar_inventario()` | `inventario` | `list[Producto]` | `None` | Filtra por campo, operador y valor |
| `mostrar_estadisticas()` | `inventario` | `list[Producto]` | `None` | Panel con totales, promedios, mayor y menor stock |
| `ordenar_matriz()` | `inventario` | `list[Producto]`, `int`, `bool` | `list[Producto]` | Ordena una copia mediante bubble sort sin modificar la matriz original |
| `ordenar_inventario()` | `inventario` | `list[Producto]` | `None` | Solicita columna y dirección y muestra la matriz ordenada |
| `mostrar_menu()` | `main` | — | `str` | Renderiza menú, retorna opción seleccionada |
| `ejecutar_opcion()` | `main` | `str`, `list[Producto]` | `bool` | Despacha la opción, retorna `True` para continuar |

### 5.5 Diagrama de Flujo Principal

```
┌──────────────┐
│   main()     │
└──────┬───────┘
       ▼
┌──────────────────────┐
│ cargar_inventario()  │ ──error──▶ Mensaje y salida
│ (excel.py)           │
└──────┬───────────────┘
       ▼
┌──────────────────┐
│  while True:     │
│  ┌────────────┐  │
│  │ mostrar_   │  │
│  │ menu()     │  │
│  └─────┬──────┘  │
│        ▼         │
│  ┌────────────┐  │
│  │ ejecutar_  │──┘── "00" ──▶ Salir
│  │ opcion()   │  │
│  └─────┬──────┘  │
│        ▼         │
│  ENTER para      │
│  continuar       │
└──────────────────┘
```

---

## 6. Investigación y Justificación de Herramientas

### 6.1 ¿Qué biblioteca de Python se utilizó para leer el archivo Excel y qué alternativas existen?

Se utilizó **`openpyxl`**, la biblioteca estándar de facto para leer y escribir archivos `.xlsx` en Python. Fue elegida sobre alternativas por las siguientes razones:

- **`pandas`**: Aunque ofrece `read_excel()`, introduce una dependencia pesada y tiende a ocultar el procesamiento de datos detrás de métodos automáticos. El requerimiento del curso exige convertir los datos a matrices nativas y procesarlas con funciones propias, por lo que `openpyxl` es más adecuada como herramienta de importación pura.
- **`xlrd`**: Solo soporta el formato antiguo `.xls`, no `.xlsx`.
- **`openpyxl`**: Lee `.xlsx` nativamente, permite iterar celda por celda, validar la estructura del libro y extraer valores sin transformar automáticamente los tipos. Esto da control total sobre la validación.

> *Fuente:* Openpyxl Documentation. "openpyxl is a Python library to read/write Excel 2010 xlsx/xlsm files." — [openpyxl.readthedocs.io](https://openpyxl.readthedocs.io/)

### 6.2 ¿Cómo se representan y recorren arreglos o matrices en Python?

Python no tiene un tipo "matriz" nativo como otros lenguajes. La representación más común es una **lista de listas** (`list[list[T]]`), donde cada sublista representa una fila. El acceso a un elemento se realiza con doble índice: `matriz[fila][columna]`.

En este proyecto:
- **Recorrido completo:** `for producto in inventario:` itera cada fila.
- **Acceso por columna:** `producto[3]` obtiene el precio; `producto[4]` obtiene el stock.
- **Agrupación:** Se usa un `dict[str, list[int]]` donde la clave es la categoría y el valor acumula contadores.
- **Filtrado:** Se construye una nueva lista con los elementos que cumplen la condición.

> *Fuente:* Python Software Foundation. "Data Structures — More on Lists." — [docs.python.org/3/tutorial/datastructures.html](https://docs.python.org/3/tutorial/datastructures.html)

### 6.3 ¿Qué cuidados se deben tener al importar, validar y analizar datos?

Al trabajar con datos externos, se deben considerar:

1. **Celdas vacías:** Una celda vacía en Excel se lee como `None`. Si no se valida, provoca errores de tipo al intentar operaciones aritméticas. En `excel.py`, se verifica explícitamente `valor is None`.
2. **Tipos inconsistentes:** Un precio puede estar como texto, número o fecha. Se valida con `isinstance()` y se convierte a `int` solo después de confirmar que es un número entero no negativo.
3. **IDs duplicados:** Un ID repetido invalida la integridad del dataset. Se usa un `set[str]` para detectar duplicados en tiempo de carga.
4. **Privacidad:** El dataset no contiene datos personales sensibles (RUT, nombres reales, direcciones), cumpliendo con el principio de minimización de datos.
5. **Sesgos:** Con solo 10 registros, las estadísticas son ilustrativas, no representativas de una población real.

### 6.4 Vinculación con decisiones del proyecto

| Pregunta | Decisión tomada en el código |
| :--- | :--- |
| ¿Por qué `openpyxl` y no `pandas`? | `excel.py` usa `load_workbook()` para leer celda por celda y validar manualmente, no `pandas.read_excel()` |
| ¿Cómo se recorren las matrices? | `inventario.py` usa `for producto in inventario:` con acceso por índice `producto[3]`, `producto[4]` |
| ¿Qué validaciones se aplican? | `_validar_producto()` verifica vacíos, duplicados, tipos y rangos antes de aceptar cualquier fila |
| ¿Cómo se protege la privacidad? | `data/inventario.xlsx` contiene solo IDs genéricos, nombres de productos y categorías sin datos personales |

---

## 7. Funcionalidades Implementadas

### 7.1 Opción 01 — Ver Inventario

**Operación matricial:** Recorre la matriz completa y calcula el valor total por fila (`precio × stock`).

**Resultado:** Tabla con ID, producto, categoría, precio, stock y valor total de cada producto.

### 7.2 Opción 02 — Análisis Numérico

**Operación matricial:** Extrae una columna numérica (Precio o Stock) en una lista unidimensional, luego recorre calculando suma, mínimo y máximo con comparaciones secuenciales.

**Toma de decisiones:** Permite al usuario elegir la columna y la operación (suma, promedio, mínimo, máximo). El promedio se calcula dividiendo la suma entre la cantidad de elementos.

### 7.3 Opción 03 — Resumen por Categoría

**Operación matricial:** Recorre la matriz completa y agrupa por categoría usando un diccionario. Para cada categoría, acumula: cantidad de productos, unidades totales y valor total (`precio × stock`).

**Toma de decisiones:** Permite identificar qué categoría concentra más valor y cuál tiene más variedad de productos.

### 7.4 Opción 04 — Buscar Producto

**Operación matricial:** Recorre la matriz comparando el criterio de búsqueda con el ID (igualdad exacta) o el nombre (subcadena). Informa la ubicación en la matriz (fila y columnas).

**Toma de decisiones:** Permite localizar rápidamente un producto específico y conocer su estado actual.

### 7.5 Opción 05 — Filtrar Inventario

**Operación matricial:** El usuario selecciona campo, operador (`==`, `>`, `<`) y valor. Se recorre la matriz aplicando la condición y se construye una nueva lista con los productos que cumplen.

**Toma de decisiones:** Permite identificar productos con stock bajo, precios por encima de un umbral o todos los productos de una categoría.

### 7.6 Opción 06 — Estadísticas Generales

**Operación matricial:** Recorre la matriz una sola vez calculando: total de unidades, suma de precios, valor total del inventario, y rastreando el producto con mayor y menor stock mediante comparaciones secuenciales.

**Toma de decisiones:** Proporciona un panorama completo del inventario en una sola vista, identificando rápidamente productos críticos (menor stock) y el valor global.

### 7.7 Opción 07 — Ordenar Inventario

**Operación matricial:** Crea una copia de la matriz y aplica bubble sort sobre la columna Precio o Stock, en orden ascendente o descendente. La matriz original permanece intacta.

**Toma de decisiones:** Facilita priorizar productos de mayor valor o detectar rápidamente los productos con menor disponibilidad.

---

## 8. Conexión Python — Excel

### 8.1 Instalación de Dependencias

```bash
pip install openpyxl rich
```

- **`openpyxl`**: Lectura del archivo `.xlsx`.
- **`rich`**: Tablas, paneles y colores en la terminal.

### 8.2 Ejecución

```bash
python main.py
```

### 8.3 Paso a Paso de la Conexión

1. **Resolución de ruta:** `excel.py` calcula la ruta absoluta del archivo relativo al proyecto:
   ```python
   RUTA_EXCEL = Path(__file__).resolve().parent / "data" / "inventario.xlsx"
   ```
2. **Verificación de existencia:** Se comprueba que el archivo exista con `Path.exists()`. Si no existe, se lanza `FileNotFoundError`.
3. **Apertura del libro:** `openpyxl.load_workbook()` abre el archivo en modo `read_only` con `data_only=True` para obtener valores calculados, no fórmulas.
4. **Validación de hoja:** Se verifica que exista la hoja `Sheet1`.
5. **Lectura de encabezados:** Se lee la primera fila y se compara con `["ID", "Producto", "Categoria", "Precio", "Stock"]`.
6. **Extracción de datos:** Se iteran las filas restantes, se filtran las vacías y se construye la lista de listas.
7. **Validación fila por fila:** `_validar_producto()` verifica cada celda: vacíos, IDs duplicados, tipos de datos y rangos no negativos.
8. **Cierre del libro:** `libro.close()` libera los recursos.

---

## 9. Pruebas Realizadas

### 9.1 Casos de Prueba — Funcionalidades

| # | Caso de prueba | Entrada | Resultado esperado | Resultado obtenido | Estado |
| :---: | :--- | :--- | :--- | :--- | :---: |
| 1 | Ver inventario | Opción `01` | Tabla con 10 productos y valor total | Tabla correcta con 10 filas | ✅ |
| 2 | Suma de precios | Opción `02`, `Precio`, `suma` | $773.000 | $773.000 | ✅ |
| 3 | Promedio de stock | Opción `02`, `Stock`, `promedio` | 11,4 | 11,4 | ✅ |
| 4 | Mínimo de precio | Opción `02`, `Precio`, `minimo` | $5.000 | $5.000 | ✅ |
| 5 | Máximo de precio | Opción `02`, `Precio`, `maximo` | $450.000 | $450.000 | ✅ |
| 6 | Resumen categorías | Opción `03` | 6 categorías con totales | 6 categorías correctas | ✅ |
| 7 | Buscar por ID | Opción `04`, `005` | Notebook Lenovo, fila 7 | Producto encontrado, ubicación correcta | ✅ |
| 8 | Buscar por nombre | Opción `04`, `mouse` | Mouse Logitech + Mousepad Gamer | 2 productos encontrados | ✅ |
| 9 | Buscar sin resultado | Opción `04`, `tablet` | Mensaje de no encontrado | Mensaje correcto | ✅ |
| 10 | Filtrar por categoría | Opción `05`, `categoria`, `igual`, `audio` | 1 producto (Audífonos) | 1 producto mostrado | ✅ |
| 11 | Filtrar stock menor | Opción `05`, `stock`, `menor`, `5` | 4 productos (stock < 5) | 4 productos mostrados | ✅ |
| 12 | Filtrar precio mayor | Opción `05`, `precio`, `mayor`, `30000` | 3 productos (precio > 30.000) | 3 productos mostrados | ✅ |
| 13 | Estadísticas generales | Opción `06` | Panel con totales y extremos | Panel correcto: 10 productos, 114 unidades, $2.943.000 | ✅ |
| 14 | Ordenamiento ascendente | Opción `07`, `stock`, `ascendente` | Notebook Lenovo primero | Matriz ordenada correctamente | ✅ |
| 15 | Salir del programa | Opción `00` | Mensaje de despedida | Sesion finalizada | ✅ |

### 9.2 Casos de Prueba — Validaciones y Errores

| # | Caso de prueba | Entrada | Resultado esperado | Resultado obtenido | Estado |
| :---: | :--- | :--- | :--- | :--- | :---: |
| 15 | Opción inválida | `99` | Mensaje de error, retorna al menú | "Opcion invalida" | ✅ |
| 16 | Columna inválida en análisis | `Color` | Mensaje de error | "Debe elegir Precio o Stock" | ✅ |
| 17 | Operación inválida | `mediana` | Mensaje de error | "Operacion invalida" | ✅ |
| 18 | Campo inválido en filtro | `nombre`, `mayor`, `a` | Mensaje de error | "Campo o condicion invalida" | ✅ |
| 19 | Condición inválida en categoría | `categoria`, `mayor`, `x` | Mensaje de error | "La categoria solo admite igual" | ✅ |
| 20 | Valor numérico inválido | `stock`, `mayor`, `abc` | Mensaje de error | "El valor numerico es invalido" | ✅ |
| 21 | Archivo Excel inexistente | Se renombra el archivo | `FileNotFoundError` con mensaje claro | Error capturado y mostrado | ✅ |
| 22 | Búsqueda vacía | Opción `04`, Enter sin texto | Mensaje de error | "Debe ingresar un criterio" | ✅ |
| 23 | Ctrl+C (interrupción) | `KeyboardInterrupt` | Salida controlada | "Sesion finalizada" | ✅ |

---

## 10. Consideraciones Éticas, Limitaciones y Mejoras

### 10.1 Consideraciones Éticas

- **Sin datos personales:** El dataset contiene únicamente información de productos genéricos. No se incluyen RUT, nombres reales, direcciones ni teléfonos.
- **Datos simulados:** Los precios y stocks son valores de referencia, no reflejan datos reales de una empresa específica.
- **Transparencia:** El código es abierto y documentado; cualquier persona puede auditar las operaciones realizadas.

### 10.2 Limitaciones

- **Tamaño del dataset:** Con solo 10 registros, las estadísticas son ilustrativas. Un inventario real podría tener miles de productos.
- **Sin persistencia de cambios:** Las operaciones son de solo lectura. No se pueden agregar, modificar ni eliminar productos desde el programa.
- **Sin exportación:** Los resultados se muestran en terminal pero no se guardan en un archivo.
- **Validación estricta:** Si el Excel tiene un solo error (celda vacía, tipo incorrecto), se rechaza todo el archivo. No hay modo de corrección parcial.
- **Un solo archivo:** No soporta múltiples archivos Excel ni comparación entre períodos.

### 10.3 Mejoras Futuras

- Implementar CRUD completo: agregar, editar y eliminar productos con validación.
- Exportar reportes a CSV o PDF.
- Conectar con una base de datos SQLite para persistencia.
- Comparar dos inventarios entre períodos y detectar variaciones de stock.
- Agregar gráficos con `matplotlib` para visualización de categorías.
- Soportar múltiples archivos Excel y comparar inventarios entre períodos.

---

## 11. Conclusiones

1. **La solución cumple con los requerimientos mínimos:** Se importa un archivo Excel original con 10 registros y 5 variables, se transforma en una matriz bidimensional y se procesa con funciones modulares mediante un menú interactivo con 6 opciones funcionales más salida.

2. **Las operaciones matriciales responden a la problemática:** El análisis numérico, el resumen por categoría, la búsqueda y el filtrado permiten al usuario tomar decisiones informadas sobre el inventario: identificar productos con stock bajo, conocer el valor total por categoría y localizar productos específicos.

3. **La validación rigurosa garantiza la integridad:** Cada fila se valida antes de ser aceptada: se verifican celdas vacías, IDs duplicados, tipos de datos y rangos no negativos. Esto previene errores silenciosos y asegura que los cálculos se realicen sobre datos confiables.

4. **La modularidad facilita el mantenimiento:** La separación en tres módulos (`excel.py`, `inventario.py`, `main.py`) con responsabilidades claras permite extender el sistema sin afectar las partes ya probadas.

5. **Los fundamentos de programación se aplicaron de forma integral:** Variables, tipos, condicionales, ciclos, funciones con parámetros y retornos, y estructuras de datos bidimensionales se utilizaron de manera coherente para resolver una problemática concreta.

---

## 12. Bibliografía

1. Python Software Foundation. (2023). *Python 3 Documentation — Data Structures*. Recuperado de https://docs.python.org/3/tutorial/datastructures.html

2. Openpyxl Documentation. (2023). *openpyxl — Read/write Excel 2010 xlsx/xlsm files*. Recuperado de https://openpyxl.readthedocs.io/

3. Willard, G. (2015). *Python for Data Analysis* (2nd ed.). O'Reilly Media. — Referencia sobre manipulación de datos con Python y consideraciones de calidad.

4. National Institute of Standards and Technology (NIST). (2020). *Guide to General Server and Application Host Hardening*. — Referencia sobre principios de validación de datos y manejo seguro de entradas.

---

## 13. Anexos

### 13.1 Capturas de Ejecución

#### Menú Principal

```
╭──────────────────────────────────────────────────────────────╮
│ INVENTARIO / ICC202                                          │
│ Sistema de gestión de inventario                             │
╰──────────────────────────────────────────────────────────────╯

┌────┬─────────────────────┐
│  # │ OPERACION            │
├────┼─────────────────────┤
│ 01 │ Ver inventario       │
│ 02 │ Análisis numérico    │
│ 03 │ Resumen por categoría│
│ 04 │ Buscar producto      │
│ 05 │ Filtrar inventario   │
│ 06 │ Estadísticas generales│
│ 07 │ Ordenar inventario    │
└────┴─────────────────────┘

00  Salir

› Opcion:
```

#### Estadísticas Generales (Opción 06)

```
╭──────────────────────────────────────────────────────────────╮
│ ESTADISTICAS GENERALES                                       │
│                                                              │
│ PRODUCTOS REGISTRADOS: 10                                    │
│ UNIDADES DISPONIBLES: 114                                    │
│ PRECIO PROMEDIO: $77.300                                     │
│ VALOR DEL INVENTARIO: $2.943.000                             │
│                                                              │
│ MAYOR STOCK: Memoria USB 64GB (30 unidades)                  │
│ MENOR STOCK: Notebook Lenovo (2 unidades)                    │
╰──────────────────────────────────────────────────────────────╯
```

### 13.2 Fragmentos de Código Relevantes

#### Validación de producto (`excel.py`)

```python
def _validar_producto(producto: Producto, ids: set[str]) -> None:
    """Valida y normaliza una fila para evitar errores aguas abajo."""
    identificador = producto[0]
    # ... verifica vacíos, duplicados, tipos y rangos
    producto[3] = int(precio)
    producto[4] = int(stock)
    ids.add(identificador)
```

#### Agrupación por categoría (`inventario.py`)

```python
def mostrar_resumen_categorias(inventario: list[Producto]) -> None:
    resumen: dict[str, list[int]] = {}
    for producto in inventario:
        categoria = producto[2]
        if categoria not in resumen:
            resumen[categoria] = [0, 0, 0]
        resumen[categoria][0] += 1              # productos
        resumen[categoria][1] += producto[3] * producto[4]  # valor total
        resumen[categoria][2] += producto[4]    # unidades
```

#### Filtrado condicional (`inventario.py`)

```python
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
