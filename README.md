<div align="center">

# Inventario ICC202

**Gestiona y analiza un inventario de productos desde la terminal, con datos cargados desde Excel.**

[![Estrellas](https://img.shields.io/github/stars/ale0aranda/integrativa-fundamentos-programacion-ICC202?style=for-the-badge&logo=github&label=estrellas)](https://github.com/ale0aranda/integrativa-fundamentos-programacion-ICC202/stargazers)
[![Estado de CI](https://img.shields.io/github/actions/workflow/status/ale0aranda/integrativa-fundamentos-programacion-ICC202/tests.yml?branch=main&style=for-the-badge&label=CI)](https://github.com/ale0aranda/integrativa-fundamentos-programacion-ICC202/actions/workflows/tests.yml)
![Python 3.12+](https://img.shields.io/badge/Python-3.12%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-openpyxl-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)

[Ver el informe técnico](main.md) · [Reportar un problema](https://github.com/ale0aranda/integrativa-fundamentos-programacion-ICC202/issues)

</div>

## ¿Qué es?

Una aplicación de consola escrita en Python que carga productos desde un archivo `.xlsx`, valida sus datos y ofrece herramientas sencillas para explorar el inventario. Incluye un Excel de ejemplo con datos ficticios; no requiere servicios externos ni una base de datos.

## Funcionalidades

- Consultar productos y el valor total de cada uno.
- Calcular suma, promedio, mínimo y máximo de precios o stock.
- Agrupar productos por categoría y comparar sus totales.
- Buscar por ID o nombre y filtrar por categoría, precio o stock.
- Ver estadísticas generales y ordenar por precio o disponibilidad.
- Validar encabezados, celdas vacías, IDs duplicados y valores numéricos antes de procesar el archivo.

## Inicio rápido

Necesitas Python 3.12 o posterior.

```bash
git clone https://github.com/ale0aranda/integrativa-fundamentos-programacion-ICC202.git
cd integrativa-fundamentos-programacion-ICC202
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

En Windows, activa el entorno virtual con `.venv\Scripts\activate` en lugar de `source .venv/bin/activate`.

El programa carga `data/inventario.xlsx` al iniciar. Usa la opción `00` para salir.

## Ejecutar las pruebas

```bash
python -m unittest discover -s tests -v
```

## Formato del inventario

El archivo debe tener una hoja llamada `Sheet1` y estos encabezados, en este orden:

| ID | Producto | Categoria | Precio | Stock |
| --- | --- | --- | ---: | ---: |
| 001 | Teclado mecánico | Perifericos | 25000 | 12 |

El ID debe ser único; el precio y el stock deben ser números enteros no negativos. Se aceptan archivos con al menos cinco productos.

## Estructura del proyecto

```text
├── data/inventario.xlsx  # Datos de ejemplo
├── excel.py              # Lectura y validación del Excel
├── inventario.py         # Búsqueda, filtros y análisis
├── main.py               # Menú interactivo
├── tests/                # Pruebas automatizadas
└── main.md               # Informe técnico del proyecto
```

## Contexto académico

Proyecto integrativo de **ICC202 — Fundamentos de la Programación**, Ingeniería Civil en Informática y Computación. Desarrollado por Martin Aranda, Abriham Aponte y Natalia Molina.

---

<div align="center">

Si te resulta útil, puedes dejar una ⭐ en el repositorio.

</div>
