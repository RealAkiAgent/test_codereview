#!/usr/bin/env python3
"""Genera un Excel de clientes completamente ficticios."""

from __future__ import annotations

import argparse
import random
from collections import Counter
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

HEADERS = [
    "ID cliente",
    "Nombre",
    "Apellido",
    "Email",
    "Teléfono",
    "Dirección",
    "Ciudad",
    "País",
    "Fecha de alta",
    "Segmento",
    "Estado",
    "Compras",
    "Gasto acumulado (EUR)",
]

NOMBRES = [
    "Alba", "Alejandro", "Amalia", "Andrés", "Camila", "Carlos", "Carmen",
    "Clara", "Daniel", "Elena", "Emilia", "Gabriel", "Inés", "Javier",
    "Julia", "Lucía", "Mateo", "Noa", "Pablo", "Sofía",
]
APELLIDOS = [
    "Acosta", "Alonso", "Benítez", "Castro", "Cruz", "Díaz", "Flores",
    "García", "Herrera", "Iglesias", "López", "Martín", "Molina", "Navarro",
    "Ortiz", "Pérez", "Reyes", "Romero", "Ruiz", "Suárez",
]
CIUDADES_FICTICIAS = [
    "Villa Ejemplo", "Puerto Demo", "Ciudad Muestra", "Pueblo Modelo",
    "Nueva Prueba", "Valle Ficticio", "Costa Sintética", "Río de Prueba",
]
SEGMENTOS = ["Estándar", "Frecuente", "Preferente"]
ESTADOS = ["Activo", "Inactivo", "En revisión"]
FECHA_INICIO = date(2020, 1, 1)
FECHA_FIN = date(2026, 12, 9)


def crear_filas(cantidad: int, semilla: int = 42) -> list[list[object]]:
    """Devuelve filas reproducibles con valores de demostración, no reales."""
    if cantidad < 1:
        raise ValueError("La cantidad de filas debe ser al menos 1.")

    rng = random.Random(semilla)
    dias_disponibles = (FECHA_FIN - FECHA_INICIO).days
    filas = []

    for numero in range(1, cantidad + 1):
        nombre = rng.choice(NOMBRES)
        apellido = rng.choice(APELLIDOS)
        compras = rng.randint(0, 80)
        gasto = round(rng.uniform(0, compras * 250), 2) if compras else 0.0
        fecha_alta = FECHA_INICIO + timedelta(days=rng.randint(0, dias_disponibles))

        filas.append([
            f"CL-{numero:06d}",
            nombre,
            apellido,
            f"cliente{numero:04d}@example.com",
            f"000-000-{numero:04d}",
            f"Calle Ficticia {rng.randint(1, 9999)}",
            rng.choice(CIUDADES_FICTICIAS),
            "País de ejemplo",
            fecha_alta,
            rng.choice(SEGMENTOS),
            rng.choices(ESTADOS, weights=[80, 15, 5], k=1)[0],
            compras,
            gasto,
        ])

    return filas


def _agregar_hoja_resumen(libro: Workbook, filas: list[list[object]]) -> None:
    """Añade métricas de las filas generadas al principio del libro."""
    hoja = libro.create_sheet("Resumen", index=0)
    hoja.sheet_view.showGridLines = False
    hoja["A1"] = "Resumen de clientes ficticios"
    hoja["A1"].font = Font(bold=True, size=14)

    hoja.append([])
    hoja.append(["Métrica", "Valor"])
    hoja.append(["Clientes generados", len(filas)])
    hoja.append(["Compras totales", sum(int(fila[11]) for fila in filas)])
    hoja.append(["Gasto acumulado (EUR)", sum(float(fila[12]) for fila in filas)])
    hoja["A3"].font = Font(bold=True)
    hoja["B3"].font = Font(bold=True)
    hoja["B6"].number_format = '"€" #,##0.00'

    conteos_estado = Counter(str(fila[10]) for fila in filas)
    hoja.append([])
    hoja.append(["Clientes por estado", "Cantidad"])
    for celda in hoja[8]:
        celda.font = Font(bold=True)
    for estado in ESTADOS:
        hoja.append([estado, conteos_estado[estado]])

    conteos_segmento = Counter(str(fila[9]) for fila in filas)
    hoja.append([])
    hoja.append(["Clientes por segmento", "Cantidad"])
    for celda in hoja[13]:
        celda.font = Font(bold=True)
    for segmento in SEGMENTOS:
        hoja.append([segmento, conteos_segmento[segmento]])

    hoja.column_dimensions["A"].width = 32
    hoja.column_dimensions["B"].width = 22
    hoja.freeze_panes = "A3"


def generar_excel(destino: Path, cantidad: int = 1000, semilla: int = 42) -> Path:
    """Crea el libro de Excel y devuelve la ruta del archivo generado."""
    filas = crear_filas(cantidad, semilla)
    destino.parent.mkdir(parents=True, exist_ok=True)

    libro = Workbook()
    hoja = libro.active
    hoja.title = "Clientes"
    hoja.append(HEADERS)
    for fila in filas:
        hoja.append(fila)

    hoja.freeze_panes = "A2"
    hoja.sheet_view.showGridLines = False

    anchos = [16, 16, 18, 30, 18, 24, 22, 20, 16, 16, 16, 12, 25]
    for indice, ancho in enumerate(anchos, start=1):
        hoja.column_dimensions[get_column_letter(indice)].width = ancho

    for celda in hoja[1]:
        celda.font = Font(bold=True)

    for fila in hoja.iter_rows(min_row=2, min_col=9, max_col=9):
        fila[0].number_format = "yyyy-mm-dd"
    for fila in hoja.iter_rows(min_row=2, min_col=13, max_col=13):
        fila[0].number_format = '"€" #,##0.00'

    ultima_columna = get_column_letter(len(HEADERS))
    tabla = Table(displayName="TablaClientes", ref=f"A1:{ultima_columna}{cantidad + 1}")
    tabla.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    hoja.add_table(tabla)
    _agregar_hoja_resumen(libro, filas)
    libro.active = libro.sheetnames.index("Resumen")

    libro.save(destino)
    return destino


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Genera un Excel con clientes ficticios para pruebas y demostraciones."
    )
    parser.add_argument(
        "--filas", type=int, default=1000,
        help="cantidad de filas de datos (por defecto: 1000)",
    )
    parser.add_argument(
        "--semilla", type=int, default=42,
        help="semilla aleatoria para repetir los mismos datos (por defecto: 42)",
    )
    parser.add_argument(
        "--salida", type=Path, default=Path("clientes_ficticios.xlsx"),
        help="ruta del archivo .xlsx (por defecto: clientes_ficticios.xlsx)",
    )
    args = parser.parse_args()

    if args.filas < 1:
        parser.error("--filas debe ser un entero mayor que cero.")

    destino = generar_excel(args.salida, args.filas, args.semilla)
    print(f"Excel generado: {destino} ({args.filas} filas de datos)")


if __name__ == "__main__":
    main()
