import tempfile
import unittest
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

from generar_clientes import ESTADOS, SEGMENTOS, crear_filas, generar_excel


class HojaResumenTests(unittest.TestCase):
    def test_summary_contains_totals_and_category_counts(self):
        cantidad = 25
        filas = crear_filas(cantidad, semilla=13)

        with tempfile.TemporaryDirectory() as directorio:
            destino = Path(directorio) / "clientes.xlsx"
            generar_excel(destino, cantidad=cantidad, semilla=13)
            libro = load_workbook(destino, data_only=True)
            try:
                self.assertEqual(libro.sheetnames, ["Resumen", "Clientes"])
                hoja = libro["Resumen"]
                self.assertEqual(hoja["A1"].value, "Resumen de clientes ficticios")
                self.assertEqual(hoja["B4"].value, cantidad)
                self.assertEqual(hoja["B5"].value, sum(fila[11] for fila in filas))
                self.assertEqual(hoja["B6"].value, sum(fila[12] for fila in filas))
                self.assertEqual(hoja["B6"].number_format, '"€" #,##0.00')
                self.assertEqual(hoja.freeze_panes, "A3")

                conteos_estado = Counter(fila[10] for fila in filas)
                conteos_guardados = {
                    hoja.cell(row=fila, column=1).value: hoja.cell(row=fila, column=2).value
                    for fila in range(9, 9 + len(ESTADOS))
                }
                self.assertEqual(
                    conteos_guardados,
                    {estado: conteos_estado[estado] for estado in ESTADOS},
                )

                conteos_segmento = Counter(fila[9] for fila in filas)
                conteos_guardados = {
                    hoja.cell(row=fila, column=1).value: hoja.cell(row=fila, column=2).value
                    for fila in range(14, 14 + len(SEGMENTOS))
                }
                self.assertEqual(
                    conteos_guardados,
                    {segmento: conteos_segmento[segmento] for segmento in SEGMENTOS},
                )
            finally:
                libro.close()


if __name__ == "__main__":
    unittest.main()
