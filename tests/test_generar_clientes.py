import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from generar_clientes import HEADERS, crear_filas, generar_excel


class CrearFilasTests(unittest.TestCase):
    def test_same_seed_returns_same_rows(self):
        self.assertEqual(crear_filas(20, semilla=7), crear_filas(20, semilla=7))

    def test_rejects_non_positive_row_count(self):
        for cantidad in (0, -1):
            with self.subTest(cantidad=cantidad):
                with self.assertRaises(ValueError):
                    crear_filas(cantidad)

    def test_ids_and_emails_are_unique_and_use_reserved_domain(self):
        filas = crear_filas(100, semilla=11)
        ids = [fila[0] for fila in filas]
        emails = [fila[3] for fila in filas]

        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(len(emails), len(set(emails)))
        self.assertTrue(all(email.endswith("@example.com") for email in emails))

    def test_spend_is_non_negative_and_zero_when_there_are_no_purchases(self):
        for fila in crear_filas(100, semilla=42):
            compras, gasto = fila[11], fila[12]
            self.assertGreaterEqual(gasto, 0)
            self.assertLessEqual(gasto, compras * 250)
            if compras == 0:
                self.assertEqual(gasto, 0.0)


class GenerarExcelTests(unittest.TestCase):
    def test_creates_a_structured_workbook_and_parent_directory(self):
        with tempfile.TemporaryDirectory() as directorio:
            destino = Path(directorio) / "anidados" / "clientes.xlsx"
            resultado = generar_excel(destino, cantidad=3, semilla=7)

            self.assertEqual(resultado, destino)
            self.assertTrue(destino.is_file())

            libro = load_workbook(destino, data_only=True)
            try:
                hoja = libro["Clientes"]
                self.assertEqual(libro.sheetnames, ["Clientes"])
                self.assertEqual(hoja.max_row, 4)
                self.assertEqual([celda.value for celda in hoja[1]], HEADERS)
                self.assertEqual(hoja.freeze_panes, "A2")
                self.assertEqual(set(hoja.tables), {"TablaClientes"})
                self.assertEqual(hoja["A2"].value, "CL-000001")
            finally:
                libro.close()


if __name__ == "__main__":
    unittest.main()
