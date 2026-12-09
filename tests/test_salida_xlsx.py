import tempfile
import unittest
from pathlib import Path

from generar_clientes import generar_excel


class ValidacionSalidaTests(unittest.TestCase):
    def test_rejects_non_xlsx_extension_without_creating_a_file(self):
        with tempfile.TemporaryDirectory() as directorio:
            destino = Path(directorio) / "clientes.csv"

            with self.assertRaisesRegex(ValueError, r"\.xlsx"):
                generar_excel(destino, cantidad=1)

            self.assertFalse(destino.exists())

    def test_accepts_uppercase_xlsx_extension(self):
        with tempfile.TemporaryDirectory() as directorio:
            destino = Path(directorio) / "clientes.XLSX"

            resultado = generar_excel(destino, cantidad=1, semilla=1)

            self.assertEqual(resultado, destino)
            self.assertTrue(destino.is_file())


if __name__ == "__main__":
    unittest.main()
