"""Pruebas para las listas de validación del libro generado."""

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from generar_clientes import generar_excel


class ValidacionesExcelTests(unittest.TestCase):
    def test_incluye_listas_desplegables_para_segmento_y_estado(self):
        with tempfile.TemporaryDirectory() as directorio:
            destino = Path(directorio) / "clientes.xlsx"
            generar_excel(destino, cantidad=3, semilla=7)

            libro = load_workbook(destino)
            try:
                hoja = libro["Clientes"]
                validaciones = {
                    validacion.formula1: str(validacion.sqref)
                    for validacion in hoja.data_validations.dataValidation
                }

                self.assertEqual(
                    validaciones,
                    {
                        '"Estándar,Frecuente,Preferente"': "J2:J4",
                        '"Activo,Inactivo,En revisión"': "K2:K4",
                    },
                )
                self.assertTrue(
                    all(
                        validacion.showErrorMessage and not validacion.allow_blank
                        for validacion in hoja.data_validations.dataValidation
                    )
                )
            finally:
                libro.close()


if __name__ == "__main__":
    unittest.main()
