# Generador de clientes ficticios

Script de ejemplo en Python que crea un archivo Excel (`.xlsx`) con **1.000 filas de clientes ficticios**. Los datos se generan localmente y no pertenecen a personas reales.

## Requisitos

- Python 3.10 o posterior
- Dependencias de `requirements.txt`

Instala la dependencia:

```bash
python -m pip install -r requirements.txt
```

## Uso

Genera `clientes_ficticios.xlsx` en el directorio actual, con 1.000 filas de datos y una fila adicional para los encabezados:

```bash
python generar_clientes.py
```

También puedes elegir la cantidad, la semilla aleatoria y la ruta del archivo:

```bash
python generar_clientes.py --filas 500 --semilla 7 --salida muestras/clientes.xlsx
```

La misma semilla produce los mismos datos. El directorio indicado en `--salida` se crea si todavía no existe.

## Columnas del Excel

- ID cliente
- Nombre y apellido
- Email y teléfono
- Dirección, ciudad y país
- Fecha de alta
- Segmento y estado
- Compras y gasto acumulado (EUR)

Los emails usan el dominio reservado `example.com`; los teléfonos, direcciones, ciudades y el país son marcadores ficticios. No uses estos datos para contactar personas ni como información real de clientes.

## Hoja de resumen

Cada archivo incluye una hoja `Resumen` con el total de clientes, compras y gasto acumulado, además del desglose por estado y segmento. La hoja `Clientes` conserva todas las filas detalladas.
