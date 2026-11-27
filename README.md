# Rastreador de gastos

Aplicación de línea de comandos en Python para registrar tus gastos personales. Guarda todo en una base de datos SQLite local (`gastos.db`), así que no necesitas servidores ni cuentas.

## Instalación

Requiere Python 3.9 o superior.

```bash
pip install -r requirements.txt
```

`openpyxl` solo se necesita para exportar a Excel; `pytest` solo para las pruebas. El resto funciona con la biblioteca estándar.

## Uso

```bash
# Registrar gastos (la fecha por defecto es hoy)
python gastos.py agregar 25000 comida "Almuerzo"
python gastos.py agregar 8500 transporte "Bus" --fecha 2026-11-20

# Ver gastos
python gastos.py listar
python gastos.py listar --mes 2026-11
python gastos.py listar --mes 2026-11 --categoria comida

# Totales por categoría (con porcentaje)
python gastos.py resumen --mes 2026-11

# Eliminar un gasto por su ID
python gastos.py eliminar 3

# Exportar a Excel o CSV (según la extensión)
python gastos.py exportar --mes 2026-11 --salida noviembre.xlsx
python gastos.py exportar --salida todo.csv
```

El archivo de Excel incluye dos hojas: **Gastos** (detalle con total) y **Resumen** (por categoría), ambas con fórmulas `SUM`.

## Versión con ventana (app de escritorio)

```bash
py app.py
```

Para generar un programa `.exe` en Windows (con su ícono, `icono.ico`), haz doble clic en `construir_exe.bat`. Necesitas tener `icono.ico` en la misma carpeta. Cuando termine, tendrás `dist\RastreadorGastos.exe`: cópialo donde quieras y ábrelo con doble clic. La base de datos (`gastos.db`) se crea junto al `.exe`; para respaldar tus datos, copia ese archivo.

## Configuración

Por defecto la base de datos se crea junto a `gastos.py`. Para usar otra ubicación:

```bash
export GASTOS_DB=~/mis_gastos.db
```

## Pruebas

```bash
pytest -q
```

## Ideas para ampliar

- Presupuesto mensual por categoría con alertas.
- Gráficos con matplotlib.
- Gastos recurrentes (arriendo, suscripciones).
- Interfaz web con Flask o FastAPI sobre las mismas funciones.
