#!/usr/bin/env python3
"""Rastreador de gastos personales por línea de comandos.

Uso rápido:
    python gastos.py agregar 25000 comida "Almuerzo"
    python gastos.py listar --mes 2026-11
    python gastos.py resumen --mes 2026-11
    python gastos.py eliminar 3
    python gastos.py exportar --mes 2026-11 --salida noviembre.xlsx
"""

import argparse
import csv
import os
import sqlite3
import sys
from datetime import date, datetime
from pathlib import Path

DB_POR_DEFECTO = Path(os.environ.get("GASTOS_DB", Path(__file__).with_name("gastos.db")))


# ---------------------------------------------------------------- base de datos
def conectar(ruta=DB_POR_DEFECTO):
    con = sqlite3.connect(ruta)
    con.row_factory = sqlite3.Row
    con.execute(
        """
        CREATE TABLE IF NOT EXISTS gastos (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha       TEXT    NOT NULL,
            monto       REAL    NOT NULL CHECK (monto > 0),
            categoria   TEXT    NOT NULL,
            descripcion TEXT    NOT NULL DEFAULT ''
        )
        """
    )
    return con


def validar_fecha(texto):
    try:
        return datetime.strptime(texto, "%Y-%m-%d").date().isoformat()
    except ValueError:
        raise argparse.ArgumentTypeError(f"Fecha inválida '{texto}'. Usa el formato AAAA-MM-DD.")


def validar_mes(texto):
    try:
        return datetime.strptime(texto, "%Y-%m").strftime("%Y-%m")
    except ValueError:
        raise argparse.ArgumentTypeError(f"Mes inválido '{texto}'. Usa el formato AAAA-MM.")


def validar_monto(texto):
    try:
        monto = float(texto.replace(",", "."))
    except ValueError:
        raise argparse.ArgumentTypeError(f"Monto inválido '{texto}'.")
    if monto <= 0:
        raise argparse.ArgumentTypeError("El monto debe ser mayor que cero.")
    return monto


def agregar_gasto(con, monto, categoria, descripcion="", fecha=None):
    fecha = fecha or date.today().isoformat()
    cur = con.execute(
        "INSERT INTO gastos (fecha, monto, categoria, descripcion) VALUES (?, ?, ?, ?)",
        (fecha, monto, categoria.strip().lower(), descripcion.strip()),
    )
    con.commit()
    return cur.lastrowid


def obtener_gastos(con, mes=None, categoria=None):
    consulta = "SELECT * FROM gastos WHERE 1=1"
    params = []
    if mes:
        consulta += " AND strftime('%Y-%m', fecha) = ?"
        params.append(mes)
    if categoria:
        consulta += " AND categoria = ?"
        params.append(categoria.strip().lower())
    consulta += " ORDER BY fecha, id"
    return con.execute(consulta, params).fetchall()


def resumen_por_categoria(con, mes=None):
    consulta = "SELECT categoria, COUNT(*) AS n, SUM(monto) AS total FROM gastos"
    params = []
    if mes:
        consulta += " WHERE strftime('%Y-%m', fecha) = ?"
        params.append(mes)
    consulta += " GROUP BY categoria ORDER BY total DESC"
    return con.execute(consulta, params).fetchall()


def eliminar_gasto(con, gasto_id):
    cur = con.execute("DELETE FROM gastos WHERE id = ?", (gasto_id,))
    con.commit()
    return cur.rowcount > 0


# ---------------------------------------------------------------- presentación
def dinero(valor):
    """Formato con separador de miles: 1.234.567"""
    return f"{valor:,.0f}".replace(",", ".")


def imprimir_tabla(filas):
    if not filas:
        print("No hay gastos para mostrar.")
        return
    print(f"{'ID':>4}  {'Fecha':<10}  {'Categoría':<14}  {'Monto':>12}  Descripción")
    print("-" * 64)
    for f in filas:
        print(
            f"{f['id']:>4}  {f['fecha']:<10}  {f['categoria']:<14}  "
            f"{dinero(f['monto']):>12}  {f['descripcion']}"
        )
    print("-" * 64)
    print(f"{'Total':<32}  {dinero(sum(f['monto'] for f in filas)):>12}")


def imprimir_resumen(filas):
    if not filas:
        print("No hay gastos para resumir.")
        return
    total = sum(f["total"] for f in filas)
    print(f"{'Categoría':<16} {'Gastos':>6}  {'Total':>12}  {'%':>6}")
    print("-" * 46)
    for f in filas:
        pct = f["total"] / total * 100
        print(f"{f['categoria']:<16} {f['n']:>6}  {dinero(f['total']):>12}  {pct:>5.1f}%")
    print("-" * 46)
    print(f"{'Total':<16} {sum(f['n'] for f in filas):>6}  {dinero(total):>12}")


# ---------------------------------------------------------------- exportación
def exportar(con, salida, mes=None):
    """Exporta a .xlsx (requiere openpyxl) o .csv según la extensión."""
    salida = Path(salida)
    gastos = obtener_gastos(con, mes=mes)
    resumen = resumen_por_categoria(con, mes=mes)

    if salida.suffix.lower() == ".csv":
        with open(salida, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["id", "fecha", "categoria", "monto", "descripcion"])
            for g in gastos:
                w.writerow([g["id"], g["fecha"], g["categoria"], g["monto"], g["descripcion"]])
        return salida

    if salida.suffix.lower() != ".xlsx":
        raise ValueError("La salida debe terminar en .xlsx o .csv")

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font
    except ImportError:
        raise RuntimeError(
            "Para exportar a Excel instala openpyxl:  pip install openpyxl\n"
            "(o exporta a CSV usando una salida terminada en .csv)"
        )

    wb = Workbook()
    ws = wb.active
    ws.title = "Gastos"
    ws.append(["ID", "Fecha", "Categoría", "Monto", "Descripción"])
    for g in gastos:
        ws.append([g["id"], g["fecha"], g["categoria"], g["monto"], g["descripcion"]])
    ultima = len(gastos) + 1
    ws.append(["", "", "Total", f"=SUM(D2:D{ultima})" if gastos else 0, ""])

    ws2 = wb.create_sheet("Resumen")
    ws2.append(["Categoría", "Cantidad", "Total"])
    for r in resumen:
        ws2.append([r["categoria"], r["n"], r["total"]])
    ws2.append(["Total", f"=SUM(B2:B{len(resumen) + 1})", f"=SUM(C2:C{len(resumen) + 1})"])

    for hoja in (ws, ws2):
        for celda in hoja[1]:
            celda.font = Font(bold=True)
        for celda in hoja[hoja.max_row]:
            celda.font = Font(bold=True)
        for col in hoja.columns:
            ancho = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            hoja.column_dimensions[col[0].column_letter].width = min(max(ancho + 2, 10), 40)
    for fila in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        fila[0].number_format = "#,##0"
    for fila in ws2.iter_rows(min_row=2, min_col=3, max_col=3):
        fila[0].number_format = "#,##0"

    wb.save(salida)
    return salida


# ---------------------------------------------------------------- CLI
def crear_parser():
    p = argparse.ArgumentParser(description="Rastreador de gastos personales.")
    sub = p.add_subparsers(dest="comando", required=True)

    a = sub.add_parser("agregar", help="Registrar un gasto")
    a.add_argument("monto", type=validar_monto)
    a.add_argument("categoria")
    a.add_argument("descripcion", nargs="?", default="")
    a.add_argument("--fecha", type=validar_fecha, help="AAAA-MM-DD (por defecto: hoy)")

    l = sub.add_parser("listar", help="Listar gastos")
    l.add_argument("--mes", type=validar_mes, help="Filtrar por mes (AAAA-MM)")
    l.add_argument("--categoria", help="Filtrar por categoría")

    r = sub.add_parser("resumen", help="Totales por categoría")
    r.add_argument("--mes", type=validar_mes, help="Filtrar por mes (AAAA-MM)")

    e = sub.add_parser("eliminar", help="Eliminar un gasto por ID")
    e.add_argument("id", type=int)

    x = sub.add_parser("exportar", help="Exportar a Excel (.xlsx) o CSV")
    x.add_argument("--mes", type=validar_mes, help="Filtrar por mes (AAAA-MM)")
    x.add_argument("--salida", default=None, help="Archivo de salida (.xlsx o .csv)")
    return p


def main(argv=None):
    args = crear_parser().parse_args(argv)
    con = conectar()
    try:
        if args.comando == "agregar":
            nuevo = agregar_gasto(con, args.monto, args.categoria, args.descripcion, args.fecha)
            print(f"Gasto #{nuevo} registrado: {dinero(args.monto)} en '{args.categoria.lower()}'.")
        elif args.comando == "listar":
            imprimir_tabla(obtener_gastos(con, args.mes, args.categoria))
        elif args.comando == "resumen":
            imprimir_resumen(resumen_por_categoria(con, args.mes))
        elif args.comando == "eliminar":
            if eliminar_gasto(con, args.id):
                print(f"Gasto #{args.id} eliminado.")
            else:
                print(f"No existe un gasto con ID {args.id}.", file=sys.stderr)
                return 1
        elif args.comando == "exportar":
            salida = args.salida or f"gastos_{args.mes or 'todos'}.xlsx"
            print(f"Exportado a {exportar(con, salida, args.mes)}")
    except (RuntimeError, ValueError) as err:
        print(f"Error: {err}", file=sys.stderr)
        return 1
    finally:
        con.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
