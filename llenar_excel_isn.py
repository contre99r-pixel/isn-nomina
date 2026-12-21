"""Llena el papel de trabajo de ISN (Excel) de UNA empresa con los datos de sus PDFs de NOI.

Uso:
    python llenar_excel_isn.py CARPETA_PDFS EXCEL_EMPRESA --rfc RFC [--mes "11 NOVIMBRE"] [--escribir] [--sobrescribir]

Sin --escribir solo muestra qué celdas cambiaría (simulación). Con --escribir:
  - hace un respaldo del Excel (archivo_respaldo_AAAAMMDD_HHMMSS.xlsx) antes de tocarlo,
  - escribe con openpyxl (conserva formatos y fórmulas),
  - nunca escribe sobre una celda que ya tiene otro valor, salvo con --sobrescribir.

Estructura esperada del papel de trabajo:
  Hoja QUINCENAL: renglón 5 = Enero ... 16 = Diciembre.
      1ra quincena: B = Sueldos, C = G. Especiales, D = Num. trabajadores; 2da quincena: E, F, G.
  Hoja SEMANAL: mismo renglón por mes; semanas 1 a 5 en B-D, E-G, H-J, K-M, N-P.
  Mes: el de la fecha de pago. Número de quincena/semana: por las fechas del periodo (ver leer_nomina_noi.py).
  Si dos nóminas caen en el mismo lugar (p. ej. una extraordinaria), no se escribe ninguna y se avisa.
  Sueldos = conceptos de sueldo/salario; G. Especiales = cualquier otra percepción (reglas 6 y 7).
  G. Especiales en 0 se deja vacía si la celda está vacía.
  No se escriben nóminas de asimilados (regla 9) ni las que tienen conceptos por revisar (regla 5).
"""
from __future__ import annotations

import argparse
import shutil
from types import SimpleNamespace
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import openpyxl

from leer_nomina_noi import CATALOGO_DEFAULT, NOMBRE_MES, Catalogo, leer_carpeta

FILA_ENERO = 5
# (Sueldos, G. Especiales, Num. trabajadores)
COLS_QUINCENA = {1: ("B", "C", "D"), 2: ("E", "F", "G")}
COLS_SEMANA = {1: ("B", "C", "D"), 2: ("E", "F", "G"), 3: ("H", "I", "J"), 4: ("K", "L", "M"), 5: ("N", "O", "P")}


def buscar_hoja(wb, prefijo: str):
    for ws in wb.worksheets:
        if ws.title.strip().upper().startswith(prefijo):
            return ws
    return None


def planear(noms, wb, catalogo: Catalogo):
    """Devuelve (cambios, avisos). cambio = (hoja, celda, valor_actual, valor_nuevo, archivo)."""
    cambios, avisos = [], []
    hojas = {"Quincena": buscar_hoja(wb, "QUIN"), "Semana": buscar_hoja(wb, "SEM")}
    for tipo, ws in hojas.items():
        if ws is None:
            avisos.append(f"El Excel no tiene hoja de {tipo}")

    ocupados: dict[tuple, list] = {}
    for n in noms:
        ident = catalogo.identificar(n.rfc, n.registro_patronal)
        if ident.bloqueo:
            avisos.append(f"{n.archivo}: no se escribe (regla 17): {ident.bloqueo}")
            continue
        for a in ident.avisos:
            avisos.append(f"{n.archivo}: catálogo: {a}")
        if n.es_asimilados:
            avisos.append(f"{n.archivo}: nómina de asimilados, no entra al ISN (regla 9)")
            continue
        if n.base_isn is None or n.mes_isn is None:
            avisos.append(f"{n.archivo}: no se pudo leer bien, no se escribe ({'; '.join(n.problemas)})")
            continue
        if n.bloqueada:
            avisos.append(f"{n.archivo}: tiene conceptos por revisar, no se escribe hasta que lo confirmes "
                          f"({'; '.join(p for p in n.problemas if p.startswith('PREGUNTAR'))})")
            continue
        if n.hoja_destino not in hojas:
            avisos.append(f"{n.archivo}: periodicidad '{n.periodicidad}', no sé a qué hoja va; no se escribe")
            continue
        if not n.numero:
            avisos.append(f"{n.archivo}: no se pudo saber qué {n.hoja_destino.lower()} es; no se escribe")
            continue
        for p in n.problemas:
            if p.startswith("Nota: el periodo"):
                avisos.append(f"{n.archivo}: {p[6:]}")
        ocupados.setdefault((n.hoja_destino, n.mes_isn, n.numero), []).append(n)

    for (tipo, (anio, mes), num), lista in sorted(ocupados.items(), key=lambda kv: (kv[0][0], kv[0][1], kv[0][2])):
        aguinaldos = [x for x in lista if x.es_aguinaldo]
        normales = [x for x in lista if not x.es_aguinaldo]
        if aguinaldos and len(normales) <= 1:
            # El aguinaldo se suma a la 1ra quincena: G. Especiales y personas (sin repetir RFC)
            todas = normales + aguinaldos
            lista = [SimpleNamespace(
                mes_isn=lista[0].mes_isn,
                salario=sum((x.salario for x in todas), Decimal(0)),
                gratificacion=sum((x.gratificacion for x in todas), Decimal(0)),
                trabajadores=set().union(*(x.trabajadores for x in todas)),
                archivo=" + ".join(x.archivo for x in todas),
                solo_aguinaldo=not normales)]
            for a in aguinaldos:
                avisos.append(f"{a.archivo}: aguinaldo de {a.gratificacion:,.2f} va en G. Especiales de la "
                              f"1ra quincena de {NOMBRE_MES[mes]}")
        if len(lista) > 1:
            avisos.append(f"{NOMBRE_MES[mes]} {anio}, {num}a {tipo.lower()}: hay {len(lista)} nóminas para el mismo "
                          f"lugar ({', '.join(x.archivo for x in lista)}); no se escribe ninguna, revisar")
            continue
        cols = (COLS_QUINCENA if tipo == "Quincena" else COLS_SEMANA)[num]
        _agregar(cambios, avisos, lista[0], hojas[tipo], cols, f"{num}a {tipo.lower()}")
    return cambios, avisos


def _agregar(cambios, avisos, n, ws, cols, etiqueta):
    if ws is None:
        return
    mes = n.mes_isn[1]
    fila = FILA_ENERO + mes - 1
    mes_excel = str(ws[f"A{fila}"].value or "").strip().lower()
    if not mes_excel.startswith(NOMBRE_MES[mes].lower()[:3]):
        avisos.append(f"{ws.title}!A{fila} dice '{mes_excel}', esperaba {NOMBRE_MES[mes]}; no se escribe")
        return
    col_sueldo, col_grat, col_trab = cols
    solo_aguinaldo = getattr(n, "solo_aguinaldo", False)
    valores = [(col_sueldo, float(n.salario)), (col_grat, float(n.gratificacion)), (col_trab, len(n.trabajadores))]
    for col, valor in valores:
        celda = f"{col}{fila}"
        if col == col_grat and valor == 0 and ws[celda].value in (None, "", 0):
            continue  # sin gratificaciones: no se llena la celda
        if solo_aguinaldo and col == col_sueldo:
            continue  # el sueldo de esa quincena viene de su propia nómina, no del aguinaldo
        if solo_aguinaldo and col == col_trab and ws[celda].value not in (None, ""):
            avisos.append(f"{ws.title}!{celda}: ya tiene {ws[celda].value} trabajadores; el aguinaldo "
                          f"({valor} personas) se corrió sin su quincena, no se cambia el número")
            continue
        cambios.append((ws.title, celda, ws[celda].value, valor, f"{n.archivo} ({etiqueta})"))


def aplicar_excel(excel: Path, noms, catalogo: Catalogo, escribir: bool = False, sobrescribir: bool = False,
                  dir_respaldos: Path | None = None) -> dict:
    """Planea y (si escribir=True) aplica los cambios en un Excel. Nunca truena: los errores van en 'error'."""
    res = {"excel": excel, "escritas": [], "iguales": [], "conflictos": [], "avisos": [], "respaldo": None,
           "error": None}
    try:
        wb = openpyxl.load_workbook(excel)  # sin data_only: las fórmulas se conservan
    except Exception as e:
        res["error"] = f"No se pudo abrir {excel.name}: {e}"
        return res
    cambios, res["avisos"] = planear(noms, wb, catalogo)
    for c in cambios:
        hoja, celda, actual, nuevo, origen = c
        if actual in (None, ""):
            res["escritas"].append(c)
        elif isinstance(actual, (int, float)) and abs(Decimal(str(actual)) - Decimal(str(nuevo))) < Decimal("0.005"):
            res["iguales"].append(c)
        elif sobrescribir and not str(actual).startswith("="):
            res["escritas"].append(c)
        else:
            res["conflictos"].append(c)
    if not escribir or not res["escritas"]:
        return res
    try:
        carpeta = dir_respaldos or excel.parent
        carpeta.mkdir(parents=True, exist_ok=True)
        respaldo = carpeta / f"{excel.stem}_respaldo_{datetime.now():%Y%m%d_%H%M%S}{excel.suffix}"
        shutil.copy2(excel, respaldo)
        res["respaldo"] = respaldo
        for hoja, celda, _, nuevo, _ in res["escritas"]:
            wb[hoja][celda].value = nuevo
        wb.save(excel)
    except Exception as e:
        res["error"] = f"No se pudo escribir {excel.name} (¿está abierto en Excel?): {e}"
    return res


def imprimir_resultado(res: dict, escribir: bool) -> None:
    print(f"Excel: {res['excel']}\n")
    for titulo, lista in (("SE ESCRIBE" if escribir else "SE ESCRIBIRÍA", res["escritas"]),
                          ("YA ESTABA IGUAL (no se toca)", res["iguales"]),
                          ("CONFLICTO: la celda ya tiene otro valor (no se toca)", res["conflictos"])):
        if lista:
            print(titulo)
            for hoja, celda, actual, nuevo, origen in lista:
                print(f"  {hoja}!{celda:<5} actual={actual!s:<12} nuevo={nuevo!s:<12} ← {origen}")
            print()
    if res["avisos"]:
        print("AVISOS")
        for a in res["avisos"]:
            print(f"  - {a}")
        print()


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("carpeta", type=Path)
    ap.add_argument("excel", type=Path)
    ap.add_argument("--rfc", required=True, help="RFC o registro patronal de la empresa del Excel")
    ap.add_argument("--mes", help="Solo la subcarpeta de este mes, p. ej. '11 NOVIMBRE'")
    ap.add_argument("--escribir", action="store_true", help="Escribir de verdad (si no, solo simula)")
    ap.add_argument("--catalogo", type=Path, default=CATALOGO_DEFAULT, help="catalogo_empresas_ISN.csv")
    ap.add_argument("--sobrescribir", action="store_true", help="Permitir reemplazar valores distintos ya capturados")
    args = ap.parse_args()

    noms = leer_carpeta(args.carpeta, args.mes, args.rfc)
    if not noms:
        print(f"No hay PDFs con RFC/registro {args.rfc}")
        return 1
    res = aplicar_excel(args.excel, noms, Catalogo(args.catalogo), args.escribir, args.sobrescribir)
    if res["error"]:
        print(res["error"])
        return 1
    imprimir_resultado(res, args.escribir)
    if not args.escribir:
        print("Simulación: no se modificó nada. Usa --escribir para aplicar.")
    elif not res["escritas"]:
        print("No hay nada que escribir; no se modificó el Excel.")
    else:
        print(f"Respaldo: {res['respaldo']}")
        print(f"Listo: {len(res['escritas'])} celda(s) escritas en {args.excel}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
