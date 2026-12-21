"""Proceso mensual del ISN: lee los PDFs de NOI del mes y llena el Excel de ISN de cada empresa.

Uso (con la función `isn` de ~/.zshrc):
    isn diciembre             mes del año actual
    isn enero 2027            mes de otro año
    isn 12                    el mes también puede ir como número
    isn noviembre --simular   muestra qué haría sin escribir nada

Estructura esperada:
    ~/Documents/ISN/catalogo_empresas_ISN.csv      (o la carpeta de la variable de entorno ISN_RAIZ)
    ~/Documents/ISN/omitir.csv                     (opcional: rfc,motivo de empresas que no se llenan)
    ~/Documents/ISN/<año>/<NN MES>/...PDFs de NOI...   (la carpeta se reconoce por el número NN)
    ~/Documents/ISN/<año>/<EMPRESA>_3%Sobre Nomina_<año>.xlsx
    ~/Documents/ISN/<año>/_respaldos/                 (respaldos antes de escribir)

Solo se escriben las nóminas PAGADAS en el mes pedido. Si falta algo (carpeta, Excel, empresa en el
catálogo) no se detiene: sigue con las demás empresas y al final enlista lo que falta.
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
import unicodedata
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

import openpyxl

from leer_nomina_noi import CENT, NOMBRE_MES, TASA_CDMX, TASA_GENERAL, Catalogo, leer_carpeta
from llenar_excel_isn import aplicar_excel

from leer_nomina_noi import RAIZ_ISN as RAIZ

CATALOGO = RAIZ / "catalogo_empresas_ISN.csv"


def leer_omitir() -> dict[str, str]:
    """Empresas que no se llenan con este comando (RFC → motivo), desde RAIZ/omitir.csv.
    Vive con los datos, no con el código, para no subir RFCs al repositorio."""
    ruta = RAIZ / "omitir.csv"
    if not ruta.exists():
        return {}
    with ruta.open(encoding="utf-8-sig") as f:
        return {r["rfc"].strip().upper(): r.get("motivo", "").strip() for r in csv.DictReader(f) if r.get("rfc")}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
PALABRAS_LEGALES = {"S", "A", "SA", "DE", "CV", "SAS", "RL", "SC", "AC", "SAPI", "AR", "DF", "Y", "LA", "EL", "DEL"}


def sin_acentos(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def leer_mes(texto: str) -> int | None:
    t = sin_acentos(texto).strip().lower()
    if t.isdigit() and 1 <= int(t) <= 12:
        return int(t)
    if t == "setiembre":
        return 9
    for i, m in enumerate(MESES, 1):
        if t == m or (len(t) >= 3 and m.startswith(t)):
            return i
    return None


def palabras(nombre: str) -> list[str]:
    t = re.sub(r"\(.*?\)", " ", sin_acentos(nombre).upper())
    return [w for w in re.split(r"[^A-Z0-9&Ñ]+", t) if w and w not in PALABRAS_LEGALES]


def buscar_carpeta_mes(dir_anio: Path, mes: int) -> Path | None:
    candidatas = [d for d in dir_anio.iterdir()
                  if d.is_dir() and (m := re.match(r"\s*(\d{1,2})\b", d.name)) and int(m.group(1)) == mes]
    return candidatas[0] if len(candidatas) == 1 else None


def excels_del_anio(dir_anio: Path) -> list[tuple[Path, list[str]]]:
    """Excels de ISN del año con las palabras de su título (A1 de la hoja de quincena)."""
    lista = []
    for x in sorted(dir_anio.glob("*.xlsx")):
        if x.name.startswith("~$") or "_respaldo_" in x.name:
            continue
        titulo = ""
        try:
            wb = openpyxl.load_workbook(x, read_only=True)
            ws = next((w for w in wb.worksheets if w.title.strip().upper().startswith("QUIN")), wb.worksheets[0])
            titulo = str(ws["A1"].value or "")
            wb.close()
        except Exception:
            pass
        lista.append((x, palabras(titulo)))
    return lista


def buscar_excel(excels, nombres_empresa: list[str], anio: int) -> tuple[Path | None, str]:
    """Busca el Excel de la empresa por el título (A1) o, si no, por el nombre del archivo."""
    claves = [palabras(n) for n in nombres_empresa if n]
    def coincide(ws: list[str]) -> bool:
        return bool(ws) and any(c and (c[:len(ws)] == ws or ws[:len(c)] == c) for c in claves)
    candidatos = [x for x, t in excels if coincide(t)]
    if not candidatos:
        candidatos = [x for x, _ in excels if coincide(palabras(x.stem.split("_")[0]))]
    if len(candidatos) > 1:  # p. ej. un <EMPRESA>_prueba.xlsx: se prefiere el papel de trabajo oficial
        oficiales = [x for x in candidatos
                     if re.search(rf"SOBRE\s*NOMINA[_ ]*{anio}$", sin_acentos(x.stem).upper())]
        if len(oficiales) == 1:
            return oficiales[0], f"(también hay {', '.join(x.name for x in candidatos if x != oficiales[0])})"
        return None, f"hay varios Excel posibles: {', '.join(x.name for x in candidatos)}"
    if not candidatos:
        return None, "no se encontró su Excel de ISN en la carpeta del año"
    return candidatos[0], ""


def fmt(x) -> str:
    return f"{x:,.2f}" if isinstance(x, Decimal) else ("—" if x is None else str(x))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("mes", help="mes: diciembre, Diciembre, DICIEMBRE, dic o 12")
    ap.add_argument("anio", nargs="?", type=int, default=date.today().year, help="año (por defecto el actual)")
    ap.add_argument("--simular", action="store_true", help="no escribe nada, solo muestra qué haría")
    args = ap.parse_args()

    mes = leer_mes(args.mes)
    if not mes:
        print(f"No entiendo el mes '{args.mes}'. Ejemplos: isn diciembre, isn enero 2027, isn 12")
        return 2
    anio, nombre_mes = args.anio, f"{MESES[mes - 1].capitalize()} {args.anio}"
    escribir = not args.simular
    omitir = leer_omitir()
    faltantes: list[str] = []
    print(f"ISN {nombre_mes}{'  (SIMULACIÓN: no se escribe nada)' if args.simular else ''}\n")

    dir_anio = RAIZ / str(anio)
    if not dir_anio.is_dir():
        print(f"FALTA la carpeta del año: {dir_anio}")
        return 1
    dir_mes = buscar_carpeta_mes(dir_anio, mes)
    if dir_mes is None:
        print(f"FALTA la carpeta del mes {mes:02d} en {dir_anio} (o hay más de una que empieza con {mes:02d})")
        return 1
    try:
        catalogo = Catalogo(CATALOGO)
    except Exception as e:
        print(f"FALTA o no se puede leer el catálogo {CATALOGO}: {e}")
        return 1

    print(f"Leyendo PDFs de {dir_mes} ...")
    noms = leer_carpeta(dir_anio, dir_mes.name)
    sin_leer = [n for n in noms if not n.rfc]
    otro_mes = [n for n in noms if n.rfc and n.mes_isn and n.mes_isn != (anio, mes)]
    del_mes = [n for n in noms if n.rfc and n.mes_isn == (anio, mes)]

    por_empresa: dict[str, list] = defaultdict(list)
    for n in del_mes:
        por_empresa[n.rfc].append(n)
    excels = excels_del_anio(dir_anio)

    filas = []
    for rfc, lista in sorted(por_empresa.items(), key=lambda kv: kv[1][0].empresa):
        ident = catalogo.identificar(rfc, lista[0].registro_patronal)
        empresa = ident.razon_social or lista[0].empresa
        validas = [n for n in lista if not n.es_asimilados]
        salario = sum((n.salario for n in validas if n.base_isn is not None), Decimal(0))
        grat = sum((n.gratificacion for n in validas if n.base_isn is not None), Decimal(0))
        base = salario + grat
        personas = len(set().union(*(n.trabajadores for n in validas))) if validas else 0
        grat_detalle = [f"{c.clave} {c.nombre} {fmt(c.importe)}" for n in validas for c in n.conceptos
                        if c.tipo == "gratificacion"]
        pendientes = [f"{n.archivo}: {p}" for n in lista for p in n.problemas
                      if not p.startswith("Nota:")]
        fila = {"empresa": empresa, "rfc": rfc, "estado": ident.estado, "base": base, "salario": salario,
                "grat": grat, "personas": personas, "grat_detalle": grat_detalle, "pendientes": pendientes,
                "isn3": None, "isn4": None, "excel": None, "escritas": [], "iguales": 0, "conflictos": [],
                "avisos": [], "respaldo": None, "nota": ""}
        filas.append(fila)

        if ident.bloqueo:
            fila["nota"] = f"ISN no calculado: {ident.bloqueo}"
            faltantes.append(f"Catálogo: {empresa} (RFC {rfc}): {ident.bloqueo}")
        else:
            fila["isn3"] = (base * TASA_GENERAL).quantize(CENT)
            if ident.estado == "CDMX":
                fila["isn4"] = (base * TASA_CDMX).quantize(CENT)
        if any(n.base_isn is None and not n.es_asimilados for n in lista):
            fila["nota"] += " | base incompleta: hay PDFs que no se pudieron leer bien"

        if rfc in omitir:
            fila["nota"] = (fila["nota"] + " | " if fila["nota"] else "") + f"no se llena: {omitir[rfc]}"
            continue
        excel, detalle = buscar_excel(excels, [ident.razon_social, lista[0].empresa], anio)
        if excel is None:
            fila["nota"] = (fila["nota"] + " | " if fila["nota"] else "") + f"sin Excel: {detalle}"
            faltantes.append(f"Excel de ISN: {empresa} (RFC {rfc}): {detalle}")
            continue
        fila["excel"] = excel.name + (f" {detalle}" if detalle else "")
        res = aplicar_excel(excel, lista, catalogo, escribir=escribir, dir_respaldos=dir_anio / "_respaldos")
        if res["error"]:
            fila["nota"] = (fila["nota"] + " | " if fila["nota"] else "") + res["error"]
            faltantes.append(f"Excel {excel.name}: {res['error']}")
            continue
        fila["escritas"] = [f"{h}!{c}={v:,.2f}" if isinstance(v, float) else f"{h}!{c}={v}"
                            for h, c, _, v, _ in res["escritas"]]
        fila["iguales"] = len(res["iguales"])
        fila["conflictos"] = [f"{h}!{c}: tiene {a}, el PDF dice {v}" for h, c, a, v, _ in res["conflictos"]]
        fila["avisos"] = [a for a in res["avisos"] if "catálogo:" not in a]
        fila["respaldo"] = res["respaldo"]

    # ---------------- Resumen ----------------
    linea = "=" * 118
    print(f"\n{linea}\nRESUMEN POR EMPRESA – {nombre_mes} (nóminas pagadas en el mes)\n{linea}")
    print(f"{'Empresa':<34}{'Estado':<8}{'Base ISN':>13}{'ISN 3%':>11}{'ISN 4%':>11}{'Pers':>5}{'G.Especiales':>14}"
          f"  Celdas")
    for f in filas:
        celdas = (f"{len(f['escritas'])} escritas" if escribir else f"{len(f['escritas'])} por escribir") \
            if f["excel"] else "—"
        if f["excel"] and f["iguales"]:
            celdas += f", {f['iguales']} ya iguales"
        if f["conflictos"]:
            celdas += f", {len(f['conflictos'])} CONFLICTOS"
        print(f"{f['empresa'][:33]:<34}{f['estado'] or '?':<8}{fmt(f['base']):>13}{fmt(f['isn3']) if f['isn3'] is not None else '':>11}"
              f"{fmt(f['isn4']) if f['isn4'] is not None else '':>11}{f['personas']:>5}{fmt(f['grat']):>14}  {celdas}")

    print(f"\n{linea}\nDETALLE POR EMPRESA\n{linea}")
    for f in filas:
        print(f"\n{f['empresa']}  (RFC {f['rfc']}, {f['estado'] or 'estado ?'})")
        print(f"  Salario {fmt(f['salario'])} + G. Especiales {fmt(f['grat'])} = Base {fmt(f['base'])}"
              + (f" | ISN 3% {fmt(f['isn3'])}" if f["isn3"] is not None else "")
              + (f" | ISN 4% {fmt(f['isn4'])} (CDMX: 3% con reducción si se paga en tiempo)" if f["isn4"] is not None else "")
              + f" | {f['personas']} personas")
        if f["grat_detalle"]:
            print("  Gratificaciones especiales: " + "; ".join(f["grat_detalle"]))
        if f["excel"]:
            print(f"  Excel: {f['excel']}")
            print(f"  Celdas {'escritas' if escribir else 'que se escribirían'}: "
                  + (", ".join(f["escritas"]) if f["escritas"] else "ninguna"))
            if f["respaldo"]:
                print(f"  Respaldo: {f['respaldo']}")
        for c in f["conflictos"]:
            print(f"  CONFLICTO (no se tocó): {c}")
        for a in f["avisos"] + f["pendientes"]:
            print(f"  Aviso: {a}")
        if f["nota"]:
            print(f"  Nota: {f['nota'].strip(' |')}")

    if otro_mes:
        print(f"\n{linea}\nPDFs DE LA CARPETA PAGADOS EN OTRO MES (no se escribieron)\n{linea}")
        for n in otro_mes:
            print(f"  {n.archivo}  →  pagado {n.fecha_pago:%d/%m/%Y} ({n.empresa})")
    if sin_leer:
        print(f"\n{linea}\nPDFs QUE NO SON NÓMINA DE NOI O NO SE PUDIERON LEER\n{linea}")
        for n in sin_leer:
            print(f"  {n.archivo}: {'; '.join(n.problemas)}")
    for n in del_mes:
        ident = catalogo.identificar(n.rfc, n.registro_patronal)
        for a in ident.avisos:
            texto = f"Catálogo: {ident.razon_social or n.empresa} (RFC {n.rfc}): {a}"
            if texto not in faltantes:
                faltantes.append(texto)

    print(f"\n{linea}\nQUÉ FALTA O HAY QUE REVISAR\n{linea}")
    if not faltantes and not any(f["conflictos"] or f["pendientes"] for f in filas):
        print("  Nada.")
    for x in faltantes:
        print(f"  - {x}")
    for f in filas:
        if f["conflictos"]:
            print(f"  - {f['empresa']}: {len(f['conflictos'])} celda(s) con otro valor en el Excel (no se tocaron)")
    if args.simular:
        print("\nSimulación: no se modificó ningún Excel.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
