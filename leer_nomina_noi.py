"""Lee PDFs de nómina de NOI y calcula la base del ISN (impuesto sobre nómina).

SOLO LECTURA: no toca ningún Excel (para eso está llenar_excel_isn.py).

Uso:
    python leer_nomina_noi.py RUTA_CARPETA [--rfc RFC] [--mes "11 NOVIMBRE"] [--csv prefijo] [--catalogo CSV]

- Empresa: por RFC / registro patronal del encabezado del PDF (no por el nombre del archivo).
- Hoja destino (Semana/Quincena): por el campo "Periodicidad" del PDF, no por la carpeta.
- Mes del ISN: el de la FECHA DE PAGO (lo que se paga en el mes se considera en ese mes).
- Nóminas de aguinaldo: van en G. Especiales de la 1ra quincena del mes en que se pagan.
- Número de quincena/semana: por las fechas "Periodo de pago: Del ... al ...".
  Quincena: 1ra si el periodo termina el día 15 o antes; si no, 2da.
  Semana: por el día en que empieza el periodo: 1-7 → 1ra, 8-14 → 2da, 15-21 → 3ra, 22-28 → 4ta, 29-31 → 5ta
  Si la semana empezó el mes anterior y se pagó en este, es la 1ra.
- PDFs duplicados (mismo RFC, nómina, periodo y total en otra carpeta) se cuentan una sola vez.
- Razón social y estado: catalogo_empresas_ISN.csv (por RFC y registro patronal del PDF).

Reglas (versión 2):
  1. Solo empresas que timbran en NOI (las que usan otro sistema, p. ej. SAP, no entran).
  2. Base = percepciones brutas, nunca el neto.
  3. Se suman todas las nóminas del mes (semanales y quincenales).
  4. Finiquitos pagados en el mes sí entran.
  5. Subsidio por incapacidad (maternidad): normalmente NO entra; se marca y NO se suma hasta que lo confirmes.
  6. Sueldo/salario → salario.
  7. Cualquier otra percepción → gratificación especial (sí suma), salvo exclusiones.
  8. Se excluyen reversos y reembolsos.
  9. Se excluye cualquier nómina de asimilados a salarios, en todas las empresas.
 10-12. Tasa: 3% fuera de CDMX; en CDMX 4% (3% con reducción por pago en tiempo): se muestran las dos.
        El estado sale de la columna ESTADO_ISN del catálogo (reglas 15-16).
 17. Si la empresa no está en el catálogo, no tiene estado o tiene estados distintos,
     no se calcula el ISN: se marca para preguntar.
 13. Personas reales: cada RFC de trabajador se cuenta una vez al mes (incluye finiquitos).
 14. Cada gratificación especial se enlista (empresa, concepto, monto) para revisión.
"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from pathlib import Path

import pdfplumber

RAIZ_ISN = Path(os.environ.get("ISN_RAIZ", Path.home() / "Documents" / "ISN"))
CATALOGO_DEFAULT = RAIZ_ISN / "catalogo_empresas_ISN.csv"
TASA_GENERAL = Decimal("0.03")
TASA_CDMX = Decimal("0.04")
CENT = Decimal("0.01")

NUM = r"-?[\d,]*\.\d+"
RE_RFC = re.compile(r"RFC:\s*([A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3})")
RE_REG_PAT = re.compile(r"Registro patronal\s*([A-Z0-9]{11}|Todos)")
RE_FECHA_PAGO = re.compile(r"^(\d{2})/(\w{3})/(\d{2})\b", re.M)
RE_PERIODO = re.compile(r"Periodo de pago:\s*Del\s+(\S+)\s+al\s+(\S+)")
RE_PERIODICIDAD = re.compile(r"Periodicidad:\s*(\w+)")
RE_NOMINA = re.compile(r"Nómina:\s*(\d+)")
RE_TOTAL_PERCEP = re.compile(rf"Total de percepciones\s+({NUM})")
RE_REGISTROS = re.compile(r"Total de registros impresos\s*:\s*(\d+)")
RE_CONCEPTO = re.compile(rf"^([A-Z])(\d{{3}})\s+(.+?)\s+({NUM})$")
# Tercer renglón de cada trabajador: NSS, RFC, CURP (a veces pegada al salario diario)
RE_TRABAJADOR = re.compile(r"^(\d{11})\s+([A-ZÑ&]{4}\d{6}[A-Z0-9]{3})\s+[A-Z]{4}\d{6}[A-Z0-9]{8}")

MESES = {m: i for i, m in enumerate(
    ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"], 1)}
NOMBRE_MES = {v: k.capitalize() for k, v in MESES.items()}
TIPO_POR_PERIODICIDAD = {"semanal": "Semana", "quincenal": "Quincena"}

# Clasificación (el orden importa: "ASIMILADOS A SALARIOS" no es salario)
EXCLUIR = {"ASIMILADO": "Regla 9: asimilados a salarios",
           "REVERSO": "Regla 8: reverso", "REEMBOLSO": "Regla 8: reembolso"}
REVISAR = {"MATERNIDAD": "Regla 5: subsidio por incapacidad, normalmente lo paga el IMSS",
           "INCAPACIDAD": "Regla 5: subsidio por incapacidad, normalmente lo paga el IMSS"}
SALARIO = ("SUELDO", "SALARIO")
NOTA_FINIQUITO = ("FINIQUITO", "INDEMNIZ", "ANTIGUEDAD", "ANTIGÜEDAD", "SEPARACION", "SEPARACIÓN")


def fecha_noi(s: str) -> date | None:
    """'01/Nov/26' → date(2026, 11, 1)."""
    m = re.fullmatch(r"(\d{2})/(\w{3})/(\d{2})", s or "")
    if not m or m.group(2).lower() not in MESES:
        return None
    return date(2000 + int(m.group(3)), MESES[m.group(2).lower()], int(m.group(1)))


def asignar_periodo(n: "Nomina") -> None:
    """Mes del ISN = mes de la fecha de pago (lo que se paga en el mes es lo que se considera en ese mes).
    El número de quincena/semana sale de las fechas del periodo."""
    ini, fin, pago = n.periodo_ini, n.periodo_fin, n.fecha_pago
    if n.es_aguinaldo:   # todos los aguinaldos van en la 1ra quincena del mes en que se pagan
        n.mes_isn = (pago.year, pago.month) if pago else None
        n.numero = 1
        if not pago:
            n.problemas.append("Aguinaldo sin fecha de pago: no se sabe en qué mes va")
        return
    if pago:
        n.mes_isn = (pago.year, pago.month)
    elif fin:
        n.mes_isn = (fin.year, fin.month)
        n.problemas.append("No se encontró la fecha de pago; el mes se tomó del fin del periodo")
    else:
        return
    if not (ini and fin):
        n.problemas.append("No se leyeron las fechas del periodo; no se sabe qué quincena/semana es")
        return
    ini_en_mes = (ini.year, ini.month) == n.mes_isn
    fin_en_mes = (fin.year, fin.month) == n.mes_isn
    if not (ini_en_mes and fin_en_mes):
        n.problemas.append(f"Nota: el periodo ({n.periodo_del} al {n.periodo_al}) no cae completo en el mes de pago; "
                           f"va en {NOMBRE_MES[pago.month]} {pago.year} por la fecha de pago {pago:%d/%m/%Y}")
    if n.hoja_destino == "Quincena":
        if fin_en_mes:
            n.numero = 1 if fin.day <= 15 else 2
        elif ini_en_mes and ini.day > 15:
            n.numero = 2
        else:
            n.problemas.append("El periodo de la quincena es de otro mes que el pago: no se sabe si es 1ra o 2da")
    elif n.hoja_destino == "Semana":
        if ini_en_mes:
            n.numero = min((ini.day - 1) // 7 + 1, 5)
        elif fin_en_mes:
            n.numero = 1   # empezó el mes anterior y se pagó en este
        else:
            n.problemas.append("El periodo de la semana es de otro mes que el pago: no se sabe qué semana es")


def dec(s: str) -> Decimal:
    return Decimal(s.replace(",", ""))


@dataclass
class Identificacion:
    razon_social: str = ""
    estado: str = ""
    bloqueo: str = ""                                  # si no está vacío, no se calcula el ISN (regla 17)
    avisos: list[str] = field(default_factory=list)  # diferencias que no impiden calcular

    @property
    def es_cdmx(self) -> bool:
        return self.estado.upper() == "CDMX"


class Catalogo:
    """catalogo_empresas_ISN.csv: RAZON_SOCIAL, RFC, REG_PATRONAL, ESTADO_ISN (reglas 15-17)."""

    def __init__(self, ruta: Path):
        self.ruta = ruta
        texto = ruta.read_bytes()
        try:
            texto = texto.decode("utf-8-sig")
        except UnicodeDecodeError:
            texto = texto.decode("latin-1")
        self.filas = []
        for r in csv.DictReader(texto.splitlines()):
            fila = {k.strip(): (v or "").strip() for k, v in r.items() if k}
            fila["RFC"], fila["REG_PATRONAL"] = fila.get("RFC", "").upper(), fila.get("REG_PATRONAL", "").upper()
            if fila["RFC"] or fila["REG_PATRONAL"]:
                self.filas.append(fila)

    def identificar(self, rfc: str, reg: str) -> Identificacion:
        ident = Identificacion()
        reg_valido = bool(re.fullmatch(r"[A-Z]\d{10}", reg or ""))
        por_rfc = [f for f in self.filas if rfc and f["RFC"] == rfc]
        por_reg = [f for f in self.filas if reg_valido and f["REG_PATRONAL"] == reg]
        if not por_rfc and not por_reg:
            ident.bloqueo = f"RFC {rfc or '?'} / registro {reg or '?'} no están en el catálogo"
            return ident
        otras = {f["RFC"] for f in por_reg} - {rfc}
        if por_rfc and otras:
            ident.avisos.append(f"el registro patronal {reg} del PDF está en el catálogo con otro RFC "
                                f"({', '.join(sorted(otras))}); se identifica por RFC")
        if por_rfc and reg_valido and not any(f["REG_PATRONAL"] == reg for f in por_rfc):
            ident.avisos.append(f"el registro patronal {reg} del PDF no está en el catálogo para este RFC")
        if por_rfc and not reg_valido:
            ident.avisos.append(f"el PDF no trae un registro patronal único ('{reg or 'vacío'}'); se identifica por RFC")
        candidatos = [f for f in por_rfc if f["REG_PATRONAL"] == reg] or por_rfc or por_reg
        ident.razon_social = candidatos[0]["RAZON_SOCIAL"]
        estados = sorted({f["ESTADO_ISN"].upper() for f in candidatos})
        if len(estados) > 1:
            ident.bloqueo = f"el catálogo tiene varios estados para esta empresa: {', '.join(e or 'vacío' for e in estados)}"
        elif not estados[0]:
            ident.bloqueo = "la empresa no tiene ESTADO_ISN en el catálogo"
        else:
            ident.estado = estados[0]
        return ident


@dataclass
class Concepto:
    seccion: str
    clave: str
    nombre: str
    importe: Decimal
    tipo: str = ""        # salario | gratificacion | excluido | revisar | fuera_de_base
    motivo: str = ""


@dataclass
class Nomina:
    archivo: str
    empresa: str = ""
    rfc: str = ""
    registro_patronal: str = ""
    nomina_num: str = ""
    descripcion: str = ""
    fecha_pago: date | None = None
    periodo_ini: date | None = None
    periodo_fin: date | None = None
    mes_isn: tuple[int, int] | None = None   # (año, mes) en que se declara
    numero: int | None = None                # 1-2 (quincena) o 1-5 (semana)
    periodo_del: str = ""
    periodo_al: str = ""
    periodicidad: str = ""
    hoja_destino: str = ""
    total_percepciones: Decimal | None = None
    salario: Decimal = Decimal(0)
    gratificacion: Decimal = Decimal(0)
    excluido: Decimal = Decimal(0)
    por_revisar: Decimal = Decimal(0)
    es_asimilados: bool = False
    es_aguinaldo: bool = False   # nómina solo de aguinaldo: va en la 1ra quincena del mes de pago
    legible: bool = True      # False si el desglose por concepto no cuadra con el total
    trabajadores: set[str] = field(default_factory=set)
    registros_impresos: int | None = None
    conceptos: list[Concepto] = field(default_factory=list)
    problemas: list[str] = field(default_factory=list)

    @property
    def base_isn(self) -> Decimal | None:
        if self.total_percepciones is None or not self.legible:
            return None
        return self.salario + self.gratificacion

    @property
    def bloqueada(self) -> bool:
        """True si no debe escribirse en Excel hasta que el usuario revise."""
        return self.base_isn is None or self.por_revisar != 0


def leer_conceptos(texto: str) -> list[Concepto]:
    conceptos, seccion = [], None
    for linea in texto.splitlines():
        l = linea.strip()
        if l in ("PERCEPCIONES", "DEDUCCIONES", "OTROS PAGOS", "OBLIGACIONES"):
            seccion = l
            continue
        if l.startswith("TOTALES"):
            break
        if seccion and (m := RE_CONCEPTO.match(l)):
            conceptos.append(Concepto(seccion, m.group(1) + m.group(2), m.group(3).strip(), dec(m.group(4))))
    return conceptos


def clasificar(c: Concepto) -> None:
    nombre = c.nombre.upper()
    if c.seccion != "PERCEPCIONES":
        c.tipo = "fuera_de_base"           # deducciones, otros pagos: no son percepciones brutas
        return
    for palabra, motivo in EXCLUIR.items():
        if palabra in nombre:
            c.tipo, c.motivo = "excluido", motivo
            return
    for palabra, motivo in REVISAR.items():
        if palabra in nombre:
            c.tipo, c.motivo = "revisar", motivo
            return
    if any(p in nombre for p in SALARIO):
        c.tipo = "salario"
        return
    c.tipo = "gratificacion"
    c.motivo = "Regla 7/14: gratificación especial"
    if any(p in nombre for p in NOTA_FINIQUITO):
        c.motivo += " (finiquito: regla 4, confirma que se pagó en el mes)"


def leer_pdf(ruta: Path) -> Nomina:
    n = Nomina(archivo=str(ruta))
    try:
        with pdfplumber.open(ruta) as pdf:
            paginas = [(p.extract_text() or "") for p in pdf.pages]
    except Exception as e:
        n.problemas.append(f"No se pudo abrir: {e}")
        return n
    texto = "\n".join(paginas)
    if not texto.strip():
        n.problemas.append("PDF sin texto (¿escaneado?)")
        return n
    if "Total de percepciones" not in texto and "Periodo de pago" not in texto:
        n.problemas.append("No parece reporte de nómina de NOI (¿cálculo de aguinaldo, SAP u otro reporte?): no se leyó")
        return n

    lineas = paginas[0].splitlines()
    n.empresa = lineas[0].strip() if lineas else ""
    n.descripcion = lineas[2].strip() if len(lineas) > 2 else ""

    def buscar(rx, g=1):
        m = rx.search(texto)
        return m.group(g) if m else ""

    n.rfc, n.registro_patronal = buscar(RE_RFC), buscar(RE_REG_PAT)
    n.nomina_num = buscar(RE_NOMINA)
    n.periodo_del, n.periodo_al = buscar(RE_PERIODO, 1), buscar(RE_PERIODO, 2)
    n.periodicidad = buscar(RE_PERIODICIDAD)
    n.hoja_destino = TIPO_POR_PERIODICIDAD.get(n.periodicidad.lower(), "")
    if (m := RE_FECHA_PAGO.search(paginas[0])) and m.group(2).lower() in MESES:
        n.fecha_pago = date(2000 + int(m.group(3)), MESES[m.group(2).lower()], int(m.group(1)))
    n.periodo_ini, n.periodo_fin = fecha_noi(n.periodo_del), fecha_noi(n.periodo_al)

    tp = RE_TOTAL_PERCEP.findall(texto)
    n.total_percepciones = dec(tp[-1]) if tp else None
    if regs := RE_REGISTROS.findall(texto):
        n.registros_impresos = sum(int(x) for x in regs)
    n.trabajadores = {m.group(2) for l in texto.splitlines() if (m := RE_TRABAJADOR.match(l.strip()))}

    # --- Conceptos y base ---
    n.conceptos = leer_conceptos(paginas[-1] if "PERCEPCIONES" in paginas[-1] else texto)
    for c in n.conceptos:
        clasificar(c)
    percep = [c for c in n.conceptos if c.seccion == "PERCEPCIONES"]

    if n.total_percepciones is None:
        n.problemas.append("No se encontró 'Total de percepciones'")
        n.legible = False
    elif sum((c.importe for c in percep), Decimal(0)) != n.total_percepciones:
        if len(percep) == 1:
            # Un solo concepto: su importe tiene que ser el total (NOI a veces imprime un número ilegible)
            n.problemas.append(f"El importe de {percep[0].clave} {percep[0].nombre} viene ilegible en el PDF "
                               f"({percep[0].importe}); se toma el total de percepciones {n.total_percepciones:,}")
            percep[0].importe = n.total_percepciones
        else:
            n.legible = False
            n.problemas.append("REVISAR A MANO: el desglose por concepto no cuadra con el total de percepciones; "
                               "no se puede separar salario de gratificaciones")

    suma = lambda tipo: sum((c.importe for c in percep if c.tipo == tipo), Decimal(0))
    n.salario, n.gratificacion = suma("salario"), suma("gratificacion")
    n.excluido, n.por_revisar = suma("excluido"), suma("revisar")

    # Regla 9: nómina de asimilados completa
    if percep and all(c.tipo == "excluido" and "ASIMILADO" in c.nombre.upper() for c in percep):
        n.es_asimilados = True
        n.trabajadores = set()   # no son trabajadores para el ISN
    elif any("ASIMILADO" in c.nombre.upper() for c in percep):
        n.problemas.append("Nómina mezclada: tiene asimilados y otros conceptos; los asimilados se excluyeron")

    # Validaciones
    if (not n.es_asimilados and n.registros_impresos is not None
            and len(n.trabajadores) != n.registros_impresos):
        n.problemas.append(f"Trabajadores leídos ({len(n.trabajadores)}) ≠ registros impresos ({n.registros_impresos})")
    for nombre, valor in [("RFC", n.rfc), ("periodo", n.periodo_del), ("fecha de pago", n.fecha_pago)]:
        if not valor:
            n.problemas.append(f"No se encontró {nombre}")
    if (not n.hoja_destino and percep and not n.es_asimilados
            and all("AGUINALDO" in c.nombre.upper() for c in percep)):
        n.es_aguinaldo = True
        n.hoja_destino = "Quincena"
    asignar_periodo(n)
    if not n.hoja_destino and not n.es_asimilados:
        n.problemas.append(f"Periodicidad '{n.periodicidad}': no es Semana ni Quincena, ¿a qué hoja va?")
    for c in percep:
        if c.tipo == "revisar":
            n.problemas.append(f"PREGUNTAR: {c.clave} {c.nombre} {c.importe:,} → {c.motivo}. No se sumó a la base")
    return n


def leer_carpeta(carpeta: Path, mes: str | None = None, rfc: str | None = None) -> list[Nomina]:
    base = carpeta / mes if mes else carpeta
    noms = []
    for p in sorted(x for x in base.rglob("*") if x.suffix.lower() == ".pdf"):
        n = leer_pdf(p)
        if rfc and rfc.upper() not in (n.rfc, n.registro_patronal):
            continue
        n.archivo = str(p.relative_to(carpeta))
        noms.append(n)
    # Mismo PDF guardado en dos carpetas: se cuenta una sola vez
    unicos, vistos = [], {}
    for n in noms:
        clave = (n.rfc, n.registro_patronal, n.nomina_num, n.periodo_del, n.periodo_al, n.periodicidad,
                 n.total_percepciones, n.descripcion)
        if n.rfc and n.total_percepciones is not None and clave in vistos:
            vistos[clave].problemas.append(f"Nota: duplicado ignorado (mismo contenido): {n.archivo}")
            continue
        vistos[clave] = n
        unicos.append(n)
    return unicos


def fmt(x) -> str:
    return f"{x:,.2f}" if isinstance(x, Decimal) else ("—" if x is None else str(x))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("carpeta", type=Path)
    ap.add_argument("--rfc", help="Solo PDFs con este RFC o registro patronal")
    ap.add_argument("--mes", help="Solo la subcarpeta de este mes, p. ej. '11 NOVIMBRE'")
    ap.add_argument("--csv", type=Path, help="Prefijo para <prefijo>_detalle.csv, _mensual.csv y _gratificaciones.csv")
    ap.add_argument("--catalogo", type=Path, default=CATALOGO_DEFAULT, help="catalogo_empresas_ISN.csv")
    args = ap.parse_args()

    noms = leer_carpeta(args.carpeta, args.mes, args.rfc)
    catalogo = Catalogo(args.catalogo)

    print("=" * 110, "\nDETALLE POR PDF\n" + "=" * 110)
    for n in noms:
        print(f"\n{n.archivo}")
        print(f"  {n.empresa} | RFC {n.rfc} | Reg. pat. {n.registro_patronal}")
        destino = (f"{NOMBRE_MES[n.mes_isn[1]]} {n.mes_isn[0]}" if n.mes_isn else "?") + (
            f", {n.numero}a {n.hoja_destino.lower()}" if n.numero else "")
        print(f"  {n.descripcion} (Nómina {n.nomina_num}) | Pago {n.fecha_pago} | Del {n.periodo_del} al {n.periodo_al}"
              f" | {n.periodicidad} → hoja {n.hoja_destino or '?'} | {destino}")
        print(f"  Total percep. {fmt(n.total_percepciones)} | Salario {fmt(n.salario)} | G. especiales "
              f"{fmt(n.gratificacion)} | Excluido {fmt(n.excluido)} | Por revisar {fmt(n.por_revisar)} | "
              f"Base ISN {fmt(n.base_isn)} | Trabajadores {len(n.trabajadores)}"
              + (" | NÓMINA DE ASIMILADOS: no entra" if n.es_asimilados else ""))
        for c in n.conceptos:
            if c.seccion == "PERCEPCIONES":
                print(f"     {c.clave} {c.nombre:<35} {fmt(c.importe):>14}  {c.tipo}" + (f" ({c.motivo})" if c.motivo else ""))
        print(f"  Problemas: {'; '.join(n.problemas) if n.problemas else 'ninguno'}")

    # --- Resumen mensual por empresa ---
    mensual = defaultdict(lambda: {"empresa": "", "salario": Decimal(0), "grat": Decimal(0), "revisar": Decimal(0),
                                   "trabajadores": set(), "nominas": 0, "bloqueadas": 0})
    gratificaciones = []
    for n in noms:
        if n.mes_isn is None or n.es_asimilados:
            continue
        r = mensual[(n.rfc, *n.mes_isn)]
        r["empresa"] = n.empresa
        r.setdefault("ids", []).append(catalogo.identificar(n.rfc, n.registro_patronal))
        r["nominas"] += 1
        r["trabajadores"] |= n.trabajadores
        r["revisar"] += n.por_revisar
        if n.base_isn is None:
            r["bloqueadas"] += 1
            continue
        r["salario"] += n.salario
        r["grat"] += n.gratificacion
        for c in n.conceptos:
            if c.tipo in ("gratificacion", "revisar"):
                gratificaciones.append((n.empresa, f"{NOMBRE_MES[n.mes_isn[1]]} {n.mes_isn[0]}",
                                        n.archivo, c.clave, c.nombre, c.importe, c.tipo, c.motivo))

    filas_mensual = []
    print("\n" + "=" * 110, "\nRESUMEN MENSUAL POR EMPRESA (mes = fecha de pago)\n" + "=" * 110)
    print(f"{'Empresa':<26}{'Mes':<10}{'Nóm':>4}{'Salario':>13}{'G.Especiales':>14}{'Base ISN':>13}"
          f"{'ISN 3%':>11}{'ISN 4%':>11}{'Pers':>5}  Estado / notas")
    preguntas_catalogo = {}
    for (rfc, anio, mes), r in sorted(mensual.items(), key=lambda kv: (kv[1]["empresa"], kv[0][1], kv[0][2])):
        base = r["salario"] + r["grat"]
        bloqueos = sorted({i.bloqueo for i in r["ids"] if i.bloqueo})
        estados_mes = sorted({i.estado for i in r["ids"] if i.estado})
        for i in r["ids"]:
            for a in i.avisos + ([i.bloqueo] if i.bloqueo else []):
                preguntas_catalogo.setdefault((r["empresa"], rfc), set()).add(a)
        if r["ids"][0].razon_social:
            r["empresa"] = r["ids"][0].razon_social
        if len(estados_mes) > 1:
            bloqueos.append(f"nóminas del mes con estados distintos: {', '.join(estados_mes)}")
        estado = estados_mes[0] if len(estados_mes) == 1 and not bloqueos else ""
        if bloqueos:
            isn3 = isn4 = None
            notas = ["ISN NO CALCULADO (regla 17): " + "; ".join(bloqueos)]
        else:
            isn3 = (base * TASA_GENERAL).quantize(CENT)
            isn4 = (base * TASA_CDMX).quantize(CENT) if estado == "CDMX" else None
            notas = [estado + (": 4%, o 3% con reducción si se paga en tiempo" if estado == "CDMX" else ": 3% fijo")]
        if r["revisar"]:
            notas.append(f"{fmt(r['revisar'])} por revisar NO sumado")
        if r["bloqueadas"]:
            notas.append(f"{r['bloqueadas']} nómina(s) sin leer bien: base incompleta")
        print(f"{r['empresa'][:25]:<26}{NOMBRE_MES[mes] + ' ' + str(anio):<10}{r['nominas']:>4}{fmt(r['salario']):>13}"
              f"{fmt(r['grat']):>14}{fmt(base):>13}{fmt(isn3) if isn3 is not None else '':>11}"
              f"{fmt(isn4) if isn4 is not None else '':>11}"
              f"{len(r['trabajadores']):>5}  {'; '.join(notas)}")
        filas_mensual.append([r["empresa"], rfc, anio, mes, r["nominas"], r["salario"], r["grat"], base,
                              isn3 if isn3 is not None else "", isn4 if isn4 is not None else "",
                              len(r["trabajadores"]), estado, "; ".join(notas)])

    print("\n" + "=" * 110, "\nGRATIFICACIONES ESPECIALES Y CONCEPTOS POR REVISAR (regla 14)\n" + "=" * 110)
    if not gratificaciones:
        print("  (ninguna)")
    for emp, mes, _, clave, nombre, imp, tipo, motivo in gratificaciones:
        marca = "SUMADO " if tipo == "gratificacion" else "NO SUMADO"
        print(f"  {emp[:30]:<31}{mes:<10}{clave} {nombre:<32}{fmt(imp):>13}  {marca}  {motivo}")

    if preguntas_catalogo:
        print("\n" + "=" * 110, f"\nDIFERENCIAS CONTRA EL CATÁLOGO ({catalogo.ruta.name})\n" + "=" * 110)
        for (emp, rfc), avisos in sorted(preguntas_catalogo.items()):
            for a in sorted(avisos):
                print(f"  {rfc:<14}{emp[:45]:<46}{a}")

    if args.csv:
        p = lambda s: args.csv.with_name(f"{args.csv.name}_{s}.csv")
        with p("detalle").open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["archivo", "empresa", "rfc", "registro_patronal", "nomina", "fecha_pago", "periodo_del",
                        "periodo_al", "periodicidad", "hoja_destino", "mes_isn", "numero", "total_percepciones", "salario",
                        "gratificacion_especial", "excluido", "por_revisar", "base_isn", "trabajadores", "problemas"])
            for n in noms:
                w.writerow([n.archivo, n.empresa, n.rfc, n.registro_patronal, n.nomina_num, n.fecha_pago, n.periodo_del,
                            n.periodo_al, n.periodicidad, n.hoja_destino,
                            f"{n.mes_isn[0]}-{n.mes_isn[1]:02d}" if n.mes_isn else "", n.numero or "",
                            n.total_percepciones, n.salario,
                            n.gratificacion, n.excluido, n.por_revisar, n.base_isn, len(n.trabajadores),
                            " | ".join(n.problemas)])
        with p("mensual").open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["empresa", "rfc", "anio", "mes", "nominas", "salario", "gratificacion_especial", "base_isn",
                        "isn_3pct", "isn_4pct", "personas", "estado", "notas"])
            w.writerows(filas_mensual)
        with p("gratificaciones").open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["empresa", "mes", "archivo", "clave", "concepto", "importe", "tipo", "motivo"])
            w.writerows(gratificaciones)
        print(f"\nGuardado: {p('detalle')}, {p('mensual')}, {p('gratificaciones')}")
    print(f"\n{len(noms)} PDF(s) procesados.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
