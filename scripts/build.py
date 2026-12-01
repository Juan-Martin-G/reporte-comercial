#!/usr/bin/env python3
"""build.py — Reporte Comercial GEMCO: Excel -> docs/data/*.json + validaciones.

Uso:  python scripts/build.py

Qué hace
  1. Toma el "AAAAMMDD Facturacion.xlsx" y el "AAAAMMDD Visitas.xlsx" más recientes de data/raw/.
  2. Lee las tablas de Excel (ListObjects) por nombre; el rango sale de xl/tables/tableN.xml,
     nunca está escrito a mano. Lee los valores ya calculados por las fórmulas (data_only).
  3. Exporta SOLO las columnas declaradas en la configuración de más abajo, con los valores
     tal como vienen del Excel (sin enmascarar ni ocultar nada).
  4. Aplica las validaciones. Un ERROR detiene el build y no se escribe nada;
     una ADVERTENCIA no lo detiene y queda registrada en el manifest.
  5. Escribe docs/data/*.json y docs/data/manifest.json, y copia laminas/ a docs/laminas/.

El script no recalcula lógica de negocio: solo lee, selecciona columnas, despivotea Real_PPTO
(igual que Power BI) y valida. Cada fila exportada lleva "_fila" = número de fila en el Excel.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import warnings
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

RAIZ = Path(__file__).resolve().parent.parent
DIR_RAW = RAIZ / "data" / "raw"
DIR_LAMINAS = RAIZ / "laminas"
DIR_DOCS = RAIZ / "docs"
DIR_DATA = DIR_DOCS / "data"
DIR_DOCS_LAMINAS = DIR_DOCS / "laminas"

# --------------------------------------------------------------------------------------
# Configuración
# --------------------------------------------------------------------------------------

T, N, F, FH, B = "texto", "numero", "fecha", "fechahora", "bool"

MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto",
         "Septiembre", "Octubre", "Noviembre", "Diciembre"]

# Columnas que el panel no usa y que CLAUDE.md deja fuera. Si alguien las agrega a la
# configuración por error, el script se niega a correr.
COLUMNAS_PROHIBIDAS = ["Rut", "Correo_Clie", "Nombre del contacto", "Descripción", "Titular",
                       "Cod. SalesForce"]
# Hojas y tablas que nunca se leen.
HOJAS_PROHIBIDAS = ["Reporte Comisiones", "Vendedores", "BASE Guillermo", "QUERY SAP",
                    "Validación", "Hoja1"]
TABLAS_PROHIBIDAS = ["Vendedores", "Tabla3", "Tabla18"]
# Partidas de Real_PPTO que se excluyen (números aleatorios).
PARTIDAS_EXCLUIDAS = ["PPTO / Privado /2025", "PPTO / Público /2025"]

# Los valores se exportan tal como vienen del Excel: no se enmascara ni se oculta nada
# (decisión de Juan Martín, 12-11-2026; el panel es de uso exclusivo de GEMCO).
# Única transformación de valores: la columna Mes de Visitas_Total se pasa a minúsculas,
# porque en el Excel el mismo mes viene escrito de dos formas ("Noviembre" / "noviembre").
VISITAS_MES_MINUSCULAS = True

# Columnas que no pueden traer fechas. Si las traen, los encabezados de la tabla están corridos
# (pasó en Ts_Brecha_Oportunidades_Por_Fact): es ERROR y se corrige en el Excel.
COLUMNAS_SIN_FECHAS = ["Propietario de oportunidad"]

TOLERANCIA_MM = 0.001          # validaciones 3 y 8, en MM$

# Validación 8: período del año anterior contra el que se compara "$ (vs Mismo Mes AA)" (igualdad ± TOLERANCIA_MM).
#   "mes_completo": el mes de la fecha de corte (Real_PPTO!J142), completo, del año anterior.
#   "hasta_corte":  del día 1 al día de la fecha de corte, del mismo mes del año anterior.
MISMO_MES_AA_PERIODO = "hasta_corte"
# Juan Martín corrigió la fórmula en el Excel (25-11-2026): desde entonces la validación 8 es ERROR.
MISMO_MES_AA_ES_ERROR = True
# Validación 5: celdas de Real_PPTO que fija Juan Martín cada semana (desde el 01-12-2026 las tablas resumen
# usan J142 en vez de TODAY(); K163 "Fecha de Hoy" sigue con TODAY() pero ninguna fórmula la usa y no se lee).
CELDA_FECHA_CORTE = "J142"     # fecha de corte: la que muestra el panel
CELDA_SEMANA_AA = "G105"       # =WEEKNUM(J142;2): el año anterior se acumula hasta esa semana
# Registro de visitas (una fila por visita) del libro de Visitas: solo se lee la columna Fecha, para la fecha de los
# datos de Visitas (último día con visitas registradas). Las demás columnas traen clientes, contactos y comentarios.
VISITAS_REGISTRO = dict(tabla="Tabla1", hoja="Cobertura - TODOS", columna="Fecha")
MAX_LISTADO = 30               # filas que se listan por validación antes de resumir
EXT_LAMINAS = {".png", ".jpg", ".jpeg", ".webp"}
SECCIONES_LAMINAS = ["pipeline", "inventario"]

# --- Tabla1 (Facturacion a Fecha): se trata aparte (facturas / provisiones / validaciones) ---
TABLA1 = "Tabla1"
T1_FACTURAS = [  # columnas que van a facturacion.json
    ("Fecha", F), ("Año", N), ("Mes", N), ("Semana", T), ("Empresa 3", T), ("Catalogo", T),
    ("Tipo Cliente", T), ("Nombre Cliente", T), ("Marca", T), ("Nombre Producto", T),
    ("Cantidad", N), ("Total Linea Venta", N), ("Total Costo Linea", N),
]
T1_PROVISIONES = [  # columnas que van a provisiones.json
    ("Catalogo", T), ("Empresa 3", T), ("Total Linea Venta", N),
]
T1_SOLO_VALIDACION = ["Tipo", "Dia", "Linea de Negocio"]  # se leen para validar/clasificar, no se exportan
T1_DICCIONARIOS = ["Fecha", "Semana", "Empresa 3", "Catalogo", "Tipo Cliente", "Nombre Cliente",
                   "Marca", "Nombre Producto"]  # se codifican como índice para bajar el peso

# --- Real_PPTO: formato ancho -> largo ---
REAL_PPTO = "Real_PPTO"
RP_FIJAS = [("Catalogo", T), ("Empresa", T), ("Partida", T)]

# --- Resto: tablas que se exportan tal cual, con las columnas indicadas ---
TABLAS = [
    dict(salida="lineas_ytd", libro="facturacion", tabla="Ingresos_Rec_NoRec_Prv_Pb", columnas=[
        ("#", N), ("Linea de Negocio", T), ("Tipo de Clientes", T), ("Empresa", T), ("Año", N),
        ("Ingresos", N), ("Provisión", N), ("Guías de Despacho", N), ("Total YTD", N),
        ("Ppto. Acum. Al Mes", N), ("Delta Presupuesto ($)", N), ("Delta Presupuesto (%)", N),
        ("Ingresos Año Anterior (AA)", N), ("Delta Año Anterior ($)", N),
        ("Delta Año Anterior (%)", N), ("PPTO Anual", N)]),
    dict(salida="semanal", libro="facturacion", tabla="Ingresos_Por_Semana", columnas=[
        ("#", N), ("Linea de Negocio", T), ("Empresa", T), ("Año", N),
        ("S1", N), ("S2", N), ("S3", N), ("S4", N), ("S5", N),
        ("Acum Mes (Mes Actual)", N), ("Ppto Mes Actual", N),
        ("Delta ($) (vs PPTO)", N), ("Delta (%) (vs PPTO)", N),
        ("$ (vs Mes Anterior)", N), ("Delta ($) (vs Mes Anterior)", N),
        ("Delta (%) (vs Mes Anterior)", N),
        ("$ (vs Mismo Mes AA)", N), ("Delta ($) (vs Mismo Mes AA)", N),
        ("Delta (%) (vs Mismo Mes AA)", N)]),
    dict(salida="publico_privado", libro="facturacion", tabla="PRV_PB_242526", columnas=[
        ("#", N), ("Linea de Negocio", T), ("Año", N), ("Público", N), ("% Público", N),
        ("Privado", N), ("% Privado", N), ("TOTAL", N)]),
    dict(salida="ts_casos_abiertos", libro="facturacion", tabla="Ts_Seguimiento_de_Casos", columnas=[
        ("Número del caso", T), ("Nombre del cliente", T), ("Días Abierto", N),
        ("Días desde última gestión", N), ("Propietario del caso", T), ("Estado", T)]),
    dict(salida="ts_casos_historicos", libro="facturacion", tabla="Ts_Casos_Historicos", columnas=[
        ("Número del caso", T), ("Nombre del cliente", T), ("Fecha/Hora de apertura", FH),
        ("DIAS CASO", N), ("Propietario del caso", T), ("Área o Unidad de Negocio", T)]),
    dict(salida="ts_oportunidades", libro="facturacion", tabla="Ts_Oportunidades", columnas=[
        ("Importe", N), ("Etapa", T), ("Línea de negocio", T), ("Propietario de oportunidad", T),
        ("Nro Orden de Compra", T)]),
    # Ts_Brecha_Sin_Stock no se exporta: ningún visual visible del PBI la usa.
    dict(salida="ts_oportunidades_por_facturar", libro="facturacion",
         tabla="Ts_Brecha_Oportunidades_Por_Fact", columnas=[
        ("Monto adjudicado (convertido)", N), ("Propietario de oportunidad", T)]),
    dict(salida="ts_oportunidades_mes", libro="facturacion", tabla="Ts_Oportunidaes_Mes", columnas=[
        ("Monto Facturación Neto", N), ("Factura Número", N), ("Nro Orden de Compra", T),
        ("Propietario de oportunidad", T)]),
    dict(salida="ts_oportunidades_a_la_fecha", libro="facturacion",
         tabla="Ts_Oportunidades_a_la_fecha", columnas=[
        ("Monto Facturación Neto", N), ("Factura Número", N), ("Propietario de oportunidad", T)]),
    dict(salida="ts_ejecucion_contratos", libro="facturacion", tabla="Ts_Ejecución_Contratos", columnas=[
        ("Estado", T), ("Coordinador de la cuenta", T), ("Vendedor Técnico", T)]),
    dict(salida="ts_facturacion_contratos_mes", libro="facturacion",
         tabla="Ts_Resumen_Fact_Contratos_Por_Mes", columnas=[
        ("Facturación Neta Mes", N), ("Coordinador de la cuenta", T), ("Vendedor Técnico", T)]),
    dict(salida="visitas", libro="visitas", tabla="Visitas_Total", columnas=[
        ("Vendedor", T), ("N° Mes", N), ("Mes", T), ("Año", N),
        ("Semana 1", N), ("Semana 2", N), ("Semana 3", N), ("Semana 4", N), ("Semana 5", N),
        ("Total", N), ("Dias Efectivos para realizar Visitas", N), ("KPI Visitas Diarias", N),
        ("Meta Visitas", N)]),
]

# --------------------------------------------------------------------------------------
# Utilidades
# --------------------------------------------------------------------------------------


def norm(s) -> str:
    """Nombre de columna normalizado: sin espacios sobrantes (el Excel trae 'Empresa 2 ', etc.)."""
    return " ".join(str(s).split())


def clave(s) -> str:
    """Clave para comparar textos sin importar espacios, mayúsculas ni tildes."""
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", "", s).casefold()


def vacio(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def es_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def bucket_semana(dia: int) -> str:
    return "S1" if dia <= 7 else "S2" if dia <= 14 else "S3" if dia <= 21 else "S4" if dia <= 28 else "S5"


def miles(x, dec=0) -> str:
    """Formato chileno: miles con punto, decimales con coma."""
    s = f"{x:,.{dec}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def fecha_larga(d: dt.date) -> str:
    return d.strftime("%d-%m-%Y")


RE_FECHA_TXT = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$")


def parse_fecha(v):
    """datetime/date o texto 'd/m/aaaa [h:mm]' -> datetime. None si no se puede."""
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, str):
        m = RE_FECHA_TXT.match(v.strip())
        if m:
            d, mo, a, h, mi, s = m.groups()
            try:
                return dt.datetime(int(a), int(mo), int(d), int(h or 0), int(mi or 0), int(s or 0))
            except ValueError:
                return None
    return None


class Reporte:
    def __init__(self):
        self.errores: list[str] = []
        self.advertencias: list[str] = []
        self.secciones: list[tuple[str, list[str]]] = []
        self.tablas_tipos: list[str] = []   # tablas revisadas en la validación 11
        self.problemas_tipos = 0

    @property
    def lineas(self) -> list[str]:
        if not self.secciones:
            self.secciones.append(("", []))
        return self.secciones[-1][1]

    def titulo(self, t):
        """Abre una sección; si ya existe una con ese título, sigue escribiendo en ella."""
        for i, (tit, _) in enumerate(self.secciones):
            if tit == t:
                self.secciones.append(self.secciones.pop(i))
                return
        self.secciones.append((t, []))

    def imprimir(self):
        """Secciones numeradas primero y en orden (1..6); el resto después, en orden de aparición."""
        def orden(par):
            m = re.match(r"^(\d+)\.", par[1][0])
            return (int(m.group(1)) if m else 99, par[0])
        for _, (tit, lineas) in sorted(enumerate(self.secciones), key=orden):
            if tit:
                print()
                print(tit)
            for linea in lineas:
                print(linea)

    def ok(self, m):
        self.lineas.append(f"  [OK]          {m}")

    def info(self, m):
        self.lineas.append(f"                {m}")

    def error(self, m, detalle=()):
        self.errores.append(m)
        self.lineas.append(f"  [ERROR]       {m}")
        self._detalle(detalle)

    def adv(self, m, detalle=()):
        self.advertencias.append(m)
        self.lineas.append(f"  [ADVERTENCIA] {m}")
        self._detalle(detalle)

    def _detalle(self, detalle):
        detalle = list(detalle)
        for d in detalle[:MAX_LISTADO]:
            self.lineas.append(f"                  - {d}")
        if len(detalle) > MAX_LISTADO:
            self.lineas.append(f"                  … y {len(detalle) - MAX_LISTADO} más")


# --------------------------------------------------------------------------------------
# Lectura de Excel
# --------------------------------------------------------------------------------------

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
NS_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _desescapar(s: str) -> str:
    return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), s)


def elegir_fuente(nombre: str) -> tuple[Path, dt.date]:
    """Archivo 'AAAAMMDD <nombre>*.xlsx' más reciente de data/raw (no mira data/raw/old)."""
    candidatos = []
    if DIR_RAW.is_dir():
        for p in DIR_RAW.iterdir():
            if not p.is_file() or p.name.startswith("~$") or p.suffix.lower() not in (".xlsx", ".xlsm"):
                continue
            m = re.match(r"^(\d{8})[\s_-]+(.+)$", p.stem)
            if not m or not clave(m.group(2)).startswith(clave(nombre)):
                continue
            try:
                fecha = dt.datetime.strptime(m.group(1), "%Y%m%d").date()
            except ValueError:
                continue
            candidatos.append((fecha, p))
    if not candidatos:
        raise SystemExit(f"ERROR: no hay ningún 'AAAAMMDD {nombre}.xlsx' en {DIR_RAW}")
    fecha, p = max(candidatos)
    return p, fecha


def leer_definiciones(path: Path) -> dict[str, dict]:
    """displayName -> {hoja, ref, columnas, totales} leyendo xl/tables/*.xml."""
    out = {}
    with zipfile.ZipFile(path) as z:
        nombres = set(z.namelist())
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        destino = {r.get("Id"): r.get("Target") for r in rels}
        for s in wb.find("m:sheets", NS):
            hoja = s.get("name")
            t = destino[s.get(NS_R)]
            ruta = t.lstrip("/") if t.startswith("/") else "xl/" + t
            ruta_rels = posixpath.dirname(ruta) + "/_rels/" + posixpath.basename(ruta) + ".rels"
            if ruta_rels not in nombres:
                continue
            for r in ET.fromstring(z.read(ruta_rels)):
                if not r.get("Type", "").endswith("/table"):
                    continue
                rt = posixpath.normpath(posixpath.join(posixpath.dirname(ruta), r.get("Target")))
                x = ET.fromstring(z.read(rt))
                out[x.get("displayName")] = dict(
                    hoja=hoja, ref=x.get("ref"),
                    columnas=[_desescapar(c.get("name")) for c in x.find("m:tableColumns", NS)],
                    encabezados=int(x.get("headerRowCount", "1")),
                    totales=int(x.get("totalsRowCount", "0")))
    return out


class TablaFaltante(Exception):
    pass


def leer_tabla(wb, defs: dict, tabla: str, columnas: list[str]):
    """Devuelve (definición, filas, n_filas_excel, n_vacias). filas = [(fila_excel, [valores])]
    solo con las columnas pedidas. Omite filas completamente vacías."""
    if tabla in TABLAS_PROHIBIDAS:
        raise RuntimeError(f"La tabla {tabla} está en la lista de exclusión.")
    if tabla not in defs:
        raise TablaFaltante(f"Tabla '{tabla}' no encontrada en el Excel.")
    d = defs[tabla]
    if any(clave(d["hoja"]).startswith(clave(h)) for h in HOJAS_PROHIBIDAS):
        raise RuntimeError(f"La tabla {tabla} está en la hoja excluida '{d['hoja']}'.")
    idx = {}
    for i, c in enumerate(d["columnas"]):
        idx.setdefault(norm(c), i)
    faltan = [c for c in columnas if c not in idx]
    if faltan:
        raise TablaFaltante(f"Tabla '{tabla}' ({d['hoja']}!{d['ref']}): faltan columnas {faltan}.")
    pos = [idx[c] for c in columnas]
    c1, r1, c2, r2 = range_boundaries(d["ref"])
    r_ini, r_fin = r1 + d["encabezados"], r2 - d["totales"]
    ws = wb[d["hoja"]]
    filas, vacias = [], 0
    it = ws.iter_rows(min_row=r_ini, max_row=r_fin, min_col=c1, max_col=c2, values_only=True)
    for n, row in enumerate(it, start=r_ini):
        if all(vacio(v) for v in row):
            vacias += 1
            continue
        filas.append((n, [row[p] if p < len(row) else None for p in pos]))
    return d, filas, max(r_fin - r_ini + 1, 0), vacias


def convertir(v, tipo, problemas: dict, col: str, fila=None):
    """Valor de Excel -> valor JSON. Lo que no calza con el tipo queda en null y se anota (fila, tipo, valor)."""
    if isinstance(v, str):
        v = v.strip()
    if v is None or v == "":
        return None
    if tipo == T:
        if isinstance(v, str):
            return v
        if isinstance(v, bool):
            return "Verdadero" if v else "Falso"
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        if isinstance(v, (dt.datetime, dt.date)):
            return v.strftime("%Y-%m-%d")
        return str(v)
    if tipo == N:
        if es_num(v):
            return v
    elif tipo == B:
        if isinstance(v, bool):
            return v
    elif tipo in (F, FH):
        d = parse_fecha(v)
        if d is not None:
            return d.strftime("%Y-%m-%d") if tipo == F else d.strftime("%Y-%m-%dT%H:%M")
    problemas[col].append((fila, tipo, v))
    return None


RE_ERROR_EXCEL = re.compile(r"#(N/A|DIV/0!|VALUE!|VALOR!|REF!|NAME\?|NOMBRE\?|NUM!|NULL!|NULO!|SPILL!|DESBORDAMIENTO!|CALC!)", re.I)


def celda_de(d: dict, col: str, fila) -> str:
    """'Hoja!A1' de una columna de tabla (por su nombre) y fila del Excel."""
    if fila is None:
        return f"{d['hoja']}!?"
    c1 = range_boundaries(d["ref"])[0]
    j = next((i for i, c in enumerate(d["columnas"]) if norm(c) == col), None)
    return f"{d['hoja']}!{get_column_letter(c1 + j) if j is not None else '?'}{fila}"


def reportar_problemas(rep: Reporte, tabla: str, problemas: dict, d: dict):
    """Valores que no calzan con el tipo de su columna (quedan vacíos en el JSON).

    ERROR: texto en una columna numérica (p. ej. un número dañado por un reemplazo: '283""11267674'); el propio Excel
    lo ignora al sumar. ADVERTENCIA: valores de error de Excel (#N/A, #DIV/0!…) en columnas numéricas y valores que
    no calzan en columnas de fecha o de otro tipo. Todo queda en la sección 11 del reporte."""
    previa = rep.secciones[-1][0] if rep.secciones else ""
    rep.titulo(TIT_11)
    rep.tablas_tipos.append(tabla)
    for col, vals in problemas.items():
        texto_en_num = [(f, v) for f, t, v in vals if t == N and isinstance(v, str) and not RE_ERROR_EXCEL.fullmatch(v)]
        resto = [(f, v) for f, t, v in vals if not (t == N and isinstance(v, str) and not RE_ERROR_EXCEL.fullmatch(v))]
        if texto_en_num:
            rep.error(f"{tabla}: {len(texto_en_num)} celda(s) numérica(s) de '{col}' traen texto. El Excel las ignora al "
                      f"sumar y el panel las dejaría vacías: corregir en el Excel.",
                      [f"{celda_de(d, col, f)} = {v!r}" for f, v in texto_en_num])
        if resto:
            ej = ", ".join(sorted({repr(str(v))[:24] for _, v in resto})[:4])
            rep.adv(f"{tabla}: {len(resto)} valor(es) de '{col}' no tienen el tipo esperado y se exportan vacíos (ej.: {ej}).",
                    [f"{celda_de(d, col, f)} = {v!r}" for f, v in resto])
        rep.problemas_tipos += len(vals)
    rep.titulo(previa)


def validar_visitas(rep: Reporte, s: dict):
    """13. ERROR si un ejecutivo aparece más de una vez en el mismo mes y año, o si un mes es idéntico a otro
    (mismos ejecutivos con las mismas visitas por semana: un bloque copiado sin actualizar). Los meses sin visitas
    no se comparan (los meses vacíos pueden coincidir). Nota informativa: ejecutivos que dejan de aparecer
    (esperado: dejaron la empresa)."""
    rep.titulo(TIT_13)
    ix = {c: i for i, c in enumerate(s["columnas"])}
    sem = [ix[f"Semana {k}"] for k in range(1, 6)]
    nombre_mes = lambda a, m: f"{MESES[int(m) - 1].lower()} {int(a)}" if es_num(m) and 1 <= int(m) <= 12 else f"mes {m!r} {a}"
    por_mes = defaultdict(list)       # (año, n° mes) -> filas
    for f in s["filas"]:
        if es_num(f[ix["Año"]]) and es_num(f[ix["N° Mes"]]):
            por_mes[(int(f[ix["Año"]]), int(f[ix["N° Mes"]]))].append(f)
    # Ejecutivo repetido en el mismo mes
    repetidos = []
    for (a, m), filas in sorted(por_mes.items()):
        cuenta = defaultdict(list)
        for f in filas:
            cuenta[(f[ix["Vendedor"]] or "").strip()].append(f[0])
        repetidos += [f"{nombre_mes(a, m)}: {v or '(sin nombre)'} en las filas {', '.join(map(str, fs))}"
                      for v, fs in cuenta.items() if len(fs) > 1]
    if repetidos:
        rep.error(f"Visitas_Total: {len(repetidos)} ejecutivo(s) repetido(s) en un mismo mes.", repetidos)
    else:
        rep.ok(f"Ningún ejecutivo repetido en un mismo mes ({len(por_mes)} meses revisados).")
    # Meses idénticos: dos meses cuyos ejecutivos en común (al menos MIN_IGUALES con visitas) tienen exactamente las
    # mismas visitas por semana. Se comparan solo los ejecutivos en común porque un bloque copiado puede traer uno
    # menos (alguien que dejó la empresa).
    MIN_IGUALES = 3
    datos = {k: {(f[ix["Vendedor"]] or "").strip(): tuple(f[j] or 0 for j in sem) + (f[ix["Total"]] or 0,) for f in filas}
             for k, filas in por_mes.items()}
    claves = sorted(datos)
    iguales = []
    for i, a in enumerate(claves):
        for b in claves[i + 1:]:
            comunes = set(datos[a]) & set(datos[b])
            con_visitas = [v for v in comunes if datos[a][v][-1]]
            if len(con_visitas) >= MIN_IGUALES and all(datos[a][v] == datos[b][v] for v in comunes):
                rango = lambda k: f"filas {min(f[0] for f in por_mes[k])}–{max(f[0] for f in por_mes[k])}"
                iguales.append(f"{nombre_mes(*b)} ({rango(b)}) = {nombre_mes(*a)} ({rango(a)}): "
                               f"{len(comunes)} ejecutivos en común con las mismas visitas por semana")
    if iguales:
        rep.error("Visitas_Total: hay meses con exactamente las mismas visitas por ejecutivo y semana "
                  "(¿bloque copiado de otro mes?).", iguales)
    else:
        rep.ok(f"Ningún mes idéntico a otro ({len(claves)} meses comparados por pares).")
    # Ejecutivos que dejan de aparecer: solo nota (esperado, dejaron la empresa)
    if por_mes:
        ultimo_global = max(por_mes)
        ultimo = {}
        for k, filas in por_mes.items():
            for f in filas:
                v = (f[ix["Vendedor"]] or "").strip()
                if v and (v not in ultimo or k > ultimo[v]):
                    ultimo[v] = k
        dejan = sorted(((v, k) for v, k in ultimo.items() if k < ultimo_global), key=lambda x: (x[1], x[0]))
        if dejan:
            rep.info(f"Nota: ejecutivos que dejan de aparecer antes de {nombre_mes(*ultimo_global)} (esperado: dejaron "
                     f"la empresa): " + "; ".join(f"{v} (último mes: {nombre_mes(*k)})" for v, k in dejan) + ".")


def leer_ultima_visita(rep: Reporte, wb, defs: dict, s: dict | None):
    """Fecha de los datos de Visitas = último día con visitas registradas en el registro de visitas
    (VISITAS_REGISTRO: hoja 'Cobertura - TODOS'). Solo se lee la columna Fecha; el resto del registro (clientes,
    contactos, comentarios) no se lee ni se exporta. Queda como un dato en el manifest.
    ADVERTENCIA si el registro no está, si hay fechas ilegibles o si el mes de la última visita no es el último mes
    con visitas de Visitas_Total."""
    rep.titulo(TIT_13)
    tabla, col = VISITAS_REGISTRO["tabla"], VISITAS_REGISTRO["columna"]
    try:
        d, filas, _, _ = leer_tabla(wb, defs, tabla, [col])
    except TablaFaltante as e:
        rep.adv(f"No se encontró el registro de visitas ({e}); el panel no mostrará la fecha de los datos de Visitas.")
        return None
    fechas, malas = [], []
    for n, (v,) in filas:
        if vacio(v):
            continue
        f = parse_fecha(v)
        if f:
            fechas.append(f.date())
        else:
            malas.append(f"{celda_de(d, col, n)} = {v!r}")
    if malas:
        rep.adv(f"Registro de visitas ({d['hoja']}): {len(malas)} fecha(s) ilegible(s); no cuentan para la fecha de los "
                f"datos de Visitas.", malas)
    if not fechas:
        rep.adv(f"Registro de visitas ({d['hoja']}): sin fechas; el panel no mostrará la fecha de los datos de Visitas.")
        return None
    ultima = max(fechas)
    rep.ok(f"Fecha de los datos de Visitas: {fecha_larga(ultima)} (última visita en '{d['hoja']}', "
           f"{miles(len(fechas))} visitas registradas).")
    if s:
        ix = {c: i for i, c in enumerate(s["columnas"])}
        con = [(int(f[ix["Año"]]), int(f[ix["N° Mes"]])) for f in s["filas"]
               if es_num(f[ix["Año"]]) and es_num(f[ix["N° Mes"]]) and es_num(f[ix["Total"]]) and f[ix["Total"]] > 0]
        if con and max(con) != (ultima.year, ultima.month):
            a, m = max(con)
            rep.adv(f"La última visita del registro es de {MESES[ultima.month - 1].lower()} {ultima.year}, pero el último "
                    f"mes con visitas en Visitas_Total es {MESES[m - 1].lower()} {a}. Revisar que la tabla esté al día.")
    return dict(fecha=ultima.isoformat(), hoja=d["hoja"], tabla=tabla, columna=col, visitas=len(fechas))


TIT_11 = "11. Celdas numéricas con texto (tablas exportadas y Real_PPTO)"
TIT_12 = "12. Números dañados por reemplazo en el libro de Facturacion (celdas con valor, no fórmulas)"
TIT_13 = "13. Visitas: ejecutivo repetido en un mes, meses idénticos y fecha de los datos"
# "283""11267674": dígitos con comillas en medio (quedó así tras un Ctrl+H que cambió ",0" por ""). Solo textos que
# parecen números: dígitos, separadores, signo y comillas; así no se marcan glosas con pulgadas (ej. 'Monitor 27"').
RE_NUMERO_DANADO = re.compile(r"[-+]?[\d.,\s]*\d[\"“”']+\d[\d.,\"“”'\s]*")


def validar_numeros_danados(rep: Reporte, wb_f):
    """12. ERROR si una celda con valor (no fórmula) de cualquier hoja del libro tiene un número dañado por reemplazo.
    Las hojas que no se leen (HOJAS_PROHIBIDAS: sueldos y hojas de trabajo) quedan fuera."""
    rep.titulo(TIT_12)
    halladas, hojas = [], []
    for ws in wb_f.worksheets:
        if any(clave(ws.title).startswith(clave(h)) for h in HOJAS_PROHIBIDAS):
            continue
        hojas.append(ws.title)
        for r, fila in enumerate(ws.iter_rows(values_only=True), start=1):
            for c, v in enumerate(fila, start=1):
                if (isinstance(v, str) and not v.startswith("=") and any(q in v for q in "\"“”'")
                        and RE_NUMERO_DANADO.fullmatch(v.strip())):
                    halladas.append(f"{ws.title}!{get_column_letter(c)}{r} = {v!r}")
    if halladas:
        rep.error(f"{len(halladas)} celda(s) con un número dañado (dígitos con comillas en medio). Escribir el número "
                  f"correcto en cada celda.", halladas)
    else:
        rep.ok(f"Ninguna celda con números dañados en {len(hojas)} hojas revisadas "
               f"(no se leen: {', '.join(HOJAS_PROHIBIDAS)}).")


def codificar_diccionarios(columnas: list[str], filas: list[list], cols: list[str]) -> dict:
    """Reemplaza textos repetidos por un índice a una lista de valores (baja mucho el peso)."""
    dicc = {}
    for c in cols:
        j = columnas.index(c)
        valores = sorted({f[j] for f in filas if f[j] is not None})
        pos = {v: i for i, v in enumerate(valores)}
        for f in filas:
            if f[j] is not None:
                f[j] = pos[f[j]]
        dicc[c] = valores
    return dicc


# --------------------------------------------------------------------------------------
# Tabla1: facturas, provisiones y validaciones 2 y 4
# --------------------------------------------------------------------------------------


def procesar_tabla1(wb, defs, rep: Reporte):
    cols = []
    for c, _ in T1_FACTURAS + T1_PROVISIONES:
        if c not in cols:
            cols.append(c)
    cols += [c for c in T1_SOLO_VALIDACION if c not in cols]
    d, filas, n_excel, vacias = leer_tabla(wb, defs, TABLA1, cols)
    ix = {c: i for i, c in enumerate(cols)}

    facturas, provisiones = [], []
    relleno = sin_fecha_con_monto = 0
    monto_sin_fecha = 0.0
    tipo_raro = []
    for n, v in filas:
        tipo = v[ix["Tipo"]].strip() if isinstance(v[ix["Tipo"]], str) else v[ix["Tipo"]]
        fecha = v[ix["Fecha"]]
        if tipo == "Provisión":
            provisiones.append((n, v))
        elif isinstance(fecha, (dt.datetime, dt.date)):
            if tipo == "Factura":
                facturas.append((n, v))
            else:
                tipo_raro.append(f"fila {n}: Tipo = {tipo!r}")
        else:
            monto = v[ix["Total Linea Venta"]]
            if es_num(monto) and monto != 0:
                sin_fecha_con_monto += 1
                monto_sin_fecha += monto
            else:
                relleno += 1

    # ---- Validación 2: Mes / Año / Semana vs Fecha ----
    rep.titulo("2. Tabla1: Mes, Año y Semana coherentes con Fecha")
    malas, dia_malo = [], 0
    for n, v in facturas:
        f = v[ix["Fecha"]]
        mes, anio, sem, dia = v[ix["Mes"]], v[ix["Año"]], v[ix["Semana"]], v[ix["Dia"]]
        sem = sem.strip() if isinstance(sem, str) else sem
        dif = []
        if mes != f.month:
            dif.append(f"Mes={mes!r} (debe ser {f.month})")
        if anio != f.year:
            dif.append(f"Año={anio!r} (debe ser {f.year})")
        if sem != bucket_semana(f.day):
            dif.append(f"Semana={sem!r} (debe ser {bucket_semana(f.day)})")
        if dif:
            malas.append(f"fila {n}: Fecha={fecha_larga(f)} → " + "; ".join(dif))
        if dia != f.day:
            dia_malo += 1
    if malas:
        rep.error(f"Tabla1: {miles(len(malas))} fila(s) con Mes/Año/Semana distinto al de su Fecha "
                  f"(¿fórmulas desplazadas?).", malas)
    else:
        rep.ok(f"{miles(len(facturas))} filas con fecha revisadas; Mes, Año y Semana coinciden con Fecha.")
    if dia_malo:
        rep.adv(f"Tabla1: {miles(dia_malo)} fila(s) con columna Dia distinta al día de Fecha (el panel no usa Dia).")

    # ---- Validación 4: catalogación pendiente ----
    rep.titulo("4. Tabla1: filas pendientes de catalogar (solo facturas con fecha)")

    def cuenta(pred):
        sel = [v for _, v in facturas if pred(v)]
        return len(sel), sum(x[ix["Total Linea Venta"]] for x in sel if es_num(x[ix["Total Linea Venta"]]))

    def txt(v, col):
        x = v[ix[col]]
        return x.strip() if isinstance(x, str) else x

    chequeos = [
        ('Catalogo = "Sin Catalogar"', lambda v: txt(v, "Catalogo") in (None, "", "Sin Catalogar")),
        ('Tipo Cliente = #N/A o "Revisar"', lambda v: txt(v, "Tipo Cliente") in (None, "", "#N/A", "Revisar")),
        ("Empresa 3 vacía o #N/A", lambda v: txt(v, "Empresa 3") in (None, "", "#N/A")),
    ]
    for nombre, pred in chequeos:
        c, m = cuenta(pred)
        if c:
            rep.adv(f"Tabla1: {miles(c)} factura(s) con {nombre}; monto CLP {miles(m)}.")
        else:
            rep.ok(f"0 facturas con {nombre}.")
    prov_sc = [(n, v) for n, v in provisiones
               if txt(v, "Catalogo") in (None, "", "Sin Catalogar") and es_num(v[ix["Total Linea Venta"]])
               and v[ix["Total Linea Venta"]] != 0]
    if prov_sc:
        rep.adv(f"Tabla1: {len(prov_sc)} provisión(es) Sin Catalogar con monto distinto de cero; "
                f"CLP {miles(sum(v[ix['Total Linea Venta']] for _, v in prov_sc))}.")
    if sin_fecha_con_monto:
        rep.adv(f"Tabla1: {miles(sin_fecha_con_monto)} fila(s) sin Fecha, que no son Provisión y tienen monto "
                f"(CLP {miles(monto_sin_fecha)}); NO se exportan.")
    if tipo_raro:
        rep.adv(f"Tabla1: {len(tipo_raro)} fila(s) con fecha y Tipo distinto de Factura/Provisión; NO se exportan.",
                tipo_raro)
    rep.info(f"Filas de relleno (sin fecha ni monto, solo fórmulas arrastradas) omitidas: {miles(relleno)}; "
             f"filas totalmente vacías: {miles(vacias)}.")

    # ---- Totales de control ----
    ingresos = defaultdict(lambda: defaultdict(float))
    costos = defaultdict(lambda: defaultdict(float))
    conteo = defaultdict(lambda: defaultdict(int))
    for n, v in facturas:
        a = str(v[ix["Fecha"]].year)
        conteo["Factura"][a] += 1
        if es_num(v[ix["Total Linea Venta"]]):
            ingresos["Factura"][a] += v[ix["Total Linea Venta"]]
        if es_num(v[ix["Total Costo Linea"]]):
            costos["Factura"][a] += v[ix["Total Costo Linea"]]
    for n, v in provisiones:
        conteo["Provisión"]["sin fecha"] += 1
        if es_num(v[ix["Total Linea Venta"]]):
            ingresos["Provisión"]["sin fecha"] += v[ix["Total Linea Venta"]]
    totales = dict(
        unidad="CLP",
        ingresos={t: dict(sorted(x.items())) for t, x in ingresos.items()},
        costos={t: dict(sorted(x.items())) for t, x in costos.items()},
        filas={t: dict(sorted(x.items())) for t, x in conteo.items()},
    )

    # ---- Suma por Catalogo / año / mes de Fecha (para validación 3), en CLP ----
    por_linea = defaultdict(float)
    por_dia = defaultdict(float)  # (catalogo, año, mes, día) -> CLP, para la validación 8
    for n, v in facturas:
        f = v[ix["Fecha"]]
        if es_num(v[ix["Total Linea Venta"]]):
            cat = v[ix["Catalogo"]]
            cat = cat.strip() if isinstance(cat, str) else cat
            por_linea[(cat, f.year, f.month)] += v[ix["Total Linea Venta"]]
            por_dia[(cat, f.year, f.month, f.day)] += v[ix["Total Linea Venta"]]

    # Recurrencia de cada Catalogo según la columna "Linea de Negocio" de Tabla1 (para la validación 8)
    conteo_rec = defaultdict(lambda: defaultdict(int))
    for n, v in facturas:
        cat, rec = v[ix["Catalogo"]], v[ix["Linea de Negocio"]]
        if isinstance(cat, str) and isinstance(rec, str) and rec.strip():
            conteo_rec[cat.strip()][rec.strip()] += 1
    recurrencia = {cat: max(x, key=x.get) for cat, x in conteo_rec.items()}

    fechas = [v[ix["Fecha"]] for _, v in facturas]
    fecha_corte = max(fechas).date() if isinstance(max(fechas), dt.datetime) else max(fechas)

    # ---- Salidas ----
    problemas = defaultdict(list)
    cols_f = ["_fila"] + [c for c, _ in T1_FACTURAS]
    filas_f = [[n] + [convertir(v[ix[c]], t, problemas, c, n) for c, t in T1_FACTURAS] for n, v in facturas]
    dicc = codificar_diccionarios(cols_f, filas_f, T1_DICCIONARIOS)
    cols_p = ["_fila"] + [c for c, _ in T1_PROVISIONES]
    filas_p = [[n] + [convertir(v[ix[c]], t, problemas, c, n) for c, t in T1_PROVISIONES] for n, v in provisiones]
    reportar_problemas(rep, TABLA1, problemas, d)

    base = dict(tabla=TABLA1, hoja=d["hoja"], rango=d["ref"])
    salidas = {
        "facturacion": dict(base, unidad="CLP",
                            nota="Solo Tipo = Factura con fecha. Las columnas de 'diccionarios' vienen como índice.",
                            columnas=cols_f, diccionarios=dicc, filas=filas_f),
        "provisiones": dict(base, unidad="CLP", nota="Filas Tipo = Provisión (sin fecha, Año = 1900 en el Excel).",
                            columnas=cols_p, filas=filas_p),
    }
    meta = dict(filas_excel=n_excel, vacias=vacias, relleno=relleno)
    return salidas, meta, totales, por_linea, fecha_corte, recurrencia, por_dia


# --------------------------------------------------------------------------------------
# Real_PPTO (ancho -> largo) y validación 3
# --------------------------------------------------------------------------------------


def procesar_real_ppto(wb, defs, rep: Reporte):
    cols = [c for c, _ in RP_FIJAS] + MESES
    d, filas, n_excel, vacias = leer_tabla(wb, defs, REAL_PPTO, cols)
    excl = {clave(p) for p in PARTIDAS_EXCLUIDAS}
    problemas = defaultdict(list)
    out, excluidas, vistos_excl = [], 0, set()
    ancho = {}  # (catalogo, partida) -> [12 valores]
    for n, v in filas:
        cat, emp, par = (convertir(v[i], T, problemas, cols[i], n) for i in range(3))
        if par is not None and clave(par) in excl:
            excluidas += 1
            vistos_excl.add(clave(par))
            continue
        vals = [convertir(x, N, problemas, cols[3 + i], n) for i, x in enumerate(v[3:])]
        ancho[(cat, par)] = vals
        for i, x in enumerate(vals):
            if x is not None:  # Power BI también descarta los vacíos al despivotear
                out.append([n, cat, emp, par, i + 1, MESES[i], x])
    reportar_problemas(rep, REAL_PPTO, problemas, d)
    faltan_excl = [p for p in PARTIDAS_EXCLUIDAS if clave(p) not in vistos_excl]
    salida = dict(tabla=REAL_PPTO, hoja=d["hoja"], rango=d["ref"], unidad="MM$",
                  nota="Despivoteada (una fila por mes con valor). Excluye: " + "; ".join(PARTIDAS_EXCLUIDAS) + ".",
                  columnas=["_fila", "Catalogo", "Empresa", "Partida", "Mes_Numero", "Mes", "Valor"], filas=out)
    meta = dict(filas_excel=n_excel, vacias=vacias, excluidas=excluidas, faltan_excl=faltan_excl)
    return salida, meta, ancho


def validar_real_vs_tabla1(rep: Reporte, ancho: dict, por_linea: dict, anio: int):
    rep.titulo(f"3. Real_PPTO (real {anio}) = Σ Tabla1 (Tipo=Factura) por Catalogo y mes, en MM$ (tolerancia {TOLERANCIA_MM})")
    anios_t1 = sorted({a for (_, a, _) in por_linea})
    for a in sorted(set(anios_t1) | {anio}):
        lineas_real = {cat for (cat, par) in ancho if par == str(a)}
        difs = []
        if not lineas_real:
            msg = f"Real_PPTO no tiene la partida {a}."
            (rep.error if a == anio else rep.adv)(msg)
            continue
        maxdif = 0.0
        for cat in sorted(lineas_real, key=str):
            for m in range(1, 13):
                real = ancho[(cat, str(a))][m - 1] or 0
                t1 = por_linea.get((cat, a, m), 0.0) / 1e6
                maxdif = max(maxdif, abs(real - t1))
                if abs(real - t1) > TOLERANCIA_MM:
                    difs.append(f"{cat} / {MESES[m - 1]} {a}: Real_PPTO {miles(real, 3)} vs Tabla1 {miles(t1, 3)} "
                                f"(dif. {miles(real - t1, 3)})")
        # líneas de Tabla1 que no existen en Real_PPTO (lo sin catalogar se informa en la validación 4)
        otras = defaultdict(float)
        for (cat, aa, m), x in por_linea.items():
            if aa == a and cat not in lineas_real and cat not in (None, "", "Sin Catalogar"):
                otras[cat] += x / 1e6
        for cat, x in otras.items():
            if abs(x) > TOLERANCIA_MM:
                difs.append(f"{cat} / {a}: existe en Tabla1 ({miles(x, 3)} MM$) pero no tiene fila en Real_PPTO")
        if difs:
            msg = f"Real_PPTO {a} no cuadra con Tabla1 en {len(difs)} celda(s)."
            if a == anio:
                rep.error(msg, difs)
            else:
                rep.adv(msg + " (año anterior: no detiene el build)", difs)
        else:
            rep.ok(f"{a}: {len(lineas_real)} líneas × 12 meses cuadran (dif. máxima {maxdif:.6f} MM$)"
                   + ("" if a == anio else " — año anterior, control adicional") + ".")


def validar_catalogos(rep: Reporte, ancho: dict, por_linea: dict):
    """10. ADVERTENCIA: valores de Catalogo de Tabla1 (facturas) que no existen como línea en Real_PPTO.
    Detecta variantes de escritura (pasó con "INCARDIA" vs "Incardia"). "Sin Catalogar" lo informa la validación 4."""
    rep.titulo("10. Catalogo de Tabla1 (facturas) existe como línea en Real_PPTO")
    lineas_rp = {cat for (cat, _) in ancho if cat is not None}
    fuera = defaultdict(lambda: [0.0, set()])
    for (cat, a, m), x in por_linea.items():
        if cat in (None, "", "Sin Catalogar") or cat in lineas_rp:
            continue
        fuera[cat][0] += x
        fuera[cat][1].add(a)
    if fuera:
        rep.adv(f"Tabla1: {len(fuera)} valor(es) de Catalogo que no son línea de Real_PPTO "
                f"(¿mayúsculas o escritura distinta?).",
                [f"{cat!r}: CLP {miles(v)} (años {', '.join(map(str, sorted(anios)))}); "
                 f"líneas de Real_PPTO: {', '.join(sorted(lineas_rp))}" if i == 0 else
                 f"{cat!r}: CLP {miles(v)} (años {', '.join(map(str, sorted(anios)))})"
                 for i, (cat, (v, anios)) in enumerate(sorted(fuera.items(), key=lambda kv: str(kv[0])))])
    else:
        rep.ok(f"Todos los Catalogo de las facturas existen en Real_PPTO ({len(lineas_rp)} líneas).")


# --------------------------------------------------------------------------------------
# Fecha de corte del Excel (Real_PPTO!J142) y validación 5
# --------------------------------------------------------------------------------------


def leer_celda(wb_valores, hoja: str, celda: str):
    """Valor guardado de una celda (libro abierto con data_only=True)."""
    return wb_valores[hoja][celda].value


def weeknum_lunes(d: dt.date) -> int:
    """=WEEKNUM(d, 2) de Excel: semanas que empiezan el lunes; la semana 1 es la que contiene el 1 de enero."""
    ene1 = dt.date(d.year, 1, 1)
    return (d.timetuple().tm_yday - 1 + ene1.weekday()) // 7 + 1


def validar_fecha_corte(rep: Reporte, valor, fecha_max: dt.date | None, semana_aa):
    """5. La fecha de corte la fija Juan Martín en Real_PPTO!J142; las tablas resumen la usan en vez de TODAY().

    ERROR si J142 no es una fecha. ADVERTENCIA si no coincide con max(Fecha) de las facturas de Tabla1
    (se indica si cae dentro o fuera de la semana de esa fecha). También revisa que G105 = WEEKNUM(J142;2).
    """
    celda = f"{REAL_PPTO}!{CELDA_FECHA_CORTE}"
    rep.titulo(f"5. Fecha de corte del Excel ({celda}) vs última factura de Tabla1")
    if isinstance(valor, dt.datetime):
        valor = valor.date()
    if not isinstance(valor, dt.date):
        rep.error(f"{celda} no contiene una fecha (valor guardado: {valor!r}). Escribir la fecha de corte en "
                  f"{celda}, guardar y cerrar el Excel.")
        return None
    corte = valor
    if fecha_max is None:
        rep.adv("Tabla1 no tiene facturas con fecha; no se puede comparar la fecha de corte.")
    elif corte == fecha_max:
        rep.ok(f"Fecha de corte {fecha_larga(corte)} ({celda}) = última factura de Tabla1.")
    else:
        lunes = fecha_max - dt.timedelta(days=fecha_max.weekday())
        domingo = lunes + dt.timedelta(days=6)
        donde = ("dentro de" if lunes <= corte <= domingo else "FUERA de")
        rep.adv(f"Fecha de corte {fecha_larga(corte)} ({celda}) distinta de la última factura de Tabla1 "
                f"({fecha_larga(fecha_max)}); cae {donde} la semana de esa factura ({fecha_larga(lunes)} al "
                f"{fecha_larga(domingo)}). Revisar si J142 quedó actualizada o si faltan facturas.")
    celda_sem = f"{REAL_PPTO}!{CELDA_SEMANA_AA}"
    if not es_num(semana_aa):
        rep.adv(f"{celda_sem} (semana de corte del año anterior) no tiene un número: {semana_aa!r}.")
    elif int(semana_aa) != weeknum_lunes(corte):
        rep.adv(f"{celda_sem} = {int(semana_aa)}, pero la semana de {fecha_larga(corte)} es "
                f"{weeknum_lunes(corte)} (WEEKNUM con lunes). Revisar la fórmula de {celda_sem}.")
    else:
        rep.ok(f"{celda_sem} = semana {int(semana_aa)} del año, la de la fecha de corte.")
    return corte


# --------------------------------------------------------------------------------------
# Ingresos_Por_Semana: validaciones 8 y 9
# --------------------------------------------------------------------------------------

SEMANAL = "Ingresos_Por_Semana"
COL_MISMO_MES_AA = "$ (vs Mismo Mes AA)"


def validar_mismo_mes_aa(rep: Reporte, semanal: dict, por_dia: dict, recurrencia: dict, fecha_ref: dt.date,
                        fecha_corte: dt.date):
    """8. '$ (vs Mismo Mes AA)' = Σ Tabla1 (Tipo=Factura) del mismo período del año anterior (± TOLERANCIA_MM).

    El 'mes actual' de la tabla es el de la fecha de corte (Real_PPTO!I142 = TEXT(J142)). El período es el mes completo o del día 1
    al día de la fecha de corte, según MISMO_MES_AA_PERIODO. Las filas de línea se comparan con su Catalogo; los
    subtotales, con la suma de sus líneas: 'Ingresos Recurrentes' / 'No Recurrentes' por Empresa y recurrencia
    (columna Linea de Negocio de Tabla1), 'Ingresos Totales (X)' por Empresa X. ADVERTENCIA o ERROR según
    MISMO_MES_AA_ES_ERROR.
    """
    mes = fecha_ref.month
    hasta = 31 if MISMO_MES_AA_PERIODO == "mes_completo" else fecha_corte.day
    nom_mes = MESES[mes - 1].lower()
    periodo = (f"{nom_mes} completo" if MISMO_MES_AA_PERIODO == "mes_completo"
               else f"1 al {fecha_corte.day} de {nom_mes}")
    rep.titulo(f"8. Semanal: '{COL_MISMO_MES_AA}' = Σ Tabla1 (Tipo=Factura) del {periodo} del año anterior "
               f"(tolerancia {TOLERANCIA_MM} MM$; {'ERROR' if MISMO_MES_AA_ES_ERROR else 'ADVERTENCIA'})")
    ix = {c: i for i, c in enumerate(semanal["columnas"])}
    jl, je, ja, jv = (ix[c] for c in ("Linea de Negocio", "Empresa", "Año", COL_MISMO_MES_AA))
    catalogos = {cat for (cat, _, _, _) in por_dia} | set(recurrencia)
    hojas = [f for f in semanal["filas"] if f[jl] in catalogos]
    suma = defaultdict(float)  # (cat, año) -> CLP del período
    for (cat, a, m, d), x in por_dia.items():
        if m == mes and d <= hasta:
            suma[(cat, a)] += x
    S = lambda cat, anio: suma.get((cat, anio), 0.0) / 1e6
    excesos, revisadas, omitidas = [], 0, []
    for f in semanal["filas"]:
        nombre, emp, anio, val = f[jl], f[je], f[ja], f[jv]
        if not es_num(val) or not es_num(anio):
            continue
        aa = int(anio) - 1
        m = re.fullmatch(r"Ingresos Totales \((.+)\)", nombre or "")
        if nombre in catalogos:
            esperado = S(nombre, aa)
        elif nombre in ("Ingresos Recurrentes", "Ingresos No Recurrentes"):
            esperado = sum(S(h[jl], aa) for h in hojas if h[je] == emp and recurrencia.get(h[jl]) == nombre)
        elif m:
            esperado = sum(S(h[jl], aa) for h in hojas if h[je] == m.group(1))
        elif nombre == "Ingresos Totales":
            esperado = sum(S(h[jl], aa) for h in hojas)
        else:
            omitidas.append(f"fila {f[0]}: {nombre}")
            continue
        revisadas += 1
        if abs(val - esperado) > TOLERANCIA_MM:
            excesos.append(f"fila {f[0]} {nombre} ({emp}): Excel {miles(val, 3)} MM$ vs Σ Tabla1 {periodo} "
                           f"{aa} = {miles(esperado, 3)} MM$ (dif. {miles(val - esperado, 3)})")
    if excesos:
        (rep.error if MISMO_MES_AA_ES_ERROR else rep.adv)(
            f"{SEMANAL}: '{COL_MISMO_MES_AA}' no coincide con la facturación del {periodo} del año anterior "
            f"en {len(excesos)} de {revisadas} filas.", excesos)
    else:
        rep.ok(f"{revisadas} filas revisadas; todas coinciden con la facturación del {periodo} del año anterior.")
    if omitidas:
        rep.info(f"Filas sin regla de comparación (no se revisan): {'; '.join(omitidas)}.")


RE_REF_A1 = re.compile(r"(?<![A-Za-z0-9_.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![0-9A-Za-z_(])")


def texto_formula(v):
    """Texto de la fórmula de una celda (también fórmulas matriciales); None si está vacía."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if hasattr(v, "text"):  # openpyxl ArrayFormula
        t = str(v.text)
        return t if t.startswith("=") else "=" + t
    if isinstance(v, str) and v.startswith("="):
        return v
    return f"(valor fijo: {v!r})"


def normalizar_formula(texto: str, fila: int) -> str:
    """Forma comparable entre filas: filas relativas como R[desplazamiento], sin espacios ni '=+' inicial.
    No toca el texto entre comillas."""
    partes = re.split(r'("(?:[^"]|"")*")', texto)
    for i in range(0, len(partes), 2):
        p = re.sub(r"\s+", "", partes[i])
        partes[i] = RE_REF_A1.sub(
            lambda m: f"{m.group(1)}{m.group(2)}" + (f"${m.group(4)}" if m.group(3) else f"R[{int(m.group(4)) - fila}]"), p)
    return re.sub(r"^=\+", "=", "".join(partes))


def validar_formulas_delta(rep: Reporte, wb_f, defs: dict):
    """9. Las columnas 'Delta (%)' de Ingresos_Por_Semana deben tener la misma fórmula en todas las filas."""
    rep.titulo(f"9. Semanal: fórmulas de las columnas 'Delta (%)' iguales en todas las filas de {SEMANAL}")
    if SEMANAL not in defs:
        rep.info(f"Tabla {SEMANAL} no encontrada; no se revisa.")
        return
    d = defs[SEMANAL]
    c1, r1, c2, r2 = range_boundaries(d["ref"])
    r_ini, r_fin = r1 + d["encabezados"], r2 - d["totales"]
    nombres = [norm(c) for c in d["columnas"]]
    jl = nombres.index("Linea de Negocio") if "Linea de Negocio" in nombres else 0
    cols = [(j, c) for j, c in enumerate(nombres) if "delta (%)" in c.lower()]
    filas = list(wb_f[d["hoja"]].iter_rows(min_row=r_ini, max_row=r_fin, min_col=c1, max_col=c2, values_only=True))
    iguales = 0
    for j, col in cols:
        grupos = defaultdict(list)
        for k, row in enumerate(filas):
            t = texto_formula(row[j] if j < len(row) else None)
            if t is not None:
                grupos[normalizar_formula(t, r_ini + k)].append((r_ini + k, t, row[jl] if jl < len(row) else None))
        if len(grupos) <= 1:
            iguales += 1
            continue
        mayoria = max(grupos.values(), key=len)
        distintas = [x for g in grupos.values() if g is not mayoria for x in g]
        ej = mayoria[0]
        rep.adv(f"{SEMANAL} ({d['hoja']}!{d['ref']}): la fórmula de '{col}' no es igual en todas las filas: "
                f"{len(distintas)} fila(s) distinta(s) de la que usan {len(mayoria)} filas "
                f"(ej. fila {ej[0]} {ej[2]}: {ej[1]}).",
                [f"fila {r} {lin}: {t}" for r, t, lin in sorted(distintas)])
    if iguales == len(cols):
        rep.ok(f"{len(cols)} columnas 'Delta (%)' con la misma fórmula en las {len(filas)} filas.")


# --------------------------------------------------------------------------------------
# Láminas
# --------------------------------------------------------------------------------------


RE_ASSET = re.compile(r'((?:src|href)=")(assets/(?:js|css)/[\w.-]+\.(?:js|css))(?:\?v=[0-9a-f]+)?(")')


def versionar_assets():
    """Agrega ?v=<hash del contenido> a los .js y .css de docs/index.html, para que el navegador no use
    una versión vieja del código después de una actualización (no toca los datos ni la lógica)."""
    idx = DIR_DOCS / "index.html"
    html = idx.read_text(encoding="utf-8")
    def sub(m):
        f = DIR_DOCS / m.group(2)
        if not f.exists():
            return m.group(0)
        return f"{m.group(1)}{m.group(2)}?v={hashlib.sha1(f.read_bytes()).hexdigest()[:8]}{m.group(3)}"
    nuevo = RE_ASSET.sub(sub, html)
    if nuevo != html:
        idx.write_text(nuevo, encoding="utf-8", newline="")


# --- Pipeline: el PPT semanal se convierte en láminas ---
TIT_LAMINAS = "Láminas (laminas/ → docs/laminas/)"
INDICE_LAMINAS = "indice.json"     # laminas/<sección>/indice.json: fecha, origen y título de cada lámina (lo escribe build.py)
DIR_REFERENCIA = RAIZ / "referencia"
SCRIPT_PPTX = RAIZ / "scripts" / "exportar_pptx.ps1"
PREFIJO_TITULO_PIPELINE = re.compile(r"^\s*PIPELINE\s+COMERCIAL\s*", re.I)   # se repite en todas las diapositivas
COMO_EXPORTAR_A_MANO = (
    "Exportarlas a mano: abrir el PPT en PowerPoint → Archivo → Exportar → Cambiar el tipo de archivo → PNG → "
    "Todas las diapositivas; dejar las imágenes en laminas/pipeline/ con nombre NN-titulo.png (01-…, 02-…), "
    "borrar laminas/pipeline/indice.json, mover el PPT a referencia/ y volver a correr build.py.")


def fecha_en_nombre(nombre: str):
    """Primera fecha AAAAMMDD válida en un nombre de archivo, o None."""
    for m in re.finditer(r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)", nombre):
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            continue
    return None


def slug(texto: str) -> str:
    s = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")[:60] or "lamina"


def titulos_diapositivas(diapos: list[dict]) -> list[str]:
    """Título de cada diapositiva: el marcador de título (o el texto más arriba, a igual altura el de letra más
    grande), sin el prefijo 'PIPELINE COMERCIAL'. Si un título se repite, se le agrega el subtítulo (el texto
    siguiente más arriba), p. ej. 'Incardia 2026 · Oportunidades Activas Pipeline'."""
    limpio = lambda t: re.sub(r"\s+", " ", PREFIJO_TITULO_PIPELINE.sub("", t or "")).strip()
    titulos, subtitulos = [], []
    for d in diapos:
        textos = [t for t in (d.get("textos") or []) if limpio(t["texto"]) and not re.fullmatch(r"\d{1,3}", limpio(t["texto"]))]
        marcador = [t for t in textos if t.get("ph") in (1, 3)]          # ppPlaceholderTitle / CenterTitle
        orden = sorted(textos, key=lambda t: (round(t["top"] / 10), -(t.get("size") or 0), t["left"]))
        tit = (marcador or orden or [{"texto": ""}])[0]
        titulos.append(limpio(tit["texto"]) or f"Diapositiva {d['n']}")
        resto = [t for t in orden if t is not tit]
        subtitulos.append(limpio(resto[0]["texto"]) if resto else "")
    vistos = defaultdict(int)
    for i, t in enumerate(list(titulos)):
        vistos[t] += 1
        if vistos[t] > 1 and subtitulos[i]:
            titulos[i] = f"{t} · {subtitulos[i]}"
    return titulos


def preparar_pipeline(rep: Reporte):
    """Si hay un PPT en laminas/pipeline/, exporta sus diapositivas a una carpeta temporal (no toca nada más).
    Devuelve lo necesario para instalarlas, o None. ERROR si no se puede convertir."""
    rep.titulo(TIT_LAMINAS)
    carpeta = DIR_LAMINAS / "pipeline"
    ppts = [p for p in carpeta.glob("*.pptx") if not p.name.startswith("~$")] if carpeta.is_dir() else []
    if not ppts:
        indice = carpeta / INDICE_LAMINAS
        fecha = json.loads(indice.read_text(encoding="utf-8")).get("fecha") if indice.exists() else None
        rep.info(f"Pipeline: no hay PPT nuevo en laminas/pipeline/; se mantienen las láminas actuales"
                 f"{f' (PPT del {fecha_larga(dt.date.fromisoformat(fecha))})' if fecha else ''}.")
        return None
    sin_fecha = [p.name for p in ppts if not fecha_en_nombre(p.name)]
    if sin_fecha:
        rep.error("Pipeline: el nombre del PPT debe traer la fecha AAAAMMDD (ej.: '20261104 Pipeline GEMCO.pptx').", sin_fecha)
        return None
    ppts.sort(key=lambda p: (fecha_en_nombre(p.name), p.stat().st_mtime))
    ppt, fecha = ppts[-1], fecha_en_nombre(ppts[-1].name)
    if len(ppts) > 1:
        rep.adv(f"Pipeline: hay {len(ppts)} PPT en laminas/pipeline/; se usa el más reciente ({ppt.name}). "
                f"Mover los otros a referencia/.", [p.name for p in ppts[:-1]])
    tmp = Path(tempfile.mkdtemp(prefix="pipeline_"))
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPT_PPTX),
                            "-Origen", str(ppt), "-Destino", str(tmp)], capture_output=True, text=True, timeout=600,
                           encoding="oem" if sys.platform == "win32" else None, errors="replace")   # consola de Windows
        diapos = json.loads((tmp / "diapositivas.json").read_text(encoding="utf-8-sig")) if r.returncode == 0 else None
    except (OSError, subprocess.TimeoutExpired, ValueError) as e:
        r, diapos = None, None
        detalle = str(e)
    else:
        lineas = [l.strip()[len("ERROR:"):].strip() for l in (r.stderr or "").splitlines() if l.strip().startswith("ERROR:")]
        detalle = (lineas[0][:300] if lineas else (r.stderr or r.stdout or "").strip()[:300]) if r.returncode != 0 else ""
    if not diapos:
        shutil.rmtree(tmp, ignore_errors=True)
        rep.error(f"Pipeline: no se pudo convertir {ppt.name} a imágenes (se necesita PowerPoint en este equipo). "
                  + COMO_EXPORTAR_A_MANO, [f"motivo: {detalle}"] if detalle else ())
        return None
    if isinstance(diapos, dict):
        diapos = [diapos]
    visibles = [d for d in diapos if not d.get("oculta")]
    ocultas = [d["n"] for d in diapos if d.get("oculta")]
    titulos = titulos_diapositivas(visibles)
    lam = []
    for i, (d, t) in enumerate(zip(visibles, titulos), start=1):
        png = tmp / d["archivo"]
        if not png.exists():
            shutil.rmtree(tmp, ignore_errors=True)
            rep.error(f"Pipeline: PowerPoint no exportó la diapositiva {d['n']} de {ppt.name}. " + COMO_EXPORTAR_A_MANO)
            return None
        lam.append(dict(origen=png, archivo=f"{i:02d}-{slug(t)}.png", titulo=t, diapositiva=d["n"]))
    rep.ok(f"Pipeline: {ppt.name} (PPT del {fecha_larga(fecha)}) → {len(lam)} lámina(s)"
           + (f"; diapositivas ocultas omitidas: {', '.join(map(str, ocultas))}" if ocultas else "") + ".")
    return dict(ppt=ppt, fecha=fecha, laminas=lam, tmp=tmp)


def instalar_pipeline(rep: Reporte, prep: dict):
    """Reemplaza las láminas de laminas/pipeline/ por las del PPT, escribe indice.json y mueve el PPT a referencia/.
    Solo se llama cuando el build no tiene errores."""
    carpeta = DIR_LAMINAS / "pipeline"
    for viejo in carpeta.iterdir():
        if viejo.is_file() and (viejo.suffix.lower() in EXT_LAMINAS or viejo.name == INDICE_LAMINAS):
            viejo.unlink()
    for l in prep["laminas"]:
        shutil.copyfile(l["origen"], carpeta / l["archivo"])
    indice = dict(fecha=prep["fecha"].isoformat(), origen=prep["ppt"].name,
                  generado=dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
                  laminas=[dict(archivo=l["archivo"], titulo=l["titulo"], diapositiva=l["diapositiva"]) for l in prep["laminas"]])
    (carpeta / INDICE_LAMINAS).write_bytes(volcar(indice, indent=2))
    DIR_REFERENCIA.mkdir(exist_ok=True)
    destino = DIR_REFERENCIA / prep["ppt"].name
    if destino.exists():
        destino.unlink()
    shutil.move(str(prep["ppt"]), str(destino))
    shutil.rmtree(prep["tmp"], ignore_errors=True)
    rep.titulo(TIT_LAMINAS)
    rep.info(f"Pipeline: láminas anteriores reemplazadas; {prep['ppt'].name} movido a referencia/.")


def copiar_laminas(rep: Reporte, escribir: bool):
    rep.titulo(TIT_LAMINAS)
    manifest = {}
    for sec in SECCIONES_LAMINAS:
        origen, destino = DIR_LAMINAS / sec, DIR_DOCS_LAMINAS / sec
        archivos = []
        if origen.is_dir():
            archivos = [p for p in origen.iterdir() if p.is_file() and p.suffix.lower() in EXT_LAMINAS]
        indice = {}
        if (origen / INDICE_LAMINAS).exists():
            indice = json.loads((origen / INDICE_LAMINAS).read_text(encoding="utf-8"))
        titulos = {l["archivo"]: l["titulo"] for l in indice.get("laminas", [])}

        def orden(p):
            m = re.match(r"^(\d+)", p.stem)
            return (int(m.group(1)) if m else 10**6, p.name.lower())

        archivos.sort(key=orden)
        sin_prefijo = [p.name for p in archivos if not re.match(r"^\d+", p.stem)]
        if sin_prefijo:
            rep.adv(f"laminas/{sec}: {len(sin_prefijo)} imagen(es) sin prefijo NN; quedan al final.", sin_prefijo)
        lista = []
        for p in archivos:
            titulo = titulos.get(p.name)
            if not titulo:   # sin índice: el título sale del nombre del archivo
                titulo = re.sub(r"^\d+[\s_-]*", "", p.stem)
                titulo = re.sub(r"[_-]+", " ", titulo).strip()
                titulo = (titulo[:1].upper() + titulo[1:]) if titulo else p.stem
            m = re.match(r"^(\d+)", p.stem)
            datos = p.read_bytes()
            # version: el panel la agrega como ?v= para que una lámina reemplazada con el mismo nombre no salga del caché
            lista.append(dict(archivo=f"laminas/{sec}/{p.name}", titulo=titulo,
                              orden=int(m.group(1)) if m else None,
                              version=hashlib.sha1(datos).hexdigest()[:8], bytes=len(datos)))
        if escribir:
            destino.mkdir(parents=True, exist_ok=True)
            vigentes = {p.name for p in archivos}
            for viejo in destino.iterdir():  # docs/laminas es una copia: se sincroniza con laminas/
                if viejo.is_file() and viejo.name not in vigentes:
                    viejo.unlink()
            for p in archivos:
                shutil.copy2(p, destino / p.name)
        # Fecha de las láminas: la del PPT (indice.json, pipeline) o la última modificación de las imágenes
        if indice.get("fecha"):
            fecha, fuente_fecha = indice["fecha"], f"fecha del PPT ({indice.get('origen', '')})"
        elif archivos:
            fecha = dt.date.fromtimestamp(max(p.stat().st_mtime for p in archivos)).isoformat()
            fuente_fecha = "última modificación de las imágenes"
        else:
            fecha = fuente_fecha = None
        if archivos:
            rep.ok(f"{sec}: {len(archivos)} imagen(es); fecha {fecha_larga(dt.date.fromisoformat(fecha))}, {fuente_fecha}: "
                   + "; ".join(f"{l['archivo'].rsplit('/', 1)[-1]} = “{l['titulo']}”" for l in lista))
        else:
            rep.adv(f"laminas/{sec}/ no tiene imágenes; la sección quedará vacía en el panel.")
        manifest[sec] = dict(fecha=fecha, fuente_fecha=fuente_fecha, laminas=lista)
    return manifest


# --------------------------------------------------------------------------------------
# Principal
# --------------------------------------------------------------------------------------


def semana_texto(lunes: dt.date, corte: dt.date) -> str:
    if (lunes.year, lunes.month) == (corte.year, corte.month):
        return f"{lunes.day:02d}-{corte.day:02d} de {MESES[corte.month - 1]} del {corte.year}"
    return (f"{lunes.day:02d} de {MESES[lunes.month - 1]} - {corte.day:02d} de "
            f"{MESES[corte.month - 1]} del {corte.year}")


def volcar(obj, indent=None) -> bytes:
    if indent:
        s = json.dumps(obj, ensure_ascii=False, indent=indent, allow_nan=False)
    else:
        s = json.dumps(obj, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    return s.encode("utf-8")


def main() -> int:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

    # Defensa: ninguna columna prohibida puede estar en la configuración de exportación.
    prohibidas = {clave(c) for c in COLUMNAS_PROHIBIDAS}
    exportadas = [c for c, _ in T1_FACTURAS + T1_PROVISIONES + RP_FIJAS] + [c for t in TABLAS for c, _ in t["columnas"]]
    mal = sorted({c for c in exportadas if clave(c) in prohibidas})
    if mal:
        raise SystemExit(f"ERROR de configuración: columnas prohibidas en la exportación: {mal}")

    rep = Reporte()
    p_fact, f_fact = elegir_fuente("Facturacion")
    p_vis, f_vis = elegir_fuente("Visitas")
    rutas = {"facturacion": p_fact, "visitas": p_vis}
    defs = {k: leer_definiciones(p) for k, p in rutas.items()}
    libros = {k: openpyxl.load_workbook(p, read_only=True, data_only=True) for k, p in rutas.items()}

    salidas: dict[str, dict] = {}
    metas: dict[str, dict] = {}

    # ---- Validación 1 (tablas y columnas) ocurre al leer ----
    faltantes = []
    t1 = rp = None
    try:
        t1 = procesar_tabla1(libros["facturacion"], defs["facturacion"], rep)
    except TablaFaltante as e:
        faltantes.append(str(e))
    try:
        rp = procesar_real_ppto(libros["facturacion"], defs["facturacion"], rep)
    except TablaFaltante as e:
        faltantes.append(str(e))

    genericas = []
    for cfg in TABLAS:
        cols = [c for c, _ in cfg["columnas"]]
        try:
            d, filas, n_excel, vacias = leer_tabla(libros[cfg["libro"]], defs[cfg["libro"]], cfg["tabla"], cols)
        except TablaFaltante as e:
            faltantes.append(str(e))
            continue
        problemas = defaultdict(list)
        out = [[n] + [convertir(v[i], t, problemas, c, n) for i, (c, t) in enumerate(cfg["columnas"])] for n, v in filas]
        genericas.append((cfg, problemas, d))
        salidas[cfg["salida"]] = dict(tabla=cfg["tabla"], hoja=d["hoja"], rango=d["ref"],
                                      columnas=["_fila"] + cols, filas=out)
        metas[cfg["salida"]] = dict(filas_excel=n_excel, vacias=vacias)

    rep.titulo("1. Tablas y columnas esperadas")
    if faltantes:
        for f in faltantes:
            rep.error(f)
    else:
        rep.ok(f"{2 + len(TABLAS)} tablas encontradas con todas sus columnas "
               f"({2 + sum(1 for t in TABLAS if t['libro'] == 'facturacion')} en Facturacion, "
               f"{sum(1 for t in TABLAS if t['libro'] == 'visitas')} en Visitas).")

    fecha_corte = fecha_max = semana_aa = None
    totales = {}
    if t1 and rp:
        sal_t1, meta_t1, totales, por_linea, fecha_max, recurrencia, por_dia = t1
        sal_rp, meta_rp, ancho = rp
        salidas = {**sal_t1, "real_ppto": sal_rp, **salidas}
        metas["facturacion"] = dict(filas_excel=meta_t1["filas_excel"], vacias=meta_t1["vacias"],
                                    relleno=meta_t1["relleno"])
        metas["provisiones"] = dict(filas_excel=meta_t1["filas_excel"])
        metas["real_ppto"] = dict(filas_excel=meta_rp["filas_excel"], vacias=meta_rp["vacias"],
                                  excluidas=meta_rp["excluidas"])

        hoja_rp = defs["facturacion"][REAL_PPTO]["hoja"]
        semana_aa = leer_celda(libros["facturacion"], hoja_rp, CELDA_SEMANA_AA)
        fecha_corte = validar_fecha_corte(rep, leer_celda(libros["facturacion"], hoja_rp, CELDA_FECHA_CORTE),
                                          fecha_max, semana_aa)
        semana_aa = int(semana_aa) if es_num(semana_aa) else None
        ref = fecha_corte or fecha_max  # si J142 no es fecha el build se detiene; igual se corren las demás
        validar_real_vs_tabla1(rep, ancho, por_linea, ref.year)
        validar_catalogos(rep, ancho, por_linea)
        wb_formulas = openpyxl.load_workbook(p_fact, read_only=True, data_only=False)
        try:
            if "semanal" in salidas:
                validar_mismo_mes_aa(rep, salidas["semanal"], por_dia, recurrencia, ref, ref)
            validar_formulas_delta(rep, wb_formulas, defs["facturacion"])
            validar_numeros_danados(rep, wb_formulas)
        finally:
            wb_formulas.close()

        # ---- Controles adicionales ----
        rep.titulo("Controles adicionales")
        if meta_rp["faltan_excl"]:
            rep.adv("Real_PPTO: no se encontraron las partidas a excluir " + str(meta_rp["faltan_excl"])
                    + ". Si cambiaron de nombre, actualizar PARTIDAS_EXCLUIDAS en build.py.")
        else:
            rep.ok(f"Real_PPTO: {meta_rp['excluidas']} filas de partidas excluidas ("
                   + "; ".join(PARTIDAS_EXCLUIDAS) + ").")
        if fecha_corte and f_fact != fecha_corte:
            rep.adv(f"El prefijo del archivo de Facturacion ({fecha_larga(f_fact)}) no coincide con la fecha "
                    f"de corte ({REAL_PPTO}!{CELDA_FECHA_CORTE} = {fecha_larga(fecha_corte)}).")
        if f_vis != f_fact:
            rep.adv(f"Los archivos tienen prefijos distintos: Facturacion {fecha_larga(f_fact)}, "
                    f"Visitas {fecha_larga(f_vis)}.")
    else:
        rep.titulo("Controles adicionales")

    for cfg, problemas, d in genericas:
        reportar_problemas(rep, cfg["tabla"], problemas, d)
    rep.titulo(TIT_11)
    if not rep.problemas_tipos:
        rep.ok(f"Todas las celdas numéricas de {len(rep.tablas_tipos)} tablas tienen números o están vacías.")
    rep.titulo("Controles adicionales")
    notas = []  # transformaciones de valores hechas por el build; quedan en el manifest
    if "visitas" in salidas and VISITAS_MES_MINUSCULAS:
        s = salidas["visitas"]
        j = s["columnas"].index("Mes")
        cambios = defaultdict(int)
        for f in s["filas"]:
            if isinstance(f[j], str) and f[j] != f[j].lower():
                cambios[f[j]] += 1
                f[j] = f[j].lower()
        nota = (f"Visitas_Total: la columna Mes se exporta en minúsculas ({miles(sum(cambios.values()))} de "
                f"{miles(len(s['filas']))} valores cambiados; en el Excel el mismo mes viene escrito de dos formas).")
        s["nota"] = "La columna Mes se pasa a minúsculas en el build; el resto va tal como viene del Excel."
        notas.append(nota)
        rep.info("Nota: " + nota)
    if "visitas" in salidas:
        validar_visitas(rep, salidas["visitas"])
    visitas_datos = leer_ultima_visita(rep, libros["visitas"], defs["visitas"], salidas.get("visitas"))

    # ---- Validación 7: columnas de propietario con fechas = encabezados corridos ----
    rep.titulo("7. TecService: 'Propietario de oportunidad' no contiene fechas (encabezados corridos)")
    sin_fechas = {clave(c) for c in COLUMNAS_SIN_FECHAS}
    revisadas = 0
    for nombre, s in salidas.items():
        for j, c in enumerate(s["columnas"]):
            if clave(c) not in sin_fechas:
                continue
            revisadas += 1
            con_fecha = [f for f in s["filas"] if isinstance(f[j], str) and parse_fecha(f[j]) is not None]
            if con_fecha:
                rep.error(f"{s['tabla']} ({s['hoja']}!{s['rango']}): '{c}' trae fechas en {len(con_fecha)} de "
                          f"{len(s['filas'])} filas. Los encabezados están corridos respecto de los datos; "
                          f"corregir en el Excel.",
                          [f"fila {f[0]}: {c} = {f[j]!r}" for f in con_fecha[:5]])
    if revisadas and not any("trae fechas" in e for e in rep.errores):
        rep.ok(f"{revisadas} tabla(s) con 'Propietario de oportunidad' revisadas; ninguna trae fechas.")

    prep_pipeline = preparar_pipeline(rep)   # PPT → imágenes en carpeta temporal (ERROR si no se puede)
    hay_error = bool(rep.errores)
    if prep_pipeline:
        if hay_error:   # el PPT queda en laminas/pipeline/ y se convierte en el próximo build
            shutil.rmtree(prep_pipeline["tmp"], ignore_errors=True)
        else:
            instalar_pipeline(rep, prep_pipeline)
    laminas = copiar_laminas(rep, escribir=not hay_error)

    # ---- Escritura ----
    tablas_manifest = {}
    if not hay_error:
        DIR_DATA.mkdir(parents=True, exist_ok=True)
        vigentes = {f"{n}.json" for n in salidas} | {"manifest.json"}
        for viejo in DIR_DATA.glob("*.json"):  # docs/data es salida del build: se borran los JSON que ya no se generan
            if viejo.name not in vigentes:
                viejo.unlink()
        for nombre, obj in salidas.items():
            datos = volcar(obj)
            (DIR_DATA / f"{nombre}.json").write_bytes(datos)
            m = metas.get(nombre, {})
            tablas_manifest[nombre] = dict(
                archivo=f"{nombre}.json", tabla=obj["tabla"], hoja=obj["hoja"], rango=obj["rango"],
                filas_excel=m.get("filas_excel"), filas=len(obj["filas"]),
                columnas=obj["columnas"], bytes=len(datos))
        lunes = fecha_corte - dt.timedelta(days=fecha_corte.weekday())
        manifest = dict(
            generado=dt.datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
            fuentes={k: dict(archivo=p.name, fecha_prefijo=f.isoformat(),
                             modificado=dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%dT%H:%M:%S"))
                     for k, (p, f) in {"facturacion": (p_fact, f_fact), "visitas": (p_vis, f_vis)}.items()},
            fecha_corte=fecha_corte.isoformat(),
            fecha_corte_celda=f"{REAL_PPTO}!{CELDA_FECHA_CORTE}",
            fecha_max_facturas=fecha_max.isoformat() if fecha_max else None,
            semana_corte=dict(desde=lunes.isoformat(), hasta=fecha_corte.isoformat(),
                              texto=semana_texto(lunes, fecha_corte)),
            semana_aa=dict(celda=f"{REAL_PPTO}!{CELDA_SEMANA_AA}", semana=semana_aa),
            visitas_datos=visitas_datos,   # último día con visitas registradas (registro de visitas)
            anio_en_curso=fecha_corte.year,
            tablas=tablas_manifest,
            totales_control=totales,
            validaciones=dict(errores=[], advertencias=rep.advertencias),
            notas=notas,
            laminas=laminas,
        )
        (DIR_DATA / "manifest.json").write_bytes(volcar(manifest, indent=2))
    versionar_assets()  # el código del panel se versiona aunque los datos no se escriban

    for wb in libros.values():
        wb.close()

    # ---- Reporte ----
    ancho_linea = 100
    print("=" * ancho_linea)
    print("REPORTE DE VALIDACIÓN — build.py")
    print("=" * ancho_linea)
    print(f"Facturacion : {p_fact.name}")
    print(f"Visitas     : {p_vis.name}")
    if fecha_corte:
        lunes = fecha_corte - dt.timedelta(days=fecha_corte.weekday())
        print(f"Fecha de corte ({REAL_PPTO}!{CELDA_FECHA_CORTE})  : {fecha_larga(fecha_corte)}   "
              f"Semana: {semana_texto(lunes, fecha_corte)}")
    if fecha_max:
        print(f"Última factura (máx. Fecha de Tabla1): {fecha_larga(fecha_max)}")
    if semana_aa:
        print(f"Semana de corte del año ({REAL_PPTO}!{CELDA_SEMANA_AA}): {semana_aa}")
    rep.imprimir()

    if totales:
        print()
        print("6. Totales de control (CLP) — quedan en manifest.json")
        for tipo, por_anio in totales["ingresos"].items():
            for a, x in por_anio.items():
                print(f"                {tipo:<10} {a:<10} filas {miles(totales['filas'][tipo][a]):>7}   "
                      f"Σ ingresos {miles(x):>18}")

    print()
    print("-" * ancho_linea)
    if hay_error:
        print(f"RESULTADO: {len(rep.errores)} ERROR(ES), {len(rep.advertencias)} advertencia(s). "
              f"BUILD DETENIDO: no se escribieron datos (docs/data/) ni láminas; el panel sigue con los datos anteriores.")
        return 1
    print(f"RESULTADO: 0 errores, {len(rep.advertencias)} advertencia(s). Archivos escritos en docs/data/:")
    print()
    print(f"  {'archivo':<38}{'tabla Excel':<36}{'filas':>8}{'tamaño':>12}")
    total = 0
    for nombre, m in tablas_manifest.items():
        total += m["bytes"]
        print(f"  {m['archivo']:<38}{m['tabla']:<36}{miles(m['filas']):>8}{miles(m['bytes'] / 1024, 1) + ' KB':>12}")
    tam_manifest = (DIR_DATA / "manifest.json").stat().st_size
    print(f"  {'manifest.json':<38}{'—':<36}{'—':>8}{miles(tam_manifest / 1024, 1) + ' KB':>12}")
    print(f"  {'TOTAL':<38}{'':<36}{'':>8}{miles((total + tam_manifest) / 1024, 1) + ' KB':>12}")
    print()
    print("Columnas exportadas por archivo (\"_fila\" = fila en el Excel):")
    for nombre, m in tablas_manifest.items():
        print(f"  {m['archivo']}  ←  {m['tabla']} ({m['hoja']}!{m['rango']}; {miles(m['filas_excel'])} filas en Excel)")
        print("      " + " | ".join(m["columnas"]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
