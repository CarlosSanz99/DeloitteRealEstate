#!/usr/bin/env python3
"""Inventario estructural y seguro de un libro Excel (.xlsx / .xlsm).

Lee el libro SOLO en modo lectura (abre el .xlsx como zip y analiza el XML) y
genera un inventario de su ESTRUCTURA, sin exportar valores de celdas:

- hojas visibles / ocultas / muy ocultas, rango usado declarado y real
- número de fórmulas, constantes, errores, filas y columnas ocultas
- dependencias entre hojas, con tablas, nombres definidos y libros externos
- patrones de fórmula normalizados (R1C1) y fórmulas distintas en filas o
  columnas comparables
- constantes numéricas pegadas entre fórmulas y constantes incrustadas en fórmulas
- funciones volátiles (INDIRECT, OFFSET, TODAY...), IFERROR, referencias #REF!
- nombres definidos, tablas, tablas dinámicas, validaciones, formatos
  condicionales, conexiones, Power Query (código M) y macros

Lo que NUNCA sale del libro: valores de celdas, textos entre comillas dentro de
fórmulas (se sustituyen por <txt>) ni rutas o URL completas (solo el nombre del
archivo). Con --alias-hojas los nombres de hoja se sustituyen por H01, H02...
y con --ocultar-numeros los números dentro de fórmulas se sustituyen por <num>.

Revisa siempre la carpeta de salida antes de compartirla.

Uso:
    python inventario_libro.py LIBRO.xlsx SALIDA/ [--alias-hojas] [--ocultar-numeros]

Requisitos: Python 3.9+ y openpyxl (solo se usa su tokenizador de fórmulas).
"""
from __future__ import annotations

import argparse
import base64
import csv
import io
import posixpath
import re
import struct
import sys
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET

from openpyxl.formula.tokenizer import Tokenizer

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
M = "{%s}" % NS["m"]
R_ID = "{%s}id" % NS["r"]

VOLATILES = {"INDIRECT", "OFFSET", "NOW", "TODAY", "RAND", "RANDBETWEEN", "CELL", "INFO"}
SEP = ";"  # separador de listas de Excel en español
MAX_PER_TYPE = 60  # tope de hallazgos listados por hoja y tipo (el resto se cuenta)

CELL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
COL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})$")
ROW_RE = re.compile(r"^(\$?)(\d+)$")
SHEET_REF_RE = re.compile(r"^(?P<sheet>'(?:[^']|'')+'|[^'!]+)!(?P<ref>.*)$")
EXT_RE = re.compile(r"^\[(?P<book>[^\]]+)\](?P<sheet>.*)$")
URL_RE = re.compile(r"https?://[^\s\"')]+", re.I)


# --------------------------------------------------------------------------- utilidades
def col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def split_cell(ref: str) -> tuple[int, int]:
    m = CELL_RE.match(ref)
    if not m:
        raise ValueError(ref)
    return int(m.group(4)), col_to_num(m.group(2))


def fmt(n: int) -> str:
    """Número con separador de miles español."""
    return f"{n:,}".replace(",", ".")


def addr(row: int, col: int) -> str:
    return f"{num_to_col(col)}{row}"


def rel_part(value: int, origin: int, absolute: bool, letter: str) -> str:
    if absolute:
        return f"{letter}{value}"
    d = value - origin
    return letter if d == 0 else f"{letter}[{d}]"


def file_name_only(target: str) -> str:
    t = unquote(target).replace("\\", "/").rstrip("/")
    return t.split("/")[-1] or "<sin nombre>"


def mask_urls(text: str) -> str:
    return URL_RE.sub(lambda m: f"<url …/{file_name_only(m.group(0))}>", text)


# --------------------------------------------------------------------------- contexto del libro
@dataclass
class Book:
    sheets: list = field(default_factory=list)  # dicts: name, state, path, kind, index
    alias: dict = field(default_factory=dict)
    defined_names: list = field(default_factory=list)
    name_to_sheets: dict = field(default_factory=dict)
    table_to_sheet: dict = field(default_factory=dict)
    external_books: dict = field(default_factory=dict)  # índice "1" -> nombre de archivo
    hide_numbers: bool = False

    def sheet_label(self, name: str) -> str:
        return self.alias.get(name, name)


@dataclass(frozen=True)
class Parsed:
    pattern: str  # R1C1 normalizado
    a1: str  # A1 enmascarado (ejemplo legible)
    sheets: frozenset  # hojas internas referenciadas (incluye la propia)
    externals: frozenset
    tables: frozenset
    names: frozenset
    numbers: tuple  # constantes numéricas incrustadas (≠ 0 y 1)
    volatile: tuple
    iferror: bool
    whole_col: bool
    ref_error: bool


def quote_sheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'" if re.search(r"[^A-Za-z0-9_.]", name) else name


def convert_ref(ref: str, orow: int, ocol: int) -> str | None:
    """Convierte una referencia A1 (sin hoja) a R1C1 relativa. None si no es celda/rango."""
    parts = ref.split(":")
    if len(parts) > 2:
        return None
    out = []
    for p in parts:
        m = CELL_RE.match(p)
        if m:
            r = rel_part(int(m.group(4)), orow, bool(m.group(3)), "R")
            c = rel_part(col_to_num(m.group(2)), ocol, bool(m.group(1)), "C")
            out.append(r + c)
            continue
        m = COL_RE.match(p)
        if m and len(parts) == 2:
            out.append(rel_part(col_to_num(m.group(2)), ocol, bool(m.group(1)), "C"))
            continue
        m = ROW_RE.match(p)
        if m and len(parts) == 2:
            out.append(rel_part(int(m.group(2)), orow, bool(m.group(1)), "R"))
            continue
        return None
    return ":".join(out)


def parse_formula(text: str, orow: int, ocol: int, book: Book, current_sheet: str) -> Parsed:
    try:
        tokens = Tokenizer("=" + text).items
    except Exception:  # fórmula que el tokenizador no entiende: se trata como opaca
        masked = "=" + re.sub(r'"[^"]*"', "<txt>", text)
        return Parsed(masked, masked, frozenset(), frozenset(), frozenset(), frozenset(), (), (),
                      "IFERROR" in text.upper(), False, "#REF!" in text.upper())
    pat, a1 = [], []
    sheets, exts, tables, names, numbers, vol = set(), set(), set(), set(), [], []
    iferror = whole_col = ref_error = False
    for t in tokens:
        v = t.value
        if t.type == "FUNC" and t.subtype == "OPEN":
            fname = v[:-1].upper().replace("_XLFN.", "").replace("_XLWS.", "")
            if fname in VOLATILES:
                vol.append(fname)
            if fname in ("IFERROR", "IFNA"):
                iferror = True
            pat.append(v)
            a1.append(v)
        elif t.type == "OPERAND" and t.subtype == "TEXT":
            pat.append("<txt>")
            a1.append("<txt>")
        elif t.type == "OPERAND" and t.subtype == "NUMBER":
            try:
                num = float(v)
            except ValueError:
                num = None
            if num is not None and num not in (0.0, 1.0):
                numbers.append(v)
            shown = "<num>" if book.hide_numbers else v
            pat.append(shown)
            a1.append(shown)
        elif t.type == "OPERAND" and t.subtype == "ERROR":
            ref_error = ref_error or v.upper() == "#REF!"
            pat.append(v)
            a1.append(v)
        elif t.type == "OPERAND" and t.subtype == "RANGE":
            p, a = _range(v, orow, ocol, book, current_sheet, sheets, exts, tables, names)
            ref_error = ref_error or "#REF!" in v.upper()
            if re.search(r"(^|!)\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$", v) or re.search(r"(^|!)\$?\d+:\$?\d+$", v):
                whole_col = True
            pat.append(p)
            a1.append(a)
        else:
            pat.append(v)
            a1.append(v)
    return Parsed("=" + "".join(pat), "=" + "".join(a1), frozenset(sheets), frozenset(exts),
                  frozenset(tables), frozenset(names), tuple(numbers), tuple(vol), iferror,
                  whole_col, ref_error)


def _range(v, orow, ocol, book, current_sheet, sheets, exts, tables, names):
    m = SHEET_REF_RE.match(v)
    if m:
        sheet_raw, ref = m.group("sheet"), m.group("ref")
        sheet = sheet_raw[1:-1].replace("''", "'") if sheet_raw.startswith("'") else sheet_raw
        e = EXT_RE.match(sheet)
        if e:  # libro externo: [1]Hoja o [Archivo.xlsx]Hoja
            key = e.group("book")
            label = book.external_books.get(key, file_name_only(key))
            exts.add(label)
            prefix = f"[{label}]{e.group('sheet')}!"
            return prefix + (convert_ref(ref, orow, ocol) or ref), prefix + ref
        labels = []
        for s in sheet.split(":"):  # referencias 3D Hoja1:Hoja3
            sheets.add(s)
            labels.append(book.sheet_label(s))
        prefix = quote_sheet(":".join(labels)) + "!"
        conv = convert_ref(ref, orow, ocol)
        if conv is None:  # nombre definido con ámbito de hoja u otra cosa
            names.add(ref)
            return prefix + ref, prefix + ref
        return prefix + conv, prefix + ref
    if "[" in v:  # referencia estructurada a tabla
        tname = v.split("[", 1)[0]
        if tname:
            tables.add(tname)
            if tname in book.table_to_sheet:
                sheets.add(book.table_to_sheet[tname])
        else:
            sheets.add(current_sheet)
        return v, v
    conv = convert_ref(v, orow, ocol)
    if conv is not None:
        sheets.add(current_sheet)
        return conv, v
    names.add(v)  # nombre definido
    sheets.update(book.name_to_sheets.get(v, ()))
    return v, v


# --------------------------------------------------------------------------- lectura del paquete
def read_rels(z: zipfile.ZipFile, part: str) -> dict:
    d, base = posixpath.split(part)
    rels_path = posixpath.join(d, "_rels", base + ".rels")
    if rels_path not in z.namelist():
        return {}
    root = ET.fromstring(z.read(rels_path))
    out = {}
    for rel in root.findall("rel:Relationship", NS):
        target = rel.get("Target", "")
        mode = rel.get("TargetMode", "")
        if mode != "External":
            target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(d, target))
        out[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], target, mode)
    return out


def load_book(z: zipfile.ZipFile, alias: bool, hide_numbers: bool) -> Book:
    book = Book(hide_numbers=hide_numbers)
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = read_rels(z, "xl/workbook.xml")
    for i, s in enumerate(wb.findall("m:sheets/m:sheet", NS), 1):
        kind, path, _ = rels.get(s.get(R_ID), ("", "", ""))
        book.sheets.append({"name": s.get("name"), "state": s.get("state", "visible"),
                            "path": path, "kind": kind, "index": i})
        if alias:
            book.alias[s.get("name")] = f"H{i:02d}"
    # libros externos: el índice [n] de las fórmulas sigue el orden de externalReferences
    for i, er in enumerate(wb.findall("m:externalReferences/m:externalReference", NS), 1):
        _, path, _ = rels.get(er.get(R_ID), ("", "", ""))
        target = "<desconocido>"
        for _, (_, t, mode) in read_rels(z, path).items():
            if mode == "External":
                target = file_name_only(t)
        book.external_books[str(i)] = target
    for sh in book.sheets:  # tablas -> hoja
        for _, (k, t, _) in read_rels(z, sh["path"]).items():
            if k == "table" and t in z.namelist():
                tr = ET.fromstring(z.read(t))
                book.table_to_sheet[tr.get("displayName") or tr.get("name")] = sh["name"]
    for dn in wb.findall("m:definedNames/m:definedName", NS):
        text = dn.text or ""
        refs = re.findall(r"(?:'((?:[^']|'')+)'|([^\s'!(),=+\-*/&^<>;\"]+))!", text)
        target = {(a or b).replace("''", "'") for a, b in refs}
        book.name_to_sheets.setdefault(dn.get("name"), set()).update(s for s in target if not s.startswith("["))
        local = dn.get("localSheetId")
        scope = "Libro"
        if local is not None and int(local) < len(book.sheets):
            scope = book.sheet_label(book.sheets[int(local)]["name"])
        book.defined_names.append({"name": dn.get("name"), "ambito": scope,
                                   "oculto": dn.get("hidden", "0") in ("1", "true"), "text": text})
    return book


# --------------------------------------------------------------------------- análisis por hoja
@dataclass
class SheetStats:
    name: str
    label: str
    state: str
    dimension: str = ""
    max_row: int = 0
    max_col: int = 0
    n_formulas: int = 0
    n_num_const: int = 0
    n_text_const: int = 0
    errors: Counter = field(default_factory=Counter)
    hidden_rows: int = 0
    hidden_cols: int = 0
    merged: int = 0
    validations: int = 0
    cond_formats: int = 0
    protected: bool = False
    patterns: Counter = field(default_factory=Counter)
    pattern_example: dict = field(default_factory=dict)  # patrón -> (celda, A1)
    pattern_info: dict = field(default_factory=dict)  # patrón -> Parsed
    deps: Counter = field(default_factory=Counter)  # hoja leída -> nº de celdas
    ext_deps: Counter = field(default_factory=Counter)
    findings: list = field(default_factory=list)  # (severidad, rango, tipo, detalle)


def analyse_sheet(z: zipfile.ZipFile, sh: dict, book: Book) -> SheetStats:
    st = SheetStats(sh["name"], book.sheet_label(sh["name"]), sh["state"])
    if sh["kind"] != "worksheet" or sh["path"] not in z.namelist():
        st.findings.append(("info", "", "Hoja no estándar",
                            f"Tipo de parte: {sh['kind'] or 'desconocido'} (p. ej. hoja de gráfico o de macros)"))
        return st
    cell_pat: dict = {}
    num_const_cols: dict = defaultdict(list)
    error_cells: list = []
    shared: dict = {}  # si -> Parsed de la celda maestra
    pending: list = []

    def record(row: int, col: int, p: Parsed):
        cell_pat[(row, col)] = p.pattern
        st.patterns[p.pattern] += 1
        if p.pattern not in st.pattern_example:
            st.pattern_example[p.pattern] = (addr(row, col), p.a1)
            st.pattern_info[p.pattern] = p
        for s in p.sheets:
            if s != sh["name"]:
                st.deps[s] += 1
        for e in p.externals:
            st.ext_deps[e] += 1

    with z.open(sh["path"]) as fh:
        for _, el in ET.iterparse(fh, events=("end",)):
            tag = el.tag
            if tag == M + "c":
                row, col = split_cell(el.get("r"))
                f, v, t = el.find(M + "f"), el.find(M + "v"), el.get("t", "n")
                inline = el.find(M + "is")
                if f is not None or v is not None or inline is not None:
                    st.max_row, st.max_col = max(st.max_row, row), max(st.max_col, col)
                if f is not None:
                    st.n_formulas += 1
                    ftype = f.get("t", "normal")
                    if ftype == "dataTable":
                        p = Parsed("<tabla de datos>", "<tabla de datos>", frozenset(), frozenset(), frozenset(),
                                   frozenset(), (), (), False, False, False)
                        record(row, col, p)
                    elif ftype == "shared" and not f.text:
                        # miembro de fórmula compartida: mismo patrón R1C1 que la maestra
                        si = f.get("si")
                        if si in shared:
                            record(row, col, shared[si])
                        else:
                            pending.append((row, col, si))
                    else:
                        p = parse_formula(f.text or "", row, col, book, sh["name"])
                        if ftype == "shared":
                            shared[f.get("si")] = p
                        record(row, col, p)
                    if t == "e" and v is not None:
                        error_cells.append((addr(row, col), v.text or "", True))
                elif v is not None or inline is not None:
                    if t == "e":
                        error_cells.append((addr(row, col), v.text if v is not None else "", False))
                    elif t in ("s", "str", "inlineStr"):
                        st.n_text_const += 1
                    elif t == "n":
                        st.n_num_const += 1
                        num_const_cols[col].append(row)
                el.clear()
            elif tag == M + "row":
                if el.get("hidden") in ("1", "true"):
                    st.hidden_rows += 1
                el.clear()
            elif tag == M + "dimension":
                st.dimension = el.get("ref", "")
            elif tag == M + "col":
                if el.get("hidden") in ("1", "true"):
                    st.hidden_cols += int(el.get("max", 0)) - int(el.get("min", 0)) + 1
            elif tag == M + "mergeCell":
                st.merged += 1
            elif tag == M + "dataValidation":
                st.validations += 1
                f1 = el.find(M + "formula1")
                if f1 is not None and f1.text:
                    p = parse_formula(f1.text, 1, 1, book, sh["name"])
                    others = sorted(book.sheet_label(s) for s in p.sheets if s != sh["name"])
                    if others:
                        st.findings.append(("info", el.get("sqref", ""), "Validación que lee otra hoja",
                                            f"Lista/regla basada en {', '.join(others)}: {p.a1}"))
            elif tag == M + "conditionalFormatting":
                st.cond_formats += 1
            elif tag == M + "sheetProtection":
                st.protected = True

    for row, col, si in pending:
        if si in shared:
            record(row, col, shared[si])

    find_issues(st, cell_pat, num_const_cols, error_cells, book)
    return st


def runs(cells: list) -> list:
    out = []
    for c in sorted(cells):
        if out and c == out[-1][1] + 1:
            out[-1] = (out[-1][0], c)
        else:
            out.append((c, c))
    return out


def number_severity(numbers: tuple) -> str:
    for x in numbers:
        try:
            val = float(x)
        except ValueError:
            continue
        if val in (100, 365, 366, 1000):
            continue
        if not val.is_integer() or abs(val) >= 100:
            return "media"
    return "baja"


def find_issues(st: SheetStats, cell_pat: dict, num_const_cols: dict, error_cells: list, book: Book):
    F = st.findings
    # 1) rango declarado mucho mayor que el contenido real
    if st.dimension and ":" in st.dimension:
        try:
            last_row, _ = split_cell(st.dimension.split(":")[1].replace("$", ""))
            if last_row - st.max_row > 1000 and last_row > 2 * max(st.max_row, 1):
                F.append(("media", st.dimension, "Rango usado inflado",
                          f"Rango declarado hasta la fila {fmt(last_row)}; contenido real hasta la fila {fmt(st.max_row)}. "
                          "Filas vacías con formato que inflan el archivo."))
        except ValueError:
            pass
    # 2) errores (valores en caché del último cálculo)
    for _, etype, _ in error_cells:
        st.errors[etype] += 1
    for cell, etype, is_f in error_cells[:MAX_PER_TYPE]:
        F.append(("alta" if etype == "#REF!" else "media", cell, "Error en celda",
                  f"{etype} ({'fórmula' if is_f else 'valor fijo'})"))
    if len(error_cells) > MAX_PER_TYPE:
        F.append(("info", "", "Error en celda", f"… y {len(error_cells) - MAX_PER_TYPE} celdas con error más"))
    # 3) problemas a nivel de patrón de fórmula
    for pat, p in st.pattern_info.items():
        cell, a1 = st.pattern_example[pat]
        n = st.patterns[pat]
        if p.ref_error:
            F.append(("alta", cell, "Referencia rota #REF!", f"{n} celdas con este patrón. Ej.: {a1}"))
        if p.externals:
            F.append(("alta", cell, "Vínculo a libro externo", f"{', '.join(sorted(p.externals))} · {n} celdas. Ej.: {a1}"))
        if p.volatile:
            F.append(("media", cell, "Función volátil",
                      f"{', '.join(sorted(set(p.volatile)))} · {n} celdas; oculta dependencias y recalcula siempre. Ej.: {a1}"))
        if p.iferror:
            F.append(("media", cell, "IFERROR/IFNA",
                      f"{n} celdas; puede ocultar errores reales (p. ej. claves que no cruzan). Ej.: {a1}"))
        if p.numbers:
            nums = "<ocultos>" if book.hide_numbers else ", ".join(p.numbers)
            F.append((number_severity(p.numbers), cell, "Constante incrustada", f"Números {nums} · {n} celdas. Ej.: {a1}"))
        if p.whole_col:
            F.append(("baja", cell, "Columna/fila completa",
                      f"{n} celdas; rendimiento y riesgo de sumar filas ajenas. Ej.: {a1}"))
    # 4) fórmulas distintas en filas o columnas comparables
    by_col: dict = defaultdict(dict)
    by_row: dict = defaultdict(dict)
    for (r, c), pat in cell_pat.items():
        by_col[c][r] = pat
        by_row[r][c] = pat
    for axis, groups in (("columna", by_col), ("fila", by_row)):
        count = 0
        for key, cells in sorted(groups.items()):
            if len(cells) < 5:
                continue
            dom, dn = Counter(cells.values()).most_common(1)[0]
            if dn == len(cells) or dn / len(cells) < 0.6:
                continue
            outliers = defaultdict(list)
            for pos, pat in cells.items():
                if pat != dom:
                    outliers[pat].append(pos)
            for pat, positions in outliers.items():
                for a, b in runs(positions):
                    count += 1
                    if count > MAX_PER_TYPE:
                        continue
                    if axis == "columna":
                        rng = addr(a, key) if a == b else f"{addr(a, key)}:{addr(b, key)}"
                    else:
                        rng = addr(key, a) if a == b else f"{addr(key, a)}:{addr(key, b)}"
                    F.append(("media", rng, f"Fórmula distinta en la {axis}",
                              f"Dominante ({dn}/{len(cells)}): {dom} · Distinta: {pat}"))
        if count > MAX_PER_TYPE:
            F.append(("info", "", f"Fórmula distinta en la {axis}", f"… y {count - MAX_PER_TYPE} casos más"))
    # 5) constantes numéricas entre fórmulas de la misma columna
    count = 0
    for c, rows in sorted(num_const_cols.items()):
        frows = sorted(by_col.get(c, {}))
        if len(frows) < 5:
            continue
        inside = [r for r in rows if frows[0] < r < frows[-1]]
        if not inside or len(frows) / (len(frows) + len(inside)) < 0.8:
            continue
        for a, b in runs(inside):
            count += 1
            if count <= MAX_PER_TYPE:
                rng = addr(a, c) if a == b else f"{addr(a, c)}:{addr(b, c)}"
                F.append(("alta", rng, "Valor fijo entre fórmulas",
                          f"Constante numérica en una columna donde {len(frows)} celdas son fórmula: "
                          "posible valor pegado sobre fórmula"))
    if count > MAX_PER_TYPE:
        F.append(("info", "", "Valor fijo entre fórmulas", f"… y {count - MAX_PER_TYPE} casos más"))


# --------------------------------------------------------------------------- objetos del libro
def collect_objects(z: zipfile.ZipFile, book: Book, stats: dict):
    tables, pivots = [], []
    names = set(z.namelist())
    for sh in book.sheets:
        for _, (k, t, _) in read_rels(z, sh["path"]).items():
            if k == "table" and t in names:
                tr = ET.fromstring(z.read(t))
                cols = [c.get("name", "") for c in tr.findall("m:tableColumns/m:tableColumn", NS)]
                tables.append({"hoja": book.sheet_label(sh["name"]), "tabla": tr.get("displayName"),
                               "rango": tr.get("ref"), "n_columnas": len(cols), "columnas": " | ".join(cols)})
            elif k == "pivotTable" and t in names:
                pr = ET.fromstring(z.read(t))
                loc = pr.find("m:location", NS)
                source = ""
                for _, (k2, t2, _) in read_rels(z, t).items():
                    if k2 != "pivotCacheDefinition" or t2 not in names:
                        continue
                    cd = ET.fromstring(z.read(t2))
                    ws = cd.find("m:cacheSource/m:worksheetSource", NS)
                    if ws is None:
                        cs = cd.find("m:cacheSource", NS)
                        source = f"<origen {cs.get('type') if cs is not None else '?'}>"
                        continue
                    src = ws.get("sheet") or book.table_to_sheet.get(ws.get("name", ""))
                    source = f"{book.sheet_label(ws.get('sheet'))}!{ws.get('ref')}" if ws.get("sheet") else ws.get("name", "")
                    if src and src in stats and src != sh["name"]:
                        stats[sh["name"]].deps[src] += 1
                pivots.append({"hoja": book.sheet_label(sh["name"]), "tabla_dinamica": pr.get("name"),
                               "ubicacion": loc.get("ref") if loc is not None else "", "origen": source})
    connections = []
    if "xl/connections.xml" in names:
        root = ET.fromstring(z.read("xl/connections.xml"))
        types = {"1": "ODBC", "2": "DAO", "4": "Web", "5": "OLE DB", "6": "Texto"}
        for c in root.findall("m:connection", NS):
            db = c.find("m:dbPr", NS)
            conn = db.get("connection", "") if db is not None else ""
            connections.append({"nombre": c.get("name"),
                                "tipo": "Power Query" if "Mashup" in conn else types.get(c.get("type", ""), c.get("type", "")),
                                "refresco_al_abrir": "sí" if c.get("refreshOnLoad", "0") in ("1", "true") else ""})
    has_macros = any(n.lower().endswith("vbaproject.bin") for n in names)
    return tables, pivots, connections, extract_power_query(z), has_macros


def extract_power_query(z: zipfile.ZipFile) -> str:
    """Extrae el código M de Power Query (parte DataMashup), con las URL enmascaradas."""
    for name in z.namelist():
        if not name.startswith("customXml/item") or "/_rels/" in name or "Props" in name:
            continue
        raw = z.read(name)
        text = raw.decode("utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else raw.decode("utf-8", "ignore")
        if "DataMashup" not in text:
            continue
        try:
            b64 = re.search(r"<(?:\w+:)?DataMashup[^>]*>([A-Za-z0-9+/=\s]+)</", text).group(1)
            data = base64.b64decode(b64)
            size = struct.unpack("<I", data[4:8])[0]
            with zipfile.ZipFile(io.BytesIO(data[8:8 + size])) as pkg:
                for n in pkg.namelist():
                    if n.endswith(".m"):
                        return mask_urls(pkg.read(n).decode("utf-8", "ignore"))
        except Exception as exc:  # noqa: BLE001 - mejor esfuerzo
            return f"<Power Query detectado, pero no se pudo extraer el código M: {exc}>"
    return ""


# --------------------------------------------------------------------------- salida
def write_csv(path: Path, rows: list, fields: list):
    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=fields, delimiter=SEP, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


TEMPLATE_COLS = ["proposito", "tipo (input/calculo/control/output/reporte/soporte/historico/obsoleta?)",
                 "usuarios", "frecuencia_uso", "fuente_datos", "actualizacion (manual/query/vinculo/pegado)",
                 "periodo_y_unidades", "problemas_conocidos", "prioridad (alta/media/baja)", "dudas"]
CERTAIN = {"Referencia rota #REF!", "Vínculo a libro externo", "Error en celda", "Rango usado inflado"}


def run(xlsx: Path, out: Path, alias: bool = False, hide_numbers: bool = False) -> dict:
    out.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(xlsx) as z:
        book = load_book(z, alias, hide_numbers)
        stats = {}
        for sh in book.sheets:
            print(f"  analizando {book.sheet_label(sh['name'])} …", file=sys.stderr)
            stats[sh["name"]] = analyse_sheet(z, sh, book)
        tables, pivots, connections, m_code, has_macros = collect_objects(z, book, stats)
    L = book.sheet_label

    dependents = defaultdict(set)
    for s in stats.values():
        for d in s.deps:
            dependents[d].add(s.name)
    vis = {"visible": "visible", "hidden": "oculta", "veryHidden": "muy oculta"}
    hojas = []
    for sh in book.sheets:
        s = stats[sh["name"]]
        row = {
            "n": sh["index"], "hoja": s.label, "visibilidad": vis.get(s.state, s.state),
            "rango_declarado": s.dimension, "ultima_fila_real": s.max_row,
            "ultima_col_real": num_to_col(s.max_col) if s.max_col else "",
            "formulas": s.n_formulas, "patrones_distintos": len(s.patterns),
            "constantes_num": s.n_num_const, "constantes_texto": s.n_text_const,
            "errores": sum(s.errors.values()), "filas_ocultas": s.hidden_rows, "cols_ocultas": s.hidden_cols,
            "celdas_combinadas": s.merged, "validaciones": s.validations,
            "formatos_condicionales": s.cond_formats, "protegida": "sí" if s.protected else "",
            "lee_de": ", ".join(sorted(L(x) for x in s.deps)),
            "es_leida_por": ", ".join(sorted(L(x) for x in dependents[s.name])),
            "libros_externos": ", ".join(sorted(s.ext_deps)),
            "tablas": ", ".join(t["tabla"] for t in tables if t["hoja"] == s.label),
            "tablas_dinamicas": ", ".join(p["tabla_dinamica"] for p in pivots if p["hoja"] == s.label),
            "hallazgos_alta": sum(1 for f in s.findings if f[0] == "alta"),
            "hallazgos_media": sum(1 for f in s.findings if f[0] == "media"),
        }
        row.update({c: "" for c in TEMPLATE_COLS})
        hojas.append(row)
    write_csv(out / "hojas.csv", hojas, list(hojas[0].keys()) if hojas else ["hoja"])

    deps = [{"hoja": L(s.name), "lee_de": L(d), "celdas": n} for s in stats.values() for d, n in s.deps.most_common()]
    deps += [{"hoja": L(s.name), "lee_de": f"[externo] {e}", "celdas": n}
             for s in stats.values() for e, n in s.ext_deps.most_common()]
    write_csv(out / "dependencias.csv", deps, ["hoja", "lee_de", "celdas"])

    pats = [{"hoja": s.label, "celdas": n, "patron_r1c1": pat,
             "ejemplo_celda": s.pattern_example.get(pat, ("", ""))[0],
             "ejemplo_a1": s.pattern_example.get(pat, ("", ""))[1]}
            for s in stats.values() for pat, n in s.patterns.most_common(40)]
    write_csv(out / "patrones.csv", pats, ["hoja", "celdas", "patron_r1c1", "ejemplo_celda", "ejemplo_a1"])

    order = {"alta": 0, "media": 1, "baja": 2, "info": 3}
    hall = [{"severidad": f[0], "hoja": s.label, "celda_rango": f[1], "tipo": f[2], "detalle": f[3]}
            for s in stats.values() for f in s.findings]
    hall.sort(key=lambda r: (order.get(r["severidad"], 9), r["hoja"], r["tipo"]))
    for i, h in enumerate(hall, 1):
        h.update({"id": f"F{i:04d}", "certeza": "alta" if h["tipo"] in CERTAIN else "media",
                  "revisado_por": "", "conclusion": ""})
    write_csv(out / "hallazgos.csv", hall,
              ["id", "severidad", "hoja", "celda_rango", "tipo", "detalle", "certeza", "revisado_por", "conclusion"])

    names_rows = []
    for dn in book.defined_names:
        txt = dn["text"]
        for real, al in book.alias.items():
            txt = txt.replace(f"'{real.replace(chr(39), chr(39) * 2)}'!", f"{al}!").replace(f"{real}!", f"{al}!")
        names_rows.append({"nombre": dn["name"], "ambito": dn["ambito"], "oculto": "sí" if dn["oculto"] else "",
                           "refiere_a": re.sub(r'"[^"]*"', "<txt>", mask_urls(txt)),
                           "roto": "sí" if "#REF!" in txt.upper() else ""})
    write_csv(out / "nombres_definidos.csv", names_rows, ["nombre", "ambito", "oculto", "refiere_a", "roto"])
    write_csv(out / "tablas.csv", tables, ["hoja", "tabla", "rango", "n_columnas", "columnas"])
    write_csv(out / "tablas_dinamicas.csv", pivots, ["hoja", "tabla_dinamica", "ubicacion", "origen"])
    write_csv(out / "conexiones.csv", connections, ["nombre", "tipo", "refresco_al_abrir"])
    if m_code:
        (out / "power_query.m.txt").write_text(m_code, encoding="utf-8")

    ids = {sh["name"]: f"S{sh['index']}" for sh in book.sheets}
    lines = ["flowchart LR"]
    ext_ids: dict = {}
    for sh in book.sheets:
        o, c = ("[", "]") if sh["state"] == "visible" else ("[/", "/]")
        lines.append(f'  {ids[sh["name"]]}{o}"{L(sh["name"])}"{c}')
    for s in stats.values():
        for d, n in s.deps.items():
            if d in ids:
                lines.append(f"  {ids[d]} -->|{n}| {ids[s.name]}")
        for e, n in s.ext_deps.items():
            lines.append(f'  {ext_ids.setdefault(e, f"X{len(ext_ids) + 1}")}(("{e}")) -->|{n}| {ids[s.name]}')
    (out / "dependencias.mmd").write_text("\n".join(lines) + "\n", encoding="utf-8")

    if alias:
        mapping = out.parent / (out.name + "_NO_COMPARTIR_alias_hojas.csv")
        write_csv(mapping, [{"alias": v, "hoja_real": k} for k, v in book.alias.items()], ["alias", "hoja_real"])

    n_vis = Counter(h["visibilidad"] for h in hojas)
    sev = Counter(h["severidad"] for h in hall)
    tipos = Counter((h["severidad"], h["tipo"]) for h in hall)
    aisladas = [h["hoja"] for h in hojas if not h["es_leida_por"] and not h["lee_de"]]
    md = [
        f"# Inventario estructural — {'<libro>' if alias else xlsx.name}", "",
        "Generado por `inventario_libro.py` (solo lectura, sin valores de celdas). Revisar antes de compartir.", "",
        "## Resumen", "",
        f"- Hojas: {len(hojas)} ({', '.join(f'{v} {k}' for k, v in n_vis.items())})",
        f"- Fórmulas: {fmt(sum(h['formulas'] for h in hojas))}",
        f"- Tablas: {len(tables)} · Tablas dinámicas: {len(pivots)} · Nombres definidos: {len(names_rows)} "
        f"(rotos: {sum(1 for n in names_rows if n['roto'])}) · Conexiones: {len(connections)}",
        f"- Libros externos: {', '.join(sorted({e for s in stats.values() for e in s.ext_deps})) or 'ninguno'}",
        f"- Power Query: {'sí (ver power_query.m.txt)' if m_code else 'no detectado'} · Macros VBA: {'sí' if has_macros else 'no'}",
        f"- Hallazgos: {sev.get('alta', 0)} alta · {sev.get('media', 0)} media · {sev.get('baja', 0)} baja · {sev.get('info', 0)} info",
        f"- Hojas sin dependencias en ningún sentido (revisar, no borrar): {', '.join(aisladas) or 'ninguna'}", "",
        "## Hallazgos por tipo", "", "| Severidad | Tipo | Nº |", "|---|---|---|",
    ]
    md += [f"| {s} | {t} | {n} |" for (s, t), n in sorted(tipos.items(), key=lambda x: (order.get(x[0][0], 9), -x[1]))]
    md += ["", "## Hojas", "",
           "| # | Hoja | Visibilidad | Fórmulas | Patrones | Lee de | Es leída por | Alta | Media |",
           "|---|---|---|---|---|---|---|---|---|"]
    md += [f"| {h['n']} | {h['hoja']} | {h['visibilidad']} | {fmt(h['formulas'])} | {h['patrones_distintos']} | "
           f"{h['lee_de']} | {h['es_leida_por']} | {h['hallazgos_alta']} | {h['hallazgos_media']} |" for h in hojas]
    (out / "resumen.md").write_text("\n".join(md) + "\n", encoding="utf-8")
    return {"hojas": hojas, "hallazgos": hall, "deps": deps, "tables": tables, "pivots": pivots,
            "names": names_rows, "connections": connections, "m_code": m_code, "macros": has_macros}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("libro", type=Path, help="Ruta del .xlsx o .xlsm (no se modifica)")
    ap.add_argument("salida", type=Path, help="Carpeta de salida")
    ap.add_argument("--alias-hojas", action="store_true", help="Sustituye los nombres de hoja por H01, H02…")
    ap.add_argument("--ocultar-numeros", action="store_true", help="Sustituye los números de las fórmulas por <num>")
    a = ap.parse_args(argv)
    if a.libro.suffix.lower() not in (".xlsx", ".xlsm"):
        ap.error("Solo .xlsx o .xlsm. Para .xlsb o .xls, guarda una copia como .xlsx.")
    res = run(a.libro, a.salida, a.alias_hojas, a.ocultar_numeros)
    print(f"Listo: {len(res['hojas'])} hojas, {len(res['hallazgos'])} hallazgos → {a.salida}", file=sys.stderr)


if __name__ == "__main__":
    main()
