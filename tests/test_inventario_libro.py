"""Pruebas de tools/inventario_libro.py con un libro 100 % sintético (sin datos reales)."""
from __future__ import annotations

import csv
import re
import shutil
import sys
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
import inventario_libro as inv  # noqa: E402


def _patch_sheet(path: Path, sheet_xml: str, fn):
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == sheet_xml:
                data = fn(data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


def _append_to_row(xml: str, row: int, cell: str) -> str:
    return re.sub(rf'(<row r="{row}"[^>]*>.*?)(</row>)', lambda m: m.group(1) + cell + m.group(2),
                  xml, count=1, flags=re.S)


@pytest.fixture()
def libro(tmp_path: Path) -> Path:
    wb = Workbook()
    inp = wb.active
    inp.title = "INPUT"
    inp.append(["Edificio", "Superficie_m2", "Renta_anual", "Ciudad"])
    for i in range(2, 12):  # 10 edificios ficticios
        inp.append([f"ED-{i:03d}", 1000 + i, 100000 + i * 1000, "Ciudad A"])
    inp.add_table(Table(displayName="tContratos", ref="A1:D11"))
    dv = DataValidation(type="list", formula1="Listas!$A$1:$A$3")
    inp.add_data_validation(dv)
    dv.add("D2:D11")

    calc = wb.create_sheet("Cálculo renta")
    calc.sheet_state = "hidden"
    calc["A1"] = "Renta mensual"
    for r in range(2, 12):
        calc[f"A{r}"] = f"=INPUT!C{r}/12"
        calc[f"B{r}"] = f"=A{r}*1.03"  # constante incrustada (indexación)
        calc[f"C{r}"] = f"=IFERROR(A{r}/INPUT!B{r},0)"
    calc["A7"] = 999  # valor pegado sobre una columna de fórmulas
    calc["A9"] = "=INPUT!C9/12+INPUT!C9*0"  # fórmula distinta en una columna homogénea
    calc["D2"] = '=SUM(INDIRECT("INPUT!C2:C11"))'
    calc["E2"] = "=[1]Hoja1!$Q$6"  # vínculo externo
    calc["F2"] = "=SUM(INPUT!C:C)"

    out = wb.create_sheet("OUTPUT")
    out.sheet_state = "veryHidden"
    out["A1"] = "=SUM('Cálculo renta'!A2:A11)"
    out["A2"] = "=SUM(tContratos[Renta_anual])"
    out["A3"] = "=TasaIPC*2"
    out["A4"] = "=#REF!+1"

    listas = wb.create_sheet("Listas")
    for i, v in enumerate(["Ciudad A", "Ciudad B", "Ciudad C"], 1):
        listas[f"A{i}"] = v
    wb.create_sheet("Vieja")["A1"] = "nota sin vínculos"
    wb.defined_names["TasaIPC"] = DefinedName("TasaIPC", attr_text="Listas!$B$1")

    path = tmp_path / "sintetico.xlsx"
    wb.save(path)

    # Simula lo que guarda Excel: fórmula compartida, error en caché y rango usado inflado
    def patch(xml: str) -> str:
        for r in range(2, 7):
            cell = ('<c r="G2"><f t="shared" ref="G2:G6" si="0">A2+B2</f></c>' if r == 2
                    else f'<c r="G{r}"><f t="shared" si="0"/></c>')
            xml = _append_to_row(xml, r, cell)
        xml = _append_to_row(xml, 3, '<c r="H3" t="e"><f>1/0</f><v>#DIV/0!</v></c>')
        return re.sub(r'<dimension ref="[^"]+"/>', '<dimension ref="A1:H50000"/>', xml)

    _patch_sheet(path, "xl/worksheets/sheet2.xml", patch)
    return path


def _read(p: Path):
    with p.open(encoding="utf-8-sig") as fh:
        return list(csv.DictReader(fh, delimiter=";"))


def test_inventario_hojas_y_visibilidad(libro, tmp_path):
    res = inv.run(libro, tmp_path / "out")
    hojas = {h["hoja"]: h for h in res["hojas"]}
    assert list(hojas) == ["INPUT", "Cálculo renta", "OUTPUT", "Listas", "Vieja"]
    assert hojas["Cálculo renta"]["visibilidad"] == "oculta"
    assert hojas["OUTPUT"]["visibilidad"] == "muy oculta"
    # A/B/C x10, menos 1 pegada, D2/E2/F2, G2:G6 compartida, H3
    assert hojas["Cálculo renta"]["formulas"] == 30 - 1 + 3 + 5 + 1
    assert hojas["INPUT"]["tablas"] == "tContratos"
    assert "proposito" in hojas["INPUT"]  # columnas de plantilla para completar


def test_dependencias(libro, tmp_path):
    res = inv.run(libro, tmp_path / "out")
    deps = {(d["hoja"], d["lee_de"]) for d in res["deps"]}
    assert ("Cálculo renta", "INPUT") in deps
    assert ("OUTPUT", "Cálculo renta") in deps
    assert ("OUTPUT", "INPUT") in deps  # vía referencia estructurada a la tabla
    assert ("OUTPUT", "Listas") in deps  # vía nombre definido TasaIPC
    assert ("Cálculo renta", "[externo] 1") in deps
    vieja = next(h for h in res["hojas"] if h["hoja"] == "Vieja")
    assert vieja["lee_de"] == "" and vieja["es_leida_por"] == ""


def test_hallazgos(libro, tmp_path):
    res = inv.run(libro, tmp_path / "out")
    tipos = {(h["hoja"], h["tipo"]) for h in res["hallazgos"]}
    calc = "Cálculo renta"
    for t in ["Valor fijo entre fórmulas", "Fórmula distinta en la columna", "Constante incrustada",
              "IFERROR/IFNA", "Función volátil", "Vínculo a libro externo", "Columna/fila completa",
              "Error en celda", "Rango usado inflado"]:
        assert (calc, t) in tipos, t
    assert ("OUTPUT", "Referencia rota #REF!") in tipos
    assert ("INPUT", "Validación que lee otra hoja") in tipos
    pegado = next(h for h in res["hallazgos"] if h["tipo"] == "Valor fijo entre fórmulas")
    assert pegado["celda_rango"] == "A7"
    distinta = [h["celda_rango"] for h in res["hallazgos"] if h["tipo"] == "Fórmula distinta en la columna"]
    assert "A9" in distinta
    ipc = next(h for h in res["hallazgos"] if h["tipo"] == "Constante incrustada" and "1.03" in h["detalle"])
    assert ipc["severidad"] == "media"


def test_formula_compartida_cuenta_en_patron(libro, tmp_path):
    inv.run(libro, tmp_path / "out")
    pats = _read(tmp_path / "out" / "patrones.csv")
    g = next(p for p in pats if p["patron_r1c1"] == "=RC[-6]+RC[-5]")
    assert int(g["celdas"]) == 5


def test_no_exporta_valores_ni_textos(libro, tmp_path):
    out = tmp_path / "out"
    inv.run(libro, out)
    dump = "".join(p.read_text(encoding="utf-8-sig") for p in out.iterdir())
    for secreto in ["ED-005", "Ciudad B", "nota sin vínculos", "107000", "INPUT!C2:C11"]:
        assert secreto not in dump, secreto
    assert "<txt>" in dump


def test_alias_y_ocultar_numeros(libro, tmp_path):
    out = tmp_path / "out"
    res = inv.run(libro, out, alias=True, hide_numbers=True)
    dump = "".join(p.read_text(encoding="utf-8-sig") for p in out.iterdir())
    assert "Cálculo renta" not in dump
    assert "INPUT!" not in dump and "OUTPUT" not in dump.replace("output/", "")
    assert "1.03" not in dump
    assert [h["hoja"] for h in res["hojas"]] == ["H01", "H02", "H03", "H04", "H05"]
    mapping = tmp_path / "out_NO_COMPARTIR_alias_hojas.csv"
    assert mapping.exists() and "Cálculo renta" in mapping.read_text(encoding="utf-8-sig")


def test_r1c1():
    p = inv.parse_formula("SUM('Mi hoja'!$A$1:B2)+C3", 3, 3, inv.Book(), "X")
    assert p.pattern == "=SUM('Mi hoja'!R1C1:R[-1]C[-1])+RC"
    assert p.sheets == frozenset({"Mi hoja", "X"})
