# SPDX-License-Identifier: MPL-2.0

"""Prueba de conservación de XLSX. Python 3.10+ y XlsxWriter. Sin macros ni conexiones."""

import json
import os
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

import xlsxwriter

root = Path(sys.argv[1] if len(sys.argv) > 1 else "excel-nuevo").resolve()
root.mkdir(parents=True, exist_ok=False)
orig, once, twice = [root / d for d in ("original", "vuelta1", "vuelta2")]
for path in [orig, once, twice]:
    path.mkdir(exist_ok=True)
binary = os.getenv("SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice")
if not binary:
    raise SystemExit("Indique la ruta del ejecutable en SOFFICE.")
version = subprocess.check_output([binary, "--version"], text=True).strip()
print(version)


def book(name):
    w = xlsxwriter.Workbook(orig / (name + ".xlsx"))
    return w, w.add_worksheet("Prueba")


w, s = book("01-tabla")
s.set_column("A:D", 18)
s.add_table(
    "A1:C4",
    {
        "name": "Ventas",
        "style": "Table Style Medium 9",
        "columns": [
            {"header": "Cantidad"},
            {"header": "Precio"},
            {"header": "Importe", "formula": "=[@Cantidad]*[@Precio]"},
        ],
    },
)
for row, (cantidad, precio) in enumerate([(2, 3), (4, 5), (5, 7)], start=1):
    s.write_row(row, 0, [cantidad, precio])
    if row == 2:
        s.write_number(row, 2, 99)
    else:
        s.write_formula(
            row,
            2,
            "=Ventas[[#This Row],[Cantidad]]*Ventas[[#This Row],[Precio]]",
            None,
            cantidad * precio,
        )
s.write_formula("C6", "=SUM(Ventas[Importe])", None, 140)
w.close()
w, s = book("02-reglas")
s.set_column("A:E", 20)
green = w.add_format({"bg_color": "#91E9BC"})
bold = w.add_format({"bold": True})
for col, stop in zip(("A", "B"), (True, False)):
    s.write(col + "1", 12)
    s.conditional_format(
        col + "1",
        {"type": "cell", "criteria": ">", "value": 0, "format": green, "stop_if_true": stop},
    )
    s.conditional_format(col + "1", {"type": "cell", "criteria": ">", "value": 10, "format": bold})
s.write_column("D1", ["Alfa", "Beta", "Gamma"])
w.define_name("Opciones", "=Prueba!$D$1:$D$3")
s.data_validation(
    "C1:C5",
    {
        "validate": "list",
        "source": "=Opciones",
        "ignore_blank": False,
        "error_title": "Solo catálogo",
        "error_message": "Valor no incluido",
    },
)
s.data_validation(
    "E1:E5", {"validate": "list", "source": ["Laia", "Àlex", "Ángela"], "dropdown": False}
)
w.close()
w, s = book("03-funciones")
s.set_column("A:L", 22)
s.write_column("A1", [1, 2, 3])
s.write_column("B1", [10, 20, 30])
s.write_formula("C1", "=SUM(B1:B3)", None, 60)
s.write_formula("C2", "=XLOOKUP(2,A1:A3,B1:B3)", None, 20)
s.write_formula("C3", "=LET(x,3,x*2)", None, 6)
s.write_dynamic_array_formula("E1:E3", "=SEQUENCE(3,1,1,1)", None, 1)
s.write_dynamic_array_formula("G1:G2", "=FILTER(B1:B3,A1:A3>1)", None, 20)
s.write_dynamic_array_formula("I1:I3", "=UNIQUE(A1:A3)", None, 1)
s.write_formula("K1", "=SUM(ANCHORARRAY(E1))", None, 6)
s.write_formula("K2", "=LAMBDA(_xlpm.n,_xlpm.n*2)(3)", None, 6)
w.close()
w, s = book("04-controles")
s.set_column("A:G", 22)
s.write_row("A1", [2, 3, 7, 5])
s.add_sparkline("E1", {"range": "Prueba!A1:D1", "type": "column", "negative_points": True})
s.insert_checkbox("A3", True)
s.insert_checkbox("B3", False)
s.write_formula("C3", "=IF(A3,42,0)", None, 42)
s.write("D3", "Con nota")
s.write_comment("D3", "Nota sencilla para el control.", {"author": "Control"})
s.write_datetime(
    "A5", datetime(2024, 2, 29, 12, 30), w.add_format({"num_format": "yyyy-mm-dd hh:mm"})
)
s.write_string("B5", "00012345678901234567")
s.freeze_panes(1, 1)
w.close()
for source, dest in [(orig, once), (once, twice)]:
    with tempfile.TemporaryDirectory() as profile:
        files = sorted(source.glob("0?-*.xlsx"))
        subprocess.run(
            [
                binary,
                "-env:UserInstallation=" + Path(profile).resolve().as_uri(),
                "--headless",
                "--convert-to",
                "xlsx:Calc MS Excel 2007 XML",
                "--outdir",
                str(dest),
                *map(str, files),
            ],
            check=True,
            timeout=240,
        )
        assert all((dest / p.name).is_file() for p in files)


def inspect(p):
    with zipfile.ZipFile(p) as z:
        assert not z.testzip()

        def xml(path):
            node = ET.fromstring(z.read(path))
            for el in node.iter():
                el.tag = el.tag.split("}")[-1]
            return node

        def nodes(el, tag):
            return [{**c.attrib, "value": "".join(c.itertext())} for c in el.iter(tag)]

        sheet = xml("xl/worksheets/sheet1.xml")
        tables = [
            xml(n) for n in z.namelist() if n.startswith("xl/tables/table") and n.endswith(".xml")
        ]
        strings = (
            ["".join(t.itertext()) for t in xml("xl/sharedStrings.xml").iter("si")]
            if "xl/sharedStrings.xml" in z.namelist()
            else []
        )
        cells = {}
        for c in sheet.iter("c"):
            v = c.findtext("v")
            t = c.get("t", "n")
            if t == "s":
                v = strings[int(v)]
            if t == "inlineStr":
                v = "".join(c.find("is").itertext())
            if v is not None or c.find("f") is not None:
                cells[c.get("r")] = {"type": t, "v": v, "f": nodes(c, "f"), "cm": c.get("cm")}
        return {
            "cells": cells,
            "tables": [t.attrib for t in tables],
            "calculated": [a for t in tables for a in nodes(t, "calculatedColumnFormula")],
            "cf": [
                (r.get("sqref"), nodes(r, "cfRule")) for r in sheet.iter("conditionalFormatting")
            ],
            "validation": [
                {**a.attrib, "formula1": a.findtext("formula1"), "formula2": a.findtext("formula2")}
                for a in sheet.iter("dataValidation")
            ],
            "names": nodes(xml("xl/workbook.xml"), "definedName"),
            "sparkline": nodes(sheet, "sparkline"),
            "formats": nodes(xml("xl/styles.xml"), "numFmt"),
            "feature_bags": [n for n in z.namelist() if "featurepropertybag" in n.lower()],
            "metadata": "xl/metadata.xml" in z.namelist(),
            "comments": [n for n in z.namelist() if "comments" in n.lower()],
            "panes": nodes(sheet, "pane"),
        }


results = {
    p.stem: [inspect(d / p.name) for d in [orig, once, twice]]
    for p in sorted(orig.glob("0?-*.xlsx"))
}
(root / "resultados.json").write_text(
    json.dumps(
        {"soffice": version, "xlsxwriter": xlsxwriter.__version__, "casos": results},
        indent=2,
        ensure_ascii=False,
    ),
    encoding="utf-8",
)
