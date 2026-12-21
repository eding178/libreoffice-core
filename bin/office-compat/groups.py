# SPDX-License-Identifier: MPL-2.0

"""Exercise tdf#174266 at the group size boundary, with and without cached values."""

import json
import os
import platform
import subprocess
import tempfile
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import xlsxwriter

PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Formula/Calculation"><prop oor:name="UseThreadedCalculationForFormulaGroups" oor:op="fuse"><value>{mode}</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="UseOpenCL" oor:op="fuse"><value>false</value></prop></item>
</oor:items>"""
DEFAULT = "MIN(B{n}:C{n})-1"
VARIANTS = [
    ("correctos", 5, True, DEFAULT),
    ("argumentos", 5, True, "MIN(B{n},C{n})-1"),
    ("sin_cadena", 5, False, DEFAULT),
    ("semilla9", 9, True, DEFAULT),
    ("directa", 5, True, "B{n}-1"),
]


def fill(sheet, size, seed=5, chain=True, last=DEFAULT, cached=None):
    sheet.write_row("A1", ["Anterior", "Mas1", "Mas2", "Minimo"])

    def formula(address, expr, value):
        sheet.write_formula(address, "=" + expr, None, value if cached is None else cached)

    for n in range(2, size + 2):
        if n == 2 or not chain:
            sheet.write(f"A{n}", seed)
        else:
            formula(f"A{n}", f"D{n - 1}", seed)
        formula(f"B{n}", f"A{n}+1", seed + 1)
        formula(f"C{n}", f"A{n}+2", seed + 2)
        formula(f"D{n}", last.format(n=n), seed)


def cache_variant(source, target, label):
    # Keep the package identical except for the formula caches.
    with ZipFile(source) as src, ZipFile(target, "w", compression=ZIP_DEFLATED) as dst:
        for name in src.namelist():
            content = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                tree = ET.fromstring(content)
                cells = tree.findall(".//{*}c[{*}f]")
                if len(cells) != 399:
                    raise ValueError(f"{source}: {len(cells)} formulas instead of 399")
                for c in cells:
                    v = c.find("{*}v")
                    if label == "ausente":
                        c.remove(v)
                    elif label == "constante17":
                        v.text = "17"
                    elif label == "correcta":
                        v.text = {"A": "5", "B": "6", "C": "7", "D": "5"}[c.get("r")[0]]
                ET.register_namespace("", tree.tag[1:].split("}")[0])
                content = ET.tostring(tree, encoding="utf-8", xml_declaration=True)
            dst.writestr(name, content)


def check(zip_file, index, size, seed=5):
    sheet = ET.fromstring(zip_file.read(f"xl/worksheets/sheet{index}.xml"))
    values = {e.get("r"): e.findtext("{*}v") for e in sheet.findall(".//{*}c")}
    bad = {}
    for n in range(2, size + 2):
        for col, expected in zip("ABCD", (seed, seed + 1, seed + 2, seed)):
            cell = col + str(n)
            try:
                if float(values[cell]) == expected:
                    continue
            except (KeyError, TypeError, ValueError):
                pass
            bad[cell] = values.get(cell)
    return {
        "checked": 4 * size,
        "unexpected": len(bad),
        "D2": values.get("D2"),
        "first": list(bad.items())[:12],
    }


def calculate(root, binary, version):
    sizes = [99, 100, 101]
    labels = ["ceros", "correcta", "constante17", "ausente"]
    for folder in ("calculo", "cache", "variantes"):
        out = root / folder
        out.mkdir()
        samples = {}
        if folder == "calculo":
            for n in sizes:
                with xlsxwriter.Workbook(out / f"min{n}.xlsx") as book:
                    fill(book.add_worksheet(), n, cached=0)
        elif folder == "cache":
            for name in labels:
                cache_variant(root / "calculo/min100.xlsx", out / (name + ".xlsx"), name)
        else:
            with xlsxwriter.Workbook(out / "control.xlsx") as book:
                for name, seed, chain, last in VARIANTS:
                    fill(book.add_worksheet(name), 100, seed, chain, last)

        for mode in ("true", "false"):
            target = out / ("hilos-" + mode)
            target.mkdir()
            with tempfile.TemporaryDirectory() as prof:
                user = Path(prof) / "user"
                user.mkdir()
                (user / "registrymodifications.xcu").write_text(
                    PROFILE.format(mode=mode), encoding="utf-8"
                )
                subprocess.run(
                    [
                        binary,
                        "-env:UserInstallation=" + Path(prof).resolve().as_uri(),
                        "--headless",
                        "--convert-to",
                        "xlsx:Calc MS Excel 2007 XML",
                        "--outdir",
                        str(target),
                        *map(str, sorted(out.glob("*.xlsx"))),
                    ],
                    timeout=240,
                    check=True,
                )
            if folder == "calculo":
                for n in sizes:
                    with ZipFile(target / f"min{n}.xlsx") as z:
                        samples[f"{mode}-{n}"] = check(z, 1, n)
            elif folder == "cache":
                for name in labels:
                    with ZipFile(target / (name + ".xlsx")) as z:
                        samples[f"{mode}-{name}"] = check(z, 1, 100)
            else:
                for file in (
                    [out / "control.xlsx", target / "control.xlsx"]
                    if mode == "true"
                    else [target / "control.xlsx"]
                ):
                    with ZipFile(file) as z:
                        sheets = ET.fromstring(z.read("xl/workbook.xml")).findall(".//{*}sheet")
                        if [s.get("name") for s in sheets] != [v[0] for v in VARIANTS]:
                            raise ValueError(f"{file}: unexpected sheet names or order")
                        for index, (name, seed, _, _) in enumerate(VARIANTS, 1):
                            samples[f"{file.relative_to(out).as_posix()}|{name}"] = check(
                                z, index, 100, seed
                            )
        data = {
            "version": version,
            "arch": platform.machine(),
            "cpus": os.cpu_count(),
            "samples": samples,
        }
        (out / "resultado.json").write_text(json.dumps(data, indent=2), encoding="utf-8")
