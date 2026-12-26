# SPDX-License-Identifier: MPL-2.0

"""Prueba sintética, diseñada a partir de tdf#174254. No usa datos del informe original.
Uso: python lists.py [--soffice RUTA] [--out CARPETA] [--check]
Requiere Python 3.9+, LibreOffice y pdftotext (Poppler) disponibles en PATH.
Sin --check registra el resultado sin exigir que el defecto esté corregido.
"""

import argparse
import json
import re
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ODF_MIME = "application/vnd.oasis.opendocument.text"
XMLNS = '''xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"'''
STYLE = """<text:list-style style:name="OneStyle">
 <text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix=".">
  <style:list-level-properties text:space-before="0.5cm" text:min-label-width="0.8cm"/>
 </text:list-level-style-number>
</text:list-style>"""
MANIFEST = """<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text" manifest:version="1.3"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
</manifest:manifest>"""
WORD = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def block(name, start, continuation):
    extra = f' text:continue-list="list{continuation}"' if continuation else ""
    result = f'<text:p>Grupo {name}</text:p><text:list xml:id="list{name}" text:style-name="OneStyle"{extra}>'
    for i in range(1, 4):
        attr = f' text:start-value="{start}"' if i == 1 and start else ""
        result += f"<text:list-item{attr}><text:p>Item{name}{i}</text:p></text:list-item>"
    return result + "</text:list>"


def create_odt(path, groups):
    body = "".join(block(name, start, continuation) for name, start, continuation in groups)
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("mimetype", ODF_MIME)
        archive.writestr("META-INF/manifest.xml", MANIFEST)
        archive.writestr(
            "styles.xml",
            f'<office:document-styles {XMLNS} office:version="1.3"><office:styles>{STYLE}</office:styles></office:document-styles>',
        )
        archive.writestr(
            "content.xml",
            f'<office:document-content {XMLNS} office:version="1.3"><office:body><office:text>{body}</office:text></office:body></office:document-content>',
        )


def create_docx(path, groups):
    # Use one decimal numbering definition and explicitly independent instances.
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    doc = Document()
    doc.core_properties.author = "QA"
    numbering = doc.part.numbering_part.element
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), "100")
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    for tag, value in [("start", "1"), ("numFmt", "decimal"), ("lvlText", "%1.")]:
        child = OxmlElement("w:" + tag)
        child.set(qn("w:val"), value)
        lvl.append(child)
    abstract.append(lvl)
    numbering.insert(0, abstract)
    ids = {}
    for group, start, previous in groups:
        doc.add_paragraph("Grupo " + group)
        if previous:
            ids[group] = ids[previous]
        else:
            num = numbering.add_num(100)
            ids[group] = num.numId
            num.add_lvlOverride(ilvl=0).add_startOverride(start or 1)
        for i in range(1, 4):
            p = doc.add_paragraph(f"Item{group}{i}")
            props = p._p.get_or_add_pPr().get_or_add_numPr()
            props.get_or_add_ilvl().val = 0
            props.get_or_add_numId().val = ids[group]
    doc.save(path)


def package_details(path):
    with zipfile.ZipFile(path) as archive:
        doc = ET.fromstring(archive.read("word/document.xml"))
        numbering = ET.fromstring(archive.read("word/numbering.xml"))
    counters = {}
    for p in doc.iter(WORD + "p"):
        text = "".join(e.text or "" for e in p.iter(WORD + "t"))
        if text.startswith("Item"):
            num = p.find(f"./{WORD}pPr/{WORD}numPr/{WORD}numId")
            counters[text] = num.get(WORD + "val") if num is not None else None
    overrides = {}
    for counter in numbering.findall(WORD + "num"):
        values = [n.get(WORD + "val") for n in counter.iter(WORD + "startOverride")]
        if values:
            overrides[counter.get(WORD + "numId")] = values
    return {"numId": counters, "startOverride": overrides}


def run(args):
    return subprocess.run(
        args, capture_output=True, check=True, timeout=100, encoding="utf-8", errors="replace"
    ).stdout


def execute(soffice, output, profile, input_docx):
    def convert(source, subdir, fmt):
        target = output / subdir
        target.mkdir(parents=True, exist_ok=True)
        dst = target / (source.stem + "." + fmt.partition(":")[0])
        if dst.exists():
            raise FileExistsError(f"Utiliza otra carpeta de salida para evitar sobrescribir {dst}")
        result = run(
            [
                soffice,
                "-env:UserInstallation=" + profile.as_uri(),
                "--headless",
                "--convert-to",
                fmt,
                "--outdir",
                str(target),
                str(source),
            ]
        )
        if not dst.is_file():
            raise RuntimeError(f"Fallo de conversión de {source} a {fmt}. {result}")
        return dst

    def labels(pdf):
        text = run(["pdftotext", "-enc", "UTF-8", "-layout", str(pdf), "-"])
        return [[item, int(value)] for value, item in re.findall(r"(\d+)\.\s*(Item[A-Z]\d)", text)]

    results = {"version": run([soffice, "--version"]).strip(), "casos": {}}
    scenarios = [
        ("reinicio", [("A", None, None), ("B", None, None), ("C", 1, None)], [1, 1, 1]),
        ("continuar", [("A", None, None), ("B", None, "A")], [1, 4]),
        ("reinicio7", [("A", None, None), ("B", 7, None)], [1, 7]),
    ]
    for name, groups, initial in scenarios:
        expected = [
            [f"Item{g[0]}{i + 1}", first + i] for g, first in zip(groups, initial) for i in range(3)
        ]
        if input_docx:
            src = output / (name + ".docx")
            create_docx(src, groups)
        else:
            src = output / (name + ".odt")
            if src.exists():
                raise FileExistsError(f"Selecciona una carpeta nueva, ya existe {src}")
            create_odt(src, groups)
        doc = convert(src, "docx", "docx:Office Open XML Text")
        baseline = labels(convert(src, "pdf-original" if input_docx else "pdf-odt", "pdf"))
        roundtrip = labels(convert(doc, "pdf-docx", "pdf"))
        status = (
            "CONTROL_INVALIDO"
            if expected != baseline
            else ("PASA" if roundtrip == expected else "FALLA")
        )
        results["casos"][name] = {
            "estado": status,
            "esperado": expected,
            ("docx_original" if input_docx else "odt"): baseline,
            "docx": roundtrip,
            **package_details(doc),
        }
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--soffice", default="soffice")
    parser.add_argument("--out", type=Path, default=Path("resultados-listas"))
    parser.add_argument("--check", action="store_true")
    parser.add_argument(
        "--input-docx",
        action="store_true",
        help="Usar como origen los tres controles DOCX sintéticos incluidos",
    )
    config = parser.parse_args()
    output = config.out.resolve()
    output.mkdir(parents=True, exist_ok=True)
    if any(output.iterdir()):
        parser.error("Elige una carpeta vacía con --out.")
    with tempfile.TemporaryDirectory() as profile:
        results = execute(config.soffice, output, Path(profile).resolve(), config.input_docx)
    report = json.dumps(results, ensure_ascii=False, indent=2)
    (output / "informe.json").write_text(report + "\n", encoding="utf-8")
    states = [case["estado"] for case in results["casos"].values()]
    if "CONTROL_INVALIDO" in states:
        raise SystemExit(2)
    if config.check and "FALLA" in states:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
