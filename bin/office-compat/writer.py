# SPDX-License-Identifier: MPL-2.0

"""Prueba DOCX independiente. Requiere python-docx, lxml y soffice. PDF opcional con pdftotext.
Ejemplo: python3 writer.py --out prueba --soffice /ruta/a/soffice
Se crean archivos sintéticos, sin abrir documentos ajenos. El directorio de salida debe ser nuevo.
"""

import argparse
import json
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml import parse_xml
from docx.shared import Cm, Pt
from lxml import etree

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
}


def xml(fragment):
    declarations = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items())
    return parse_xml(f"<x {declarations}>{fragment}</x>")[0]


def doc(title):
    d = Document()
    d.core_properties.author = "QA"
    d.core_properties.title = title
    d.add_heading(title, 1)
    d.styles["Normal"].font.name = "Liberation Sans"
    d.styles["Normal"].font.size = Pt(11)
    return d


def revisions(folder):
    for name, a in [("mismo", "QA1"), ("distinto", "QA2")]:
        d = doc("Revisiones anidadas")
        p = d.add_paragraph("Antes ")
        p._p.append(
            xml(
                f'''<w:ins w:id="0" w:author="QA1" w:date="2025-01-01T10:00:00Z"><w:del w:id="1" w:author="{a}" w:date="2025-01-01T11:00:00Z"><w:r><w:delText>X</w:delText></w:r></w:del></w:ins>'''
            )
        )
        p.add_run(" después")
        p = d.add_paragraph("Inserción simple ")
        p._p.append(
            xml(
                '<w:ins w:id="2" w:author="QA1" w:date="2025-01-01T10:00:00Z"><w:r><w:t>Y</w:t></w:r></w:ins>'
            )
        )
        p = d.add_paragraph("Borrado simple ")
        p._p.append(
            xml(
                '<w:del w:id="3" w:author="QA2" w:date="2025-01-01T11:00:00Z"><w:r><w:delText>Z</w:delText></w:r></w:del>'
            )
        )
        d.save(folder / f"revision_{name}.docx")


def forms(folder):
    d = doc("Controles en línea")
    fields = [
        (
            "estado",
            '<w:dropDownList><w:listItem w:displayText="Pendiente" w:value="01"/><w:listItem w:displayText="Entregado" w:value="02"/></w:dropDownList>',
            "Entregado",
        ),
        (
            "ciudad",
            '<w:comboBox><w:listItem w:displayText="Girona" w:value="GIR"/><w:listItem w:displayText="Lleida" w:value="LLE"/></w:comboBox>',
            "Girona",
        ),
        (
            "fecha",
            '<w:date w:fullDate="2025-01-15T00:00:00Z"><w:dateFormat w:val="dd/MM/yyyy"/><w:lid w:val="es-ES"/><w:storeMappedDataAs w:val="date"/><w:calendar w:val="gregorian"/></w:date>',
            "15/01/2025",
        ),
        (
            "aceptado",
            '<w14:checkbox><w14:checked w14:val="1"/><w14:checkedState w14:val="2611" w14:font="DejaVu Sans"/><w14:uncheckedState w14:val="2610" w14:font="DejaVu Sans"/></w14:checkbox>',
            "☑",
        ),
        ("nota", '<w:text w:multiLine="1"/>', "Una nota breve"),
    ]
    for i, (tag, params, label) in enumerate(fields, 1):
        p = d.add_paragraph(tag.capitalize() + "   ")
        p._p.append(
            xml(
                f'<w:sdt><w:sdtPr><w:alias w:val="{tag}"/><w:lock w:val="sdtLocked"/><w:id w:val="{i}"/><w:tag w:val="{tag}"/>{params}</w:sdtPr><w:sdtContent><w:r><w:t>{label}</w:t></w:r></w:sdtContent></w:sdt>'
            )
        )
    d.save(folder / "controles.docx")


def table(folder):
    d = doc("Una fila alta de dos columnas")
    s = d.sections[0]
    s.page_width = Cm(21)
    s.page_height = Cm(29.7)
    s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Cm(2)
    t = d.add_table(rows=1, cols=2)
    t.style = "Table Grid"
    for i, prefix in enumerate(["A", "B"]):
        c = t.cell(0, i)
        for n in range(1, 151):
            p = c.paragraphs[0] if n == 1 else c.add_paragraph()
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = Pt(16)
            p.add_run(f"ITEM{prefix}{n:03d}")
    d.add_paragraph("FIN_TABLA")
    d.save(folder / "tabla.docx")


def bookmark(folder):
    d = doc("Marcador y salto de página")
    p = d.add_paragraph()
    p._p.append(xml('<w:bookmarkStart w:id="1" w:name="Referencia1"/>'))
    p.add_run("ORIGEN")
    p._p.append(xml('<w:bookmarkEnd w:id="1"/>'))
    d.add_page_break()
    p = d.add_paragraph("DESTINO   ")
    p._p.append(
        xml('<w:hyperlink w:anchor="Referencia1"><w:r><w:t>Volver</w:t></w:r></w:hyperlink>')
    )
    d.save(folder / "marcador.docx")


def inspect(path):
    with zipfile.ZipFile(path) as f:
        tree = etree.fromstring(f.read("word/document.xml"))

    def x(expr, root=tree):
        return root.xpath(expr, namespaces=NS)

    def attrset(node):
        return {etree.QName(k).localname: v for k, v in node.attrib.items()}

    if path.stem.startswith("revision"):
        result = {}
        for key in "XYZ":
            nodes = x(f'//w:t[contains(., "{key}")] | //w:delText[contains(., "{key}")]')
            result[key] = [
                [
                    [etree.QName(a).localname, attrset(a).get("author")]
                    for a in x("ancestor::w:ins|ancestor::w:del", n)
                ]
                for n in nodes
            ]
        # Por párrafo se guarda [texto total, simulación de aceptar, simulación de rechazar].
        # Estas proyecciones XML solo cubren los casos sintéticos de esta prueba.
        result["paragraphs"] = [
            [
                "".join(x(".//w:t/text() | .//w:delText/text()", p)),
                "".join(x(".//w:t[not(ancestor::w:del)]/text()", p)),
                "".join(
                    x(
                        ".//w:t[not(ancestor::w:ins)]/text() | .//w:delText[not(ancestor::w:ins)]/text()",
                        p,
                    )
                ),
            ]
            for p in x("//w:body/w:p")[1:]
        ]
        return result
    if path.stem == "controles":
        return [
            {
                "text": "".join(x("w:sdtContent//w:t/text()", s)),
                "properties": [[etree.QName(z).localname, attrset(z)] for z in x("w:sdtPr//*", s)],
            }
            for s in x("//w:sdt")
        ]
    if path.stem == "tdf174340":
        return section_items(" ".join(x("//w:t/text()")))
    if path.stem == "tabla":
        return dict(
            rows=len(x("//w:tr")), cells=len(x("//w:tc")), **items(" ".join(x("//w:t/text()")))
        )
    return {
        "bookmark": x("//w:bookmarkStart/@w:name"),
        "anchor": x("//w:hyperlink/@w:anchor"),
        "page_breaks": len(x('//w:br[@w:type="page"]')),
        "page_break_before": len(x('//w:pageBreakBefore[not(@w:val="false") and not(@w:val="0")]')),
    }


def section_items(text):
    # tdf#174340 can cut off both cells while still painting the text after the table.
    return {col: re.findall(col + r"[0-9]{3}", text) for col in "AB"} | {"end": "END" in text}


def items(text):
    expected = {f"ITEM{key}{n:03d}" for key in "AB" for n in range(1, 151)}
    matches = re.findall(r"ITEM[AB][0-9]{3}", text)
    return {
        "unique": len(set(matches)),
        "missing": sorted(expected - set(matches)),
        "total": len(matches),
        "end": "FIN_TABLA" in text,
    }


def pdf_info(path):
    contents = subprocess.check_output(["pdftotext", "-enc", "UTF-8", "-layout", str(path), "-"]).decode("utf-8")
    pages = contents.rstrip("\f").split("\f")
    info = {"pages": len(pages)}
    if path.stem == "tdf174340":
        info.update(section_items(contents))
    if path.stem == "tabla":
        info.update(items(contents))
    if path.stem == "marcador":
        for k in ["ORIGEN", "DESTINO"]:
            info[k] = [n for n, p in enumerate(pages, 1) if k in p]
    return info


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, default=Path("resultados"))
    parser.add_argument("--soffice", default="soffice")
    parser.add_argument("--sin-pdf", action="store_true")
    a = parser.parse_args()
    base = a.out.resolve()
    base.mkdir(exist_ok=False, parents=True)
    data = {
        "version": subprocess.check_output([a.soffice, "--version"], text=True).strip(),
        "xml": {},
        "pdf": {},
    }

    def convert(source, target, mode):
        target.mkdir()
        with TemporaryDirectory(dir=base) as tmp:
            inputs = sorted(source.glob("*.docx"))
            proc = subprocess.run(
                [
                    a.soffice,
                    "-env:UserInstallation=" + Path(tmp).as_uri(),
                    "--headless",
                    "--convert-to",
                    mode,
                    "--outdir",
                    str(target),
                    *map(str, inputs),
                ],
                check=False,
                capture_output=True,
                timeout=120,
            )
            if proc.returncode or not all(
                (target / f"{f.stem}.{mode.split(':')[0]}").is_file() for f in inputs
            ):
                raise RuntimeError(proc.stdout + proc.stderr)

    origin = base / "entrada"
    origin.mkdir()
    shutil.copyfile(Path(__file__).with_name("tdf174340.docx"), origin / "tdf174340.docx")
    for func in [revisions, forms, table, bookmark]:
        func(origin)
    prev = origin
    for idx, folder in enumerate([origin, base / "guardado1", base / "guardado2"]):
        if idx:
            convert(prev, folder, "docx:MS Word 2007 XML")
        data["xml"][folder.name] = {f.name: inspect(f) for f in sorted(folder.glob("*.docx"))}
        if not a.sin_pdf and shutil.which("pdftotext"):
            dest = base / ("pdf" + str(idx))
            convert(folder, dest, "pdf:writer_pdf_Export")
            data["pdf"][folder.name] = {f.name: pdf_info(f) for f in sorted(dest.glob("*.pdf"))}
        prev = folder
    (base / "resultados.json").write_text(
        json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(data["version"])


if __name__ == "__main__":
    main()
