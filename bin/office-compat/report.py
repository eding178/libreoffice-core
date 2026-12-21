# SPDX-License-Identifier: MPL-2.0

"""Lee los JSON y compara señales, sin llamar a aplicaciones externas ni modificar el lote."""

import json


def read(root, file):
    return json.loads((root / file).read_text(encoding="utf-8"))


def metrics(root):
    m = {}
    for folder in ("calculo", "cache", "variantes"):
        data = read(root, folder + "/resultado.json")
        for name, value in data["samples"].items():
            m["E01 | " + folder + " | " + name.replace(chr(92), "/")] = (
                str(value["unexpected"]) + "/" + str(value["checked"])
            )
    for file in ("listlab/results/informe.json", "listlab/controles-docx/results/informe.json"):
        for name, case in read(root, file)["casos"].items():
            m["W03 | " + ("DOCX" if "controles" in file else "ODT") + " | " + name] = case["estado"]
    w = read(root, "wordlab/casos/resultados.json")
    e = read(root, "excelab/resultados.json")["casos"]
    for i in [1, 2]:
        key = "guardado" + str(i)
        prefix = " | vuelta " + str(i)
        for variant in ("mismo", "distinto"):
            row = w["xml"][key]["revision_" + variant + ".docx"]
            m["W01" + prefix + " | revisiones de X, autor " + variant] = row["X"]
        props = w["xml"][key]["controles.docx"]
        m["W04" + prefix + " | multiLine"] = [
            x[1].get("multiLine") for item in props for x in item["properties"] if x[0] == "text"
        ]
        m["W02" + prefix + " | identificadores en PDF"] = w["pdf"][key]["tabla.pdf"]["unique"]
        m["E04" + prefix + " | fórmula de columna"] = len(e["01-tabla"][i]["calculated"])
        m["E04" + prefix + " | total"] = e["01-tabla"][i]["cells"]["C6"]["v"]
        m["E05" + prefix + " | reglas que detienen la evaluación"] = [
            area
            for area, rules in e["02-reglas"][i]["cf"]
            for r in rules
            if r.get("stopIfTrue") in ("true", "1")
        ]
        m["E10" + prefix + " | casillas, parte featurePropertyBag"] = bool(
            e["04-controles"][i]["feature_bags"]
        )
        m["E11" + prefix + " | suma de matriz y LAMBDA"] = [
            e["03-funciones"][i]["cells"][k]["v"] for k in ("K1", "K2")
        ]
    return m


def assess(root):
    indicators = metrics(root)
    checks = {}

    def expect(name, actual, expected):
        checks[name] = {"passed": actual == expected, "actual": actual, "expected": expected}

    expect("Cobertura", len(indicators), 53)
    for folder, count in [("calculo", 6), ("cache", 8), ("variantes", 15)]:
        samples = read(root, folder + "/resultado.json")["samples"]
        expect(f"E01 {folder} muestras", len(samples), count)
        for name, sample in samples.items():
            size = int(name.split("-")[-1]) if folder == "calculo" else 100
            expect(f"E01 {folder} {name}", [sample["unexpected"], sample["checked"]], [0, size * 4])
    for name, value in indicators.items():
        if name.startswith("W03") and ("DOCX" in name or "continuar" in name):
            expect(name, value, "PASA")
    w = read(root, "wordlab/casos/resultados.json")
    e = read(root, "excelab/resultados.json")["casos"]
    expected = {col: [f"{col}{i:03d}" for i in range(20)] for col in "AB"}
    expected["end"] = True
    for slot in ("entrada", "guardado1", "guardado2"):
        for kind, suffix in (("xml", "docx"), ("pdf", "pdf")):
            data = w[kind][slot][f"tdf174340.{suffix}"]
            expect(f"W02 tdf174340 {slot} {kind}", {k: data[k] for k in expected}, expected)
    for i in (1, 2):
        key = f"guardado{i}"
        for variant in ("mismo", "distinto"):
            name = f"revision_{variant}.docx"
            expect(f"W01 {key} {variant}", w["xml"][key][name], w["xml"]["entrada"][name])
        for kind, name in [("xml", "tabla.docx"), ("pdf", "tabla.pdf")]:
            table = w[kind][key][name]
            expect(
                f"W02 {key} {kind}",
                [table[k] for k in ("unique", "total", "missing", "end")],
                [300, 300, [], True],
            )
        bookmark = w["xml"][key]["marcador.docx"]
        expect(f"Marcador {key}", [bookmark["bookmark"], bookmark["anchor"]], [["Referencia1"]] * 2)
        pages = w["pdf"][key]["marcador.pdf"]
        expect(f"Salto {key}", [pages["ORIGEN"], pages["DESTINO"]], [[1], [2]])
        for book, cells in [
            ("01-tabla", {"C2": "6", "C3": "99", "C4": "35", "C6": "140"}),
            ("03-funciones", {"C1": "60", "C2": "20", "C3": "6"}),
            ("04-controles", {"A3": "1", "B3": "0", "C3": "42", "B5": "00012345678901234567"}),
        ]:
            actual = e[book][i]["cells"]
            expect(f"{book} {key}", {k: actual[k]["v"] for k in cells}, cells)
    return {"indicators": indicators, "checks": checks}


def compare():
    """Compare two or more runs, including legacy results that have no summary.json."""
    import argparse
    from pathlib import Path

    parser = argparse.ArgumentParser(description=compare.__doc__)
    parser.add_argument("folders", type=Path, nargs="+")
    args = parser.parse_args()
    if len(args.folders) < 2:
        parser.error("Provide at least two result directories")
    runs = [metrics(folder) for folder in args.folders]
    names = list(runs[0])
    if len(names) != 53 or any(set(run) != set(names) for run in runs):
        raise SystemExit("Cannot compare runs with different or incomplete coverage")
    print("Indicador", *args.folders, sep="\t")
    changes = 0
    for name in names:
        values = [json.dumps(run[name], ensure_ascii=False) for run in runs]
        if len(set(values)) > 1:
            print(name, *values, sep="\t")
            changes += 1
    print(f"{changes} de {len(names)} indicadores distintos")


if __name__ == "__main__":
    compare()
