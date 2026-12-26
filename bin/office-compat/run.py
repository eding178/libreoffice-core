# SPDX-License-Identifier: MPL-2.0

"""Generate synthetic Office documents and check two save cycles with an explicit build."""

import argparse
import json
import locale
import os
import platform
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

from groups import calculate
from report import assess

SRC = Path(__file__).resolve().parent


def generate(binary, out):
    if not shutil.which(binary) or not shutil.which("pdftotext"):
        raise SystemExit("Required: --soffice executable and pdftotext on PATH")
    out.mkdir(parents=True, exist_ok=False)
    version = subprocess.check_output([binary, "--version"], text=True, timeout=60).strip()
    fonts = []
    if shutil.which("fc-list"):
        fonts = sorted(
            set(subprocess.check_output(["fc-list", ":", "family"], text=True).splitlines())
        )
    build = Path(binary).parent / ("version.ini" if os.name == "nt" else "versionrc")
    env = {
        "version": version,
        "commit": os.getenv("GITHUB_SHA"),
        "platform": platform.platform(),
        "locale": locale.setlocale(locale.LC_CTYPE),
        "fonts": fonts,
        "cpus": os.cpu_count(),
        "build": [s for s in build.read_text().splitlines() if s.startswith("buildid=")]
        if build.is_file()
        else [],
    }
    (out / "environment.json").write_text(json.dumps(env, indent=2), encoding="utf-8")
    print(version, flush=True)
    calculate(out, binary, version)

    def run(script, *args):
        subprocess.run(
            [sys.executable, str(SRC / script), *map(str, args)],
            env=dict(os.environ, SOFFICE=binary),
            check=True,
            timeout=1200,
        )

    run("calc.py", out / "excelab")
    run("writer.py", "--out", out / "wordlab/casos", "--soffice", binary)
    run("lists.py", "--out", out / "listlab/results", "--soffice", binary)
    run(
        "lists.py",
        "--input-docx",
        "--out",
        out / "listlab/controles-docx/results",
        "--soffice",
        binary,
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--soffice", help="Path to the build to exercise")
    source.add_argument(
        "--check-results",
        action="store_true",
        help="Reassess an existing run without starting LibreOffice",
    )
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    out = args.out.resolve()
    if args.soffice:
        generate(os.path.abspath(shutil.which(args.soffice) or args.soffice), out)
    result = assess(out)
    (out / "summary.json").write_text(
        json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    checks = result["checks"]
    failed = sum(not c["passed"] for c in checks.values())
    suite = ET.Element("testsuite", name="Office", tests=str(len(checks)), failures=str(failed))
    for name, check in checks.items():
        case = ET.SubElement(suite, "testcase", name=name, classname="Office")
        if not check["passed"]:
            detail = json.dumps(check, ensure_ascii=False)
            ET.SubElement(case, "failure", message=name).text = detail
            print(f"FAIL {name} {detail}")
    ET.ElementTree(suite).write(out / "junit.xml", encoding="utf-8", xml_declaration=True)
    print(f"{len(result['indicators'])} indicators, {len(checks)} checks, {failed} failures")
    return int(bool(failed))


if __name__ == "__main__":
    sys.exit(main())
