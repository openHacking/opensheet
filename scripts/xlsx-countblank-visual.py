"""Verify rendered COUNTBLANK rules in Calc after building the OpenSheet packages."""

import argparse
from hashlib import sha256
import json
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory

import fitz
import openpyxl
from openpyxl.styles import Alignment
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
FIXTURE = ROOT / "benchmarks/xlsx-countblank-rules.openpyxl.xlsx"
LABELS = {
    "D2": "Line 1",
    "D3": "Line 2",
    "D4": "Line 3",
    "G2": "Batch 1",
    "G3": "Batch 2",
    "H1": "Wide",
    "H2": "Scalar",
}
EXPECTED = {
    "source": {"D2", "G2", "G3", "H1"},
    "exported": {"D2", "G2", "G3"},
    "calc-saved": {"D2", "G2", "G3"},
    "edited": {"D3"},
}
SUPPORTED_RULES = [
    ("D2:D4", "COUNTBLANK($A2:$C2)>0"),
    ("G2:G3", "COUNTBLANK($A$8:$B$8)=1"),
]


def run(*command, stdin=None):
    result = subprocess.run(
        command, input=stdin, cwd=ROOT, check=True, capture_output=True, text=True, timeout=120
    )
    return result.stdout.strip()


def prepare(source, edited_input):
    with FIXTURE.open("rb") as stream:
        workbook = openpyxl.load_workbook(stream)
    sheet = workbook.active
    for cell, label in LABELS.items():
        sheet[cell] = label
        sheet[cell].alignment = Alignment(horizontal="center")
    for column in ("D", "G", "H"):
        sheet.column_dimensions[column].width = 12
    for column in ("E", "F"):
        sheet.column_dimensions[column].width = 3
    workbook.save(source)
    sheet["B2"] = "complete"
    sheet["B3"] = None
    sheet["A8"] = "complete"
    workbook.save(edited_input)
    workbook.close()


def opensheet_export(source, output):
    run(
        "node", "--input-type=module", "-", str(source), str(output),
        stdin="""
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { fromSheetJSWithRules, writeXlsx } from './packages/adapter-sheetjs/dist/index.js';
const [input, output] = process.argv.slice(2);
const book = XLSX.read(readFileSync(input), { bookFiles: true, sheetStubs: true, cellFormula: true });
const { file, report } = fromSheetJSWithRules(book);
assert.equal(report.issues.find(({ code }) => code === 'XLSX_FORMULA_CONDITIONAL_IMPORTED')?.count, 2);
assert.equal(report.issues.find(({ code }) => code === 'CONDITIONAL_FORMATTING_UNSUPPORTED')?.count, 2);
writeFileSync(output, writeXlsx(file, XLSX).bytes, { flag: 'wx' });
""",
    )


def convert(soffice, source, directory, output_format):
    directory.mkdir(exist_ok=True)
    run(
        soffice, f"-env:UserInstallation={(directory / 'profile').as_uri()}",
        "--headless", "--convert-to", output_format, "--outdir", str(directory), str(source),
    )
    output = directory / f"{source.stem}.{output_format.split(':')[0]}"
    if not output.is_file():
        raise RuntimeError(f"Calc did not write {output}")
    return output


def verify_workbook(path, variant):
    workbook = openpyxl.load_workbook(path)
    try:
        sheet = workbook.active
        assert all(sheet[address].value == label and not sheet[address].font.b
                   for address, label in LABELS.items()), (variant, "labels or direct styles")
        rules = []
        for area in sheet.conditional_formatting:
            for rule in sheet.conditional_formatting[area]:
                assert rule.dxf and rule.dxf.font and rule.dxf.font.b, (variant, area.sqref)
                rules.append((str(area.sqref), rule.formula[0].removeprefix("(").removesuffix(")")))
        expected = SUPPORTED_RULES + (
            [("H1", "COUNTBLANK(A1:A257)>0"), ("H2", "COUNTBLANK(0)>0")]
            if variant == "source" else []
        )
        assert rules == expected, (variant, rules)
        values = [sheet[key].value for key in ("B2", "B3", "A8")]
        assert type(sheet["C2"].value) is int and sheet["C2"].value == 0, variant
        assert sheet["B4"].value == " " and sheet["C4"].value in ("#DIV/0!", "=#DIV/0!"), variant
        if variant == "edited":
            assert values == ["complete", None, "complete"], values
        else:
            assert values[0] == '=""' and values[2] is None, values
            assert values[1] is False or values[1] == "=FALSE()", values
        return {"rules": rules, "inputs": values}
    finally:
        workbook.close()


def inspect_print(path, variant):
    with fitz.open(path) as pdf:
        assert len(pdf) == 1, (variant, len(pdf))
        page = pdf[0]
        spans = [
            span for block in page.get_text("dict")["blocks"]
            for line in block.get("lines", []) for span in line["spans"]
        ]
        observed = {}
        for address, label in LABELS.items():
            hits = page.search_for(label)
            assert len(hits) == 1, (variant, address, page.get_text())
            matching = [
                span for block in page.get_text("dict", clip=hits[0] + (-0.2, -0.2, 0.2, 0.2))["blocks"]
                for line in block.get("lines", []) for span in line["spans"]
                if span["text"].strip() == label
            ]
            assert len(matching) == 1, (variant, address, matching, page.get_text())
            span = matching[0]
            bold = bool(span["flags"] & fitz.TEXT_FONT_BOLD)
            assert bold == (address in EXPECTED[variant]), (variant, address, span)
            observed[address] = {"text": label, "font": span["font"], "bold": bold}
        crop = fitz.Rect()
        for span in spans:
            crop |= fitz.Rect(span["bbox"])
        crop += (-12, -12, 12, 12)
        image = page.get_pixmap(matrix=fitz.Matrix(2, 2), clip=crop, alpha=False)
        return observed, Image.frombytes("RGB", (image.width, image.height), image.samples)


def contact_sheet(previews, output):
    titles = ["Independent source", "OpenSheet export", "Calc-saved export", "After editing inputs"]
    width = max(image.width for image in previews) + 32
    height = max(image.height for image in previews) + 62
    combined = Image.new("RGB", (width * 2, height * 2), "#e8ecf0")
    draw = ImageDraw.Draw(combined)
    font = ImageFont.load_default(size=22)
    for i, (title, preview) in enumerate(zip(titles, previews, strict=True)):
        x, y = i % 2 * width + 8, i // 2 * height + 8
        draw.rectangle((x, y, x + width - 16, y + height - 16), fill="white")
        draw.text((x + 12, y + 8), title, fill="#182530", font=font)
        combined.paste(preview, (x + 8, y + 36))
    combined.save(output, optimize=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--soffice", default="soffice")
    args = parser.parse_args()
    if args.output.exists():
        parser.error("choose a new output directory")
    with TemporaryDirectory(prefix="opensheet-countblank-visual-") as directory:
        scratch = Path(directory).resolve()
        source, edited_input = scratch / "source.xlsx", scratch / "edited-input.xlsx"
        before, edited = scratch / "exported.xlsx", scratch / "edited.xlsx"
        prepare(source, edited_input)
        opensheet_export(source, before)
        opensheet_export(edited_input, edited)
        saved = convert(args.soffice, before, scratch / "calc-saved", "xlsx:Calc MS Excel 2007 XML")
        report = {
            "reader": run(args.soffice, "--version"),
            "openpyxl": openpyxl.__version__,
            "pymupdf": fitz.__version__,
            "sourceCommit": run("git", "rev-parse", "HEAD"),
            "fixtureSha256": sha256(FIXTURE.read_bytes()).hexdigest(),
            "observations": {},
        }
        image_format = 'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}'
        previews = []
        for variant, workbook in zip(EXPECTED, (source, before, saved, edited), strict=True):
            independent = verify_workbook(workbook, variant)
            rendered = convert(args.soffice, workbook, scratch / f"print-{variant}", image_format)
            styles, preview = inspect_print(rendered, variant)
            report["observations"][variant] = {
                "file": f"{variant}.xlsx",
                "sha256": sha256(workbook.read_bytes()).hexdigest(),
                **independent,
                "print": styles,
            }
            previews.append(preview)
        args.output.mkdir()
        for variant, workbook in zip(EXPECTED, (source, before, saved, edited), strict=True):
            (args.output / f"{variant}.xlsx").write_bytes(workbook.read_bytes())
        contact_sheet(previews, args.output / "print.png")
        (args.output / "report.json").write_text(json.dumps(report, indent=2) + "\n")
        print(args.output.resolve())


if __name__ == "__main__":
    main()
