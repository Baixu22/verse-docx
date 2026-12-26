"""Compare selected repository fixtures in desktop Word and LibreOffice on Windows."""

import argparse
import hashlib
import json
import shutil
import subprocess
import tempfile
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

import pymupdf
import win32com.client


FIXTURES = Path(__file__).resolve().parents[2] / "apps/docs/public/fixtures/word-compatibility"
SAMPLES = (
    "3-08-style-inheritance",
    "4-13-document-grid",
    "6-05-repeated-header-rows",
    "6-06-multiple-header-rows",
    "7-08-per-section-page-setup",
    "8-07-page-number-formats",
    "9-04-cross-references",
    "9-05-table-of-contents",
)
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def fingerprint(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def xml_facts(path):
    with ZipFile(path) as package:
        root = ElementTree.fromstring(package.read("word/document.xml"))
    facts = {}
    for tag in ("docGrid", "pgNumType"):
        facts[tag] = [
            {key.removeprefix(W): value for key, value in node.items()}
            for node in root.iter(W + tag)
        ]
    table = root.find(f"{W}body/{W}tbl")
    if table is not None:
        facts["markedRows"] = [
            i for i, row in enumerate(table.findall(W + "tr"), start=1)
            if (flag := row.find(f"{W}trPr/{W}tblHeader")) is not None
            and flag.get(W + "val", "1") not in ("0", "false", "off")
        ]
    return facts


def pdf_pages(path):
    pages = []
    with pymupdf.open(path) as pdf:
        for page in pdf:
            words = page.get_text("words")
            data = {"sizePt": [round(page.rect.width, 1), round(page.rect.height, 1)]}
            if path.name.startswith("6-"):
                data["headerPt"] = [
                    [word, round(x, 1), round(y, 1)] for x, y, _, _, word, *_ in words
                    if word in {"Row", "Description", "Amount", "Quarterly"} and y < 200
                ]
                data["amounts"] = [w[4] for w in words if w[4].startswith("$")]
            if path.name.startswith("3-08"):
                data["fontsPt"] = sorted({
                    (span["font"], round(span["size"], 1))
                    for block in page.get_text("dict")["blocks"]
                    for line in block.get("lines", []) for span in line["spans"]
                })
            if path.name.startswith("8-07"):
                data["footer"] = [w[4] for w in words if w[1] > page.rect.height - 70]
            if path.name.startswith("9-"):
                data["lines"] = page.get_text().strip().splitlines()
            pages.append(data)
    return pages


def word_facts(word, path):
    doc = word.Documents.Open(
        str(path), ReadOnly=True, AddToRecentFiles=False, Visible=False, ConfirmConversions=False
    )
    try:
        doc.Repaginate()
        data = {"pageCount": doc.ComputeStatistics(2)}  # wdStatisticPages
        if path.name.startswith("6-"):
            rows = doc.Tables(1).Rows
            data["headingRows"] = [i for i in range(1, rows.Count + 1) if rows(i).HeadingFormat == -1]
            data["rowEndPages"] = [rows(i).Range.Information(3) for i in range(1, rows.Count + 1)]
        if path.name.startswith("9-04"):
            target = doc.Bookmarks.Item("_Ref100000002").Range
            data["bookmarkPhysicalPage"] = target.Information(3)  # wdActiveEndPageNumber
            data["bookmarkPrintedPageNumber"] = target.Information(1)
            data["pageRef"] = [field.Result.Text for field in doc.Fields if field.Type == 37]
        pdf = path.with_suffix(".pdf")
        doc.ExportAsFixedFormat(str(pdf), 17, False)  # wdExportFormatPDF
        data["pages"] = pdf_pages(pdf)
        return data
    finally:
        doc.Close(0)


def compare(temp, office):
    paths = [temp / f"{name}.docx" for name in SAMPLES]
    results = {}
    for path in paths:
        shutil.copyfile(FIXTURES / path.name, path)
        results[path.name] = {"sha256": fingerprint(path), "xml": xml_facts(path)}
    out = temp / "lo"
    out.mkdir()
    profile = "-env:UserInstallation=" + (temp / "profile").as_uri()
    version = subprocess.check_output([office, profile, "--version"], text=True, timeout=30).strip()
    subprocess.run(
        [office, profile, "--headless", "--convert-to", "pdf", "--outdir", out, *paths],
        timeout=120, check=True,
    )
    for path in paths:
        results[path.name]["libreOffice"] = pdf_pages(out / path.with_suffix(".pdf").name)
    word = win32com.client.DispatchEx("Word.Application")
    try:
        word.Visible = False
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3
        word_version = f"{word.Version} build {word.Build}"
        for path in paths:
            results[path.name]["word"] = word_facts(word, path)
            if fingerprint(FIXTURES / path.name) != results[path.name]["sha256"]:
                raise RuntimeError(f"Fixture changed during inspection: {path.name}")
    finally:
        word.Quit(0)
    return {"word": word_version, "libreOffice": version, "samples": results}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("report", type=Path)
    parser.add_argument("--office", default="C:/Program Files/LibreOffice/program/soffice.com")
    args = parser.parse_args()
    if args.report.exists() or args.report.suffix.lower() != ".json":
        parser.error("Specify a new .json report path")
    with tempfile.TemporaryDirectory() as directory:
        report = compare(Path(directory).resolve(), args.office)
    with args.report.open("x", encoding="utf-8") as stream:
        json.dump(report, stream, ensure_ascii=False, indent=2)
