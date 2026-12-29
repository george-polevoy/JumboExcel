"""Open JumboExcel outputs in independent readers and check actual worksheet values."""
import datetime
import gzip
import json
import math
import subprocess
import sys
import tempfile
import time
import warnings
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import openpyxl
import uno
from openpyxl.utils.datetime import to_excel


def expected(path):
    """Decode the writer's dense XML directly, without using a second spreadsheet engine."""
    with ZipFile(path) as book:
        names = [s.get("name") for s in ET.fromstring(book.read("xl/workbook.xml")).findall(".//{*}sheet")]
        strings = []
        if "xl/sharedStrings.xml" in book.namelist():
            strings = ["".join(s.itertext()) for s in ET.fromstring(book.read("xl/sharedStrings.xml"))]
        sheets = {}
        for number, name in enumerate(names, 1):
            root = ET.fromstring(book.read(f"xl/worksheets/sheet{number}.xml"))
            cells = sheets[name] = {}
            for r, row in enumerate(root.findall(".//{*}row")):
                for c, cell in enumerate(row.findall("{*}c")):
                    kind = cell.get("t")
                    value = "".join(cell.itertext())
                    if value:
                        if kind == "s":
                            value = strings[int(value)]
                        elif kind not in ("inlineStr", "str"):
                            value = float(value)
                        if value != "":
                            cells[r, c] = value
        return sheets


def read_openpyxl(path):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        book = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            sheets = {}
            for sheet in book:
                sheet.reset_dimensions()
                cells = sheets[sheet.title] = {}
                for r, row in enumerate(sheet.values):
                    for c, value in enumerate(row):
                        if isinstance(value, (datetime.datetime, datetime.time, datetime.timedelta)):
                            value = to_excel(value)
                        if value not in ("", None):
                            cells[r, c] = value
            return sheets
        finally:
            book.close()


def read_gnumeric(path):
    with tempfile.TemporaryDirectory() as directory:
        result = Path(directory) / "out.gnumeric"
        subprocess.run(["ssconvert", "-T", "Gnumeric_XmlIO:sax", str(path), str(result)],
                       check=True, stderr=subprocess.PIPE, timeout=20)
        with gzip.open(result) as data:
            root = ET.parse(data)
        sheets = {}
        for sheet in root.findall(".//{*}Sheet"):
            cells = sheets[sheet.findtext("{*}Name")] = {}
            for cell in sheet.findall("{*}Cells/{*}Cell"):
                value = cell.text
                if value:
                    if cell.get("ValueType") == "20":
                        value = value == "TRUE"
                    elif cell.get("ValueType") == "40":
                        value = float(value)
                    cells[int(cell.get("Row")), int(cell.get("Col"))] = value
        return sheets


def option(key, value):
    prop = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    prop.Name, prop.Value = key, value
    return prop


def desktop():
    """Start a private Calc instance. The caller runs this inside a network-isolated container."""
    endpoint = "socket,host=127.0.0.1,port=20791;urp;"
    process = subprocess.Popen(["soffice", "-env:UserInstallation=file:///tmp/office-profile",
                                "--headless", "--norestore", "--nofirststartwizard", "--accept=" + endpoint])
    ctx = uno.getComponentContext()
    resolver = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx)
    for _ in range(450):
        if process.poll() is not None:
            raise RuntimeError("Calc exited during startup")
        try:
            remote = resolver.resolve("uno:" + endpoint + "StarOffice.ComponentContext")
            return remote.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", remote)
        except Exception:
            time.sleep(0.1)
    process.terminate()
    raise RuntimeError("Calc did not start within 45 seconds")


def read_calc(app, path, reference):
    options = (option("Hidden", True), option("ReadOnly", True),
               option("MacroExecutionMode", 0), option("UpdateDocMode", 0))
    document = app.loadComponentFromURL(path.as_uri(), "_blank", 0, options)
    if not document:
        raise ValueError("Calc rejected the workbook")
    try:
        sheets = {}
        for name in document.Sheets.ElementNames:
            sheet = document.Sheets.getByName(name)
            coords = reference.get(name, {})
            cells = sheets[name] = {}
            end_row = max((r for r, c in coords), default=0)
            end_col = max((c for r, c in coords), default=0)
            if (end_row + 1) * (end_col + 1) > 1000000:
                raise ValueError("Fixture exceeds the Calc comparison limit")
            grid = sheet.getCellRangeByPosition(0, 0, end_col, end_row).getDataArray()
            for r, row in enumerate(grid):
                for c, value in enumerate(row):
                    if value not in ("", None):
                        cells[r, c] = value
        return sheets
    finally:
        document.close(True)


def compare(reference, actual):
    if list(reference) != list(actual):
        return "sheet names or order differ"
    for name, cells in reference.items():
        found = actual[name]
        for key in cells.keys() | found.keys():
            a, b = cells.get(key), found.get(key)
            if a == b:
                continue
            if isinstance(a, float) and isinstance(b, (int, float)) and math.isclose(a, b, rel_tol=1e-14, abs_tol=1e-11):
                continue
            return f"{name} R{key[0]+1}C{key[1]+1}: {str(a)[:60]!r} vs {str(b)[:60]!r}"
    return None


def main():
    root, engine = sys.argv[1:3]
    paths = sorted(Path(root).resolve().glob("*.xlsx"))
    if not paths:
        raise ValueError("No XLSX files to check")
    app = None
    if engine == "libreoffice":
        app = desktop()
    failures = 0
    try:
        for path in paths:
            result = dict(file=path.name, engine=engine, opened=False)
            try:
                reference = expected(path)
                actual = read_calc(app, path, reference) if app else {
                    "openpyxl": read_openpyxl, "gnumeric": read_gnumeric}[engine](path)
                result.update(opened=True, error=compare(reference, actual))
                if engine == "openpyxl" and len(sys.argv) == 4 and path.name != "control.xlsx":
                    source = read_openpyxl(Path(sys.argv[3]) / path.name)
                    result["error"] = result["error"] or compare(source, actual)
                if path.name == "control.xlsx":
                    values = {"Values": {(0, 0): "JumboExcel", (0, 1): "Inline", (0, 2): 1.0,
                                         (1, 0): "JumboExcel", (1, 1): 123.5, (1, 2): 42.0},
                              "Merged": {(0, 0): "Merged text"}}
                    result["error"] = compare(values, actual)
            except Exception as error:
                result["error"] = str(error)[:300] or type(error).__name__
            print(json.dumps(result), flush=True)
            if result["error"] is not None:
                failures += 1
    finally:
        if app:
            app.terminate()
    print(f"{engine}: {len(paths) - failures}/{len(paths)} workbooks passed", file=sys.stderr)
    return int(failures != 0)


if __name__ == "__main__":
    sys.exit(main())
