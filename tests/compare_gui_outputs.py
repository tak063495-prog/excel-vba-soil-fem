"""Compare the saved Excel inputs and paired run_groundwater_fixture outputs."""
import argparse
import json
from pathlib import Path
import re
import xml.etree.ElementTree as ET
from zipfile import ZipFile

UI = {"ホーム", "モデル", "材料・接合", "境界・水条件", "施工工程", "解析・保存", "結果"}
TABLES = ("ステージ結果", "結果節点", "結果塑性", "結果増分", "結果要素",
          "時間履歴", "水圧確認", "水圧結果", "接合結果")


def tables(book):
    """Resolve shared strings instead of comparing Excel's internal indices."""
    with ZipFile(book) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        strings = ["".join(s.itertext()) for s in ET.fromstring(z.read("xl/sharedStrings.xml"))]
        paths = {x.attrib["Id"]: x.attrib["Target"]
                 for x in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        for sheet in wb.find("{*}sheets"):
            name = sheet.attrib["name"]
            if name in UI:
                continue
            rel = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            cells = {}
            with z.open("xl/" + paths[rel]) as source:
                for _, cell in ET.iterparse(source):
                    if not cell.tag.endswith("}c"):
                        continue
                    value = cell.findtext("{*}v")
                    formula = cell.find("{*}f")
                    kind = cell.get("t", "n")
                    if formula is not None:
                        cells[cell.get("r")] = ("formula", formula.text, sorted(formula.items()))
                    elif kind == "inlineStr":
                        cells[cell.get("r")] = "".join(cell.find("{*}is").itertext())
                    elif value is not None:
                        if kind == "s":
                            value = strings[int(value)]
                        elif kind == "n":
                            value = float(value)
                        else:
                            value = (kind, value)
                        cells[cell.get("r")] = value
                    cell.clear()
            yield name, cells


def compare_books(old, new):
    count = total = 0
    for (a, x), (b, y) in zip(tables(old), tables(new), strict=True):
        assert a == b, (a, b)
        assert x == y, (a, [k for k in set(x) | set(y) if x.get(k) != y.get(k)][:10])
        total += len(x)
        count += 1
    assert count and total
    print("Matched", count, "sheets,", total, "values/formulas")


def read(path):
    return path.read_text(encoding="utf-8-sig")


def table(path):
    text = re.sub(r"time_\d+_\d+", "time", read(path))
    return json.loads(re.sub(r'("水理計算秒",\s*)[0-9.]+', r'\g<1>0', text))


def compare_runs(old, new):
    a, b = [json.loads(read(p / "result.json")) for p in (old, new)]
    for data in (a, b):
        assert data["status"].startswith("PASS"), data["status"]
        data.pop("book_sha256")
        data.pop("seconds")
    assert a == b, [key for key in a.keys() | b.keys() if a.get(key) != b.get(key)]
    assert json.loads(read(new / "front_inputs.json"))["status"] == "PASS"
    # Static SRM runs do not emit the transient time-history sheet.
    names = [name for name in TABLES if name != "時間履歴" or (old / "時間履歴.json").exists()]
    assert (old / "時間履歴.json").exists() == (new / "時間履歴.json").exists()
    for name in names:
        filename = name + ".json"
        assert table(old / filename) == table(new / filename), filename
    print("Matched", a["case"], a["fos"], len(names), "tables")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--books", nargs=2, type=Path)
    parser.add_argument("--runs", nargs=2, type=Path, action="append")
    args = parser.parse_args()
    if not args.books and not args.runs:
        parser.error("Specify --books OLD NEW and/or --runs OLD_DIR NEW_DIR")
    if args.books:
        compare_books(*args.books)
    for pair in args.runs or []:
        compare_runs(*pair)
