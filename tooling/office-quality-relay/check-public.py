import argparse
import json
import xml.etree.ElementTree as ET
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile


def xml(package, path):
    return ET.fromstring(package.read(path))


def text(element):
    return "".join(node.text or "" for node in element.findall(".//{*}t"))


def runs(value):
    if isinstance(value, str):
        return value
    return "".join(item if isinstance(item, str) else item["text"] for item in value)


def check_word(path, source, samples=False):
    with ZipFile(path) as package:
        body = xml(package, "word/document.xml").find("{*}body")
        expected = [source["title"], source["subtitle"]]
        for block in source["blocks"]:
            match block["kind"]:
                case "heading" | "paragraph":
                    expected.append(runs(block["text"]))
                case "list":
                    expected.extend(item if isinstance(item, str) else item["text"] for item in block["items"])
        if samples:
            expected[expected.index("Keep the receipt, on paper or as a photo")] = (
                "Keep the receipts required by the table, on paper or as photos"
            )
            expected[expected.index("Attach every receipt")] = "Attach the receipts required by the table"
        assert [text(p) for p in body.findall("{*}p") if text(p)] == expected
        styles = [next(iter(node.attrib.values())) for node in body.findall(".//{*}pStyle")]
        assert styles.count("Heading1") == 4 and styles.count("Heading2") == 1
        table = body.findall("{*}tbl")
        assert len(table) == 1
        assert [[text(cell) for cell in row.findall("{*}tc")] for row in table[0].findall("{*}tr")] == [
            source["blocks"][4]["columns"], *source["blocks"][4]["rows"]
        ]
        levels = body.findall(".//{*}numPr/{*}ilvl")
        assert [int(next(iter(node.attrib.values()))) for node in levels] == [0, 0, 1, 1, 0, 0, 0, 0, 0]
        assert "word/numbering.xml" in package.namelist()
        assert source["header"] in text(xml(package, "word/header1.xml"))
        assert source["footer"] in text(xml(package, "word/footer1.xml"))
    print("DOCX: policy text, native headings and table, nine list items across two numbering levels")


def check_cash(path, source, reference=False):
    inputs = source["inputs"]
    values = {key: Decimal(str(item["value"])) for key, item in inputs.items()}
    forecasts = []
    closing = values["openingCash"]
    for index in range(len(source["months"])):
        sales = values["januarySales"] * (1 + values["monthlyGrowth"]) ** index
        materials = -sales * values["materialsRate"]
        fixed = -values["fixedCosts"]
        net = sales + materials + fixed
        closing += net
        forecasts.append((sales, materials, fixed, net, closing))
    totals = [sum(month[row] for month in forecasts) for row in range(4)]
    with ZipFile(path) as package:
        strings = [text(si) for si in xml(package, "xl/sharedStrings.xml").findall("{*}si")]
        sheet = xml(package, "xl/worksheets/sheet1.xml")
        cells = {c.attrib["r"]: c for c in sheet.findall(".//{*}c")}

        def check_value(ref, expected, formula):
            cell = cells[ref]
            assert cell.get("t") != "e", ref
            assert ((cell.find("{*}f") is not None) == formula), ref
            assert abs(Decimal(cell.findtext("{*}v")) - expected) < Decimal("0.00000001"), ref

        def label(ref):
            cell = cells[ref]
            value = cell.findtext("{*}v")
            return strings[int(value)] if cell.get("t") == "s" else value

        assert label("A1") == source["title"]
        if reference:
            mapped = ("openingCash", "januarySales", "monthlyGrowth", "materialsRate", "fixedCosts")
            first_input_row, header_row, formula_count = 4, 10, 34
        else:
            mapped = ("openingCash", "monthlyGrowth", "fixedCosts", "materialsRate")
            first_input_row, header_row, formula_count = 3, 7, 33
        first_flow_row = header_row + 1
        closing_row = first_flow_row + 4
        for row, key in enumerate(mapped, first_input_row):
            expected_label = "January sales" if key == "januarySales" else inputs[key]["label"]
            assert label(f"A{row}") == expected_label
            check_value(f"B{row}", values[key], False)
        if reference:
            assert label("C4") == inputs["openingCash"]["note"]
        labels = [source["rows"][key] for key in ("materials", "fixedCosts", "netCashFlow", "closingCash")]
        for row, name in enumerate([inputs["januarySales"]["label"], *labels], first_flow_row):
            assert label(f"A{row}") == name
        for col, month, forecast in zip("BCDEFG", source["months"], forecasts, strict=True):
            assert label(f"{col}{header_row}") == month
            for row, value in enumerate(forecast, first_flow_row):
                check_value(f"{col}{row}", value, reference or (col, row) != ("B", first_flow_row))
        if not reference:
            for col in "BCDEFG":
                assert cells[f"{col}9"].findtext("{*}f") == f"-{col}8*$B$6", col
        for row, value in enumerate(totals, first_flow_row):
            check_value(f"H{row}", value, True)
        total_closing_cell = cells.get(f"H{closing_row}")
        assert total_closing_cell is None or (
            total_closing_cell.find("{*}f") is None and total_closing_cell.find("{*}v") is None
        )
        assert len(sheet.findall(".//{*}f")) == formula_count
        assert source["sheet"] == xml(package, "xl/workbook.xml").find(".//{*}sheet").get("name")
        chart_path = "xl/drawings/charts/chart1.xml" if reference else "xl/charts/chart1.xml"
        chart = xml(package, chart_path)
        assert source["chartTitle"] in text(chart.find(".//{*}title"))
        assert [f.text for f in chart.findall(".//{*}f")] == [
            f"'{source['sheet']}'!$B${header_row}:$G${header_row}",
            f"'{source['sheet']}'!$B${closing_row}:$G${closing_row}",
        ]
        assert [p.text for p in chart.findall(".//{*}cat//{*}pt/{*}v")] == source["months"]
        points = chart.findall(".//{*}val//{*}pt/{*}v")
        for point, forecast in zip(points, forecasts, strict=True):
            assert abs(Decimal(point.text) - forecast[-1]) < Decimal("0.00000001")
    print(f"XLSX: {formula_count} formula caches match independent Decimal calculation. June cash {closing:.2f}")


def check_deck(path, source, reference=False):
    cover, kpis, evidence, actions, close = source["slides"]
    chart = evidence["chart"]
    bikes, service = (series["values"] for series in chart["series"])
    revenue = sum(bikes) + sum(service)
    share = sum(service) * Decimal(100) / revenue
    assert [item["value"] for item in kpis["items"]] == [f"${revenue}k", f"{share:.2f}%", "4.8"]
    assert service[0] < service[1] < service[2] and service[2] > bikes[2]
    changes = [(Decimal(series[-1]) / series[0] - 1) * 100 for series in (service, bikes)]
    assert [item["value"] for item in evidence["stats"]] == [f"{change:+.0f}%" for change in changes]
    expected = [
        [cover["title"], cover["subtitle"]],
        [kpis["title"], *(item[key] for item in kpis["items"] for key in ("value", "label"))],
        [evidence["title"], evidence["takeaway"], chart["unit"],
         *(item[key] for item in evidence["stats"] for key in ("value", "caption"))],
        [actions["title"], *(value for card in actions["cards"] for value in [
            card["title"], card["body"], *(field["value"] for field in card["fields"])
        ])],
        [close["title"], close["subtitle"]],
    ]
    with ZipFile(path) as package:
        assert len(xml(package, "ppt/presentation.xml").find("{*}sldIdLst")) == 5
        for number, required in enumerate(expected, 1):
            slide = xml(package, f"ppt/slides/slide{number}.xml")
            native = [t.text for t in slide.findall(".//{*}t")]
            if number == 2:
                footer = [source["footer"]] if reference else []
                page_number = [] if reference else [str(number)]
                assert native == footer + required + page_number, (number, native)
            else:
                assert all(value in native for value in required), (number, native)
        assert xml(package, "ppt/slides/slide3.xml").find(".//{*}chart") is not None
        chart_path = "ppt/slides/charts/chart1.xml" if reference else "ppt/charts/chart1.xml"
        series = xml(package, chart_path).findall(".//{*}ser")
        assert len(series) == 2
        for actual, expected_series in zip(series, chart["series"], strict=True):
            actual_name = actual.findtext("{*}tx//{*}pt/{*}v") or actual.findtext("{*}tx/{*}v")
            assert actual_name == expected_series["name"]
            assert [pt.text for pt in actual.findall("{*}cat//{*}pt/{*}v")] == chart["categories"]
            assert [int(pt.text) for pt in actual.findall("{*}val//{*}pt/{*}v")] == expected_series["values"]
        assert any(p.startswith("ppt/embeddings/") and p.endswith(".xlsx") for p in package.namelist())
    print(f"PPTX: five editable slides with a native chart and embedded workbook. Service share {share:.2f}%")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--reference", action="store_true")
    mode.add_argument("--samples", action="store_true")
    args = parser.parse_args()
    data = json.loads(args.source.read_text())
    cash_file = "cash-flow.xlsx" if args.samples else "cash-plan.xlsx"
    deck_file = "q3-update.pptx" if args.samples else "harbor-bikes.pptx"
    check_word(args.output / "expense-policy.docx", data["expensePolicy"]["content"], samples=args.samples)
    check_cash(args.output / cash_file, data["cashPlan"]["content"], reference=args.reference)
    check_deck(args.output / deck_file, data["harborBikes"]["content"], reference=args.reference)
