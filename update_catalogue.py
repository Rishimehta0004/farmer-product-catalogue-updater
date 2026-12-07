#!/usr/bin/env python3
"""Update catalogue prices and stock from a farmer extract, with cautious matching."""

from __future__ import annotations

import argparse
import csv
from copy import copy
import io
import re
import sys
import unicodedata
import warnings
import zipfile
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path, PurePosixPath
from typing import Any
import xml.etree.ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz

HEADER_ALIASES = {
    "product_name": {"productname", "parentproductname", "product", "name", "itemname"},
    "child_name": {"childproductname", "variant", "variantname", "packname"},
    "sale_price": {"saleprice", "price", "sellingprice"},
    "mrp": {"mrp", "mrpprice", "maximumretailprice"},
    "stock": {"stock", "stockquantity", "quantityinstock"},
    "delivered": {"deliveredqnty", "deliveredquantity", "deliveredqty"},
    "unit": {"unit", "uom", "unitofmeasure"},
    "pack_size": {"packsize", "size", "packquantity"},
    "category": {"productcategory", "category"},
    "product_id": {"productid", "itemcode", "sku", "productcode"},
    "catalogue_quantity": {"quantity", "packquantity", "size"},
}
STOP_TOKENS = {"a", "an", "the", "of", "and", "with", "natural", "organic", "fresh"}
UNIT_ALIASES = {
    "kg": ("mass", Decimal("1000")), "kgs": ("mass", Decimal("1000")),
    "kilogram": ("mass", Decimal("1000")), "kilograms": ("mass", Decimal("1000")),
    "g": ("mass", Decimal("1")), "gm": ("mass", Decimal("1")),
    "gms": ("mass", Decimal("1")), "gram": ("mass", Decimal("1")), "grams": ("mass", Decimal("1")),
    "mg": ("mass", Decimal("0.001")),
    "l": ("volume", Decimal("1000")), "ltr": ("volume", Decimal("1000")),
    "liter": ("volume", Decimal("1000")), "litre": ("volume", Decimal("1000")),
    "ml": ("volume", Decimal("1")), "milliliter": ("volume", Decimal("1")), "millilitre": ("volume", Decimal("1")),
    "piece": ("piece", Decimal("1")), "pieces": ("piece", Decimal("1")), "pc": ("piece", Decimal("1")), "pcs": ("piece", Decimal("1")),
    "bundle": ("bundle", Decimal("1")), "bunch": ("bundle", Decimal("1")),
    "pack": ("pack", Decimal("1")), "packs": ("pack", Decimal("1")),
}


def canonical_header(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").casefold())


def find_header(sheet: Any, required: tuple[str, ...]) -> tuple[int, dict[str, int]] | None:
    aliases = {key: {canonical_header(item) for item in values} for key, values in HEADER_ALIASES.items()}
    for row_number, row in enumerate(sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 30), values_only=True), 1):
        mapped: dict[str, int] = {}
        for column, value in enumerate(row, 1):
            header = canonical_header(value)
            for key, choices in aliases.items():
                if header in choices:
                    mapped[key] = column
        if all(key in mapped for key in required):
            return row_number, mapped
    return None


def find_sheet(workbook: Any, required: tuple[str, ...], preferred: str) -> tuple[Any, int, dict[str, int]]:
    sheets = sorted(workbook.worksheets, key=lambda s: s.title.casefold() != preferred.casefold())
    for sheet in sheets:
        found = find_header(sheet, required)
        if found:
            header_row, columns = found
            return sheet, header_row, columns
    raise ValueError(f"Could not find a sheet with required columns: {', '.join(required)}")


def read_workbook(path: Path) -> Any:
    if not zipfile.is_zipfile(path):
        raise ValueError(f"{path.name} is not an OOXML Excel workbook. Convert legacy binary .xls files to .xlsx first.")
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Unknown extension is not supported")
        return load_workbook(io.BytesIO(path.read_bytes()), data_only=True)


def tokens(value: Any) -> list[str]:
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    # Farmer titles often include pack details (e.g. ", 1 pc"); exclude those from name matching.
    text = re.sub(r"\b\d+(?:[.,]\d+)?\s*(?:kg|kgs|g|gm|gms|ml|ltr|l|pc|pcs|piece|pieces)\b", " ", text)
    parts = re.findall(r"[^\W_]+", text, flags=re.UNICODE)
    return [part for part in parts if part not in STOP_TOKENS and not part.isdigit()]


def name_score(left: Any, right: Any) -> float:
    a, b = tokens(left), tokens(right)
    if not a or not b:
        return 0.0
    left_text, right_text = " ".join(a), " ".join(b)
    return float(max(fuzz.token_set_ratio(left_text, right_text), fuzz.token_sort_ratio(left_text, right_text), fuzz.ratio(left_text, right_text)))


def as_decimal(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    try:
        result = Decimal(str(value).replace(",", "").strip())
        return result if result.is_finite() else None
    except (InvalidOperation, ValueError, AttributeError):
        return None


def decimal_text(value: Decimal) -> str:
    return format(value.normalize(), "f") if value else "0"


def unit_measure(value: Any, unit: Any) -> tuple[str, Decimal] | None:
    number = as_decimal(value)
    unit_key = canonical_header(unit)
    # Preserve the common abbreviations that canonical_header removes only punctuation from.
    unit_key = str(unit or "").strip().casefold().replace(" ", "")
    if number is None:
        return None
    definition = UNIT_ALIASES.get(unit_key)
    if definition is None:
        return None
    dimension, multiplier = definition
    return dimension, number * multiplier


def parse_child_measure(value: Any) -> tuple[str, Decimal] | None:
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    matches = list(re.finditer(r"(\d+(?:[.,]\d+)?)(?:\s*[-–]\s*(\d+(?:[.,]\d+)?))?\s*(kilograms?|kgs?|kg|grams?|gms?|gm|g|millilit(?:er|re)s?|ml|lit(?:er|re)s?|ltr|l)\b", text))
    if not matches:
        return None
    found: list[tuple[str, Decimal]] = []
    for match in matches:
        first = Decimal(match.group(1).replace(",", "."))
        number = (first + Decimal(match.group(2).replace(",", "."))) / 2 if match.group(2) else first
        measure = unit_measure(number, match.group(3))
        if measure:
            found.append(measure)
    if not found or any(item[0] != found[0][0] for item in found):
        return None
    return found[0][0], sum((item[1] for item in found), Decimal(0)) / len(found)


def catalogue_measure(row: tuple[Any, ...], columns: dict[str, int]) -> tuple[str, Decimal] | None:
    quantity_column = columns.get("catalogue_quantity")
    unit_column = columns.get("unit")
    measure = unit_measure(row[quantity_column - 1], row[unit_column - 1]) if quantity_column and unit_column else None
    child_column = columns.get("child_name")
    child_measure = parse_child_measure(row[child_column - 1]) if child_column else None
    return child_measure or measure


def select_variant(rows: list[tuple[int, tuple[Any, ...]]], source_size: Any, source_unit: Any, columns: dict[str, int]) -> tuple[tuple[int, tuple[Any, ...]] | None, str | None]:
    if len(rows) == 1:
        return rows[0], None
    supplied = unit_measure(source_size, source_unit)
    if supplied is None:
        return None, "Multiple catalogue variants exist and the farmer pack size/unit is missing or unrecognized."
    choices: list[tuple[Decimal, int, tuple[Any, ...]]] = []
    for row_number, row in rows:
        available = catalogue_measure(row, columns)
        if available and available[0] == supplied[0] and supplied[1] > 0:
            difference = abs(available[1] - supplied[1]) / supplied[1]
            choices.append((difference, row_number, row))
    choices.sort(key=lambda item: (item[0], item[1]))
    if not choices:
        return None, "Multiple catalogue variants exist, but their sizes cannot be compared to the farmer pack size."
    if choices[0][0] > Decimal("0.20"):
        return None, "No catalogue variant is within 20% of the farmer pack size."
    if len(choices) > 1 and choices[1][0] - choices[0][0] < Decimal("0.05"):
        return None, "Two or more catalogue variants are similarly close to the farmer pack size."
    return next((entry for entry in rows if entry[0] == choices[0][1]), None), None


def load_overrides(path: Path | None, source_sheet: Any, catalogue_sheet: Any) -> dict[int, int]:
    if path is None:
        return {}
    with path.open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        if not reader.fieldnames or "farmer_row" not in {canonical_header(v) for v in reader.fieldnames} or "product_row" not in {canonical_header(v) for v in reader.fieldnames}:
            raise ValueError("Overrides CSV must have farmer_row and product_row columns (Excel row numbers).")
        key_map = {canonical_header(name): name for name in reader.fieldnames}
        overrides: dict[int, int] = {}
        for line_number, record in enumerate(reader, 2):
            source_row = int(record[key_map["farmerrow"]])
            product_row = int(record[key_map["productrow"]])
            if not (1 <= source_row <= source_sheet.max_row) or not (1 <= product_row <= catalogue_sheet.max_row):
                raise ValueError(f"Override row {line_number} points outside a worksheet.")
            if source_row in overrides:
                raise ValueError(f"Duplicate override for farmer row {source_row}.")
            overrides[source_row] = product_row
    return overrides


def get_sheet_xml_path(archive: zipfile.ZipFile, sheet_name: str) -> str:
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    package_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
    rels_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    relationships = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root.findall(f"{{{package_rel_ns}}}Relationship")}
    for sheet in workbook_root.findall(f"{{{main_ns}}}sheets/{{{main_ns}}}sheet"):
        if sheet.attrib.get("name") == sheet_name:
            target = relationships[sheet.attrib[f"{{{rel_ns}}}id"]]
            return str(PurePosixPath(target.lstrip("/")) if target.startswith("/") else PurePosixPath("xl") / target)
    raise ValueError(f"Could not locate worksheet XML for {sheet_name!r}.")


def patch_cell(xml: bytes, cell_ref: str, value: str) -> bytes:
    ref = re.escape(cell_ref.encode("ascii"))
    cell_pattern = re.compile(rb"<c\b(?=[^>]*\br=\"" + ref + rb"\")[^>]*/>|<c\b(?=[^>]*\br=\"" + ref + rb"\")[^>]*>.*?</c>", re.DOTALL)
    matches = list(cell_pattern.finditer(xml))
    if len(matches) > 1:
        raise ValueError(f"Worksheet contains duplicate cells named {cell_ref}.")
    escaped = value.encode("ascii")
    if matches:
        match = matches[0]
        old = match.group(0)
        if old.endswith(b"/>"):
            opening = re.sub(rb"\s+t=\"[^\"]*\"", b"", old[:-2])
            replacement = opening + b' t="n"><v>' + escaped + b"</v></c>"
        else:
            opening_end = old.find(b">")
            opening = old[:opening_end]
            opening = re.sub(rb"\s+t=\"[^\"]*\"", b"", opening)
            opening += b' t="n">'
            body = old[opening_end + 1 : -4]
            body = re.sub(rb"<f(?:\s[^>]*)?>.*?</f>|<f(?:\s[^>]*)?/>", b"", body, flags=re.DOTALL)
            value_pattern = re.compile(rb"<v(?:\s[^>]*)?>.*?</v>|<v\s*/>", re.DOTALL)
            if value_pattern.search(body):
                body = value_pattern.sub(b"<v>" + escaped + b"</v>", body, count=1)
            else:
                body += b"<v>" + escaped + b"</v>"
            replacement = opening + body + b"</c>"
        return xml[: match.start()] + replacement + xml[match.end() :]

    row_number = re.search(rb"([A-Z]+)(\d+)$", cell_ref).group(2).encode("ascii")
    row_pattern = re.compile(rb"<row\b(?=[^>]*\br=\"" + row_number + rb"\")[^>]*>.*?</row>", re.DOTALL)
    row_match = row_pattern.search(xml)
    if not row_match:
        raise ValueError(f"Cannot add missing cell {cell_ref}: its worksheet row does not exist.")
    row_xml = row_match.group(0)
    new_cell = b'<c r="' + cell_ref.encode("ascii") + b'" t="n"><v>' + escaped + b"</v></c>"
    target_column = re.match(r"[A-Z]+", cell_ref).group(0)
    from openpyxl.utils.cell import column_index_from_string
    target_index = column_index_from_string(target_column)
    for cell_match in re.finditer(rb"<c\b[^>]*\br=\"([A-Z]+)\d+\"", row_xml):
        existing_index = column_index_from_string(cell_match.group(1).decode("ascii"))
        if existing_index > target_index:
            insertion = row_match.start() + cell_match.start()
            return xml[:insertion] + new_cell + xml[insertion:]
    insertion = row_match.end() - len(b"</row>")
    return xml[:insertion] + new_cell + xml[insertion:]


def write_preserving_package(source: Path, destination: Path, sheet_name: str, updates: dict[int, dict[int, str]]) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(source, "r") as original:
        sheet_path = get_sheet_xml_path(original, sheet_name)
        target_xml = original.read(sheet_path)
        for row_number, columns in sorted(updates.items()):
            for column_number, value in sorted(columns.items()):
                target_xml = patch_cell(target_xml, f"{get_column_letter(column_number)}{row_number}", value)
        with zipfile.ZipFile(destination, "w", zipfile.ZIP_DEFLATED) as output:
            for item in original.infolist():
                data = target_xml if item.filename == sheet_path else original.read(item.filename)
                output.writestr(item, data)


def report_book(path: Path, applied: list[dict[str, Any]], reviews: list[dict[str, Any]], unmatched: list[dict[str, Any]], candidates: list[dict[str, Any]]) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    sheets = [
        ("Applied Updates", applied, ["Farmer row", "Farmer product", "Catalogue product", "Product row", "Match score", "Match method", "Sale price old", "Sale price new", "MRP old", "MRP new", "Delivered quantity added", "Stock old", "Stock new", "Notes"]),
        ("Manual Review", reviews, ["Farmer row", "Farmer product", "Status", "Reason", "Suggested catalogue product", "Suggested product row(s)", "Match score", "Candidates"]),
        ("Unmatched", unmatched, ["Farmer row", "Farmer product", "Reason", "Best suggestions"]),
        ("Candidates", candidates, ["Farmer row", "Farmer product", "Candidate product", "Score", "Catalogue rows"]),
    ]
    for title, records, headers in sheets:
        sheet = workbook.create_sheet(title)
        sheet.append(headers)
        for record in records:
            sheet.append([record.get(header, "") for header in headers])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for column_cells in sheet.columns:
            letter = column_cells[0].column_letter
            maximum = max((len(str(cell.value or "")) for cell in column_cells), default=8)
            sheet.column_dimensions[letter].width = min(max(maximum + 2, 12), 55)
        for cell in sheet[1]:
            font = copy(cell.font)
            font.bold = True
            font.color = "FFFFFF"
            cell.font = font
            cell.fill = PatternFill(fill_type="solid", fgColor="244062")
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def run(args: argparse.Namespace) -> tuple[int, int, int]:
    product_path, farmer_path = Path(args.product), Path(args.farmer)
    if not product_path.is_file() or not farmer_path.is_file():
        raise FileNotFoundError("Both input workbooks must exist. Use --product and --farmer to specify their paths.")
    catalogue = read_workbook(product_path)
    farmer = read_workbook(farmer_path)
    catalogue_sheet, cat_header, cat_columns = find_sheet(catalogue, ("product_name", "sale_price", "mrp", "stock"), "Products")
    farmer_sheet, farmer_header, farmer_columns = find_sheet(farmer, ("product_name", "delivered", "sale_price", "mrp"), "Product Orders")
    if not cat_columns.get("catalogue_quantity"):
        # The catalogue quantity column is also named "quantity" in the supplied workbook.
        for col, value in enumerate(next(catalogue_sheet.iter_rows(min_row=cat_header, max_row=cat_header, values_only=True)), 1):
            if canonical_header(value) in HEADER_ALIASES["catalogue_quantity"]:
                cat_columns["catalogue_quantity"] = col
                break

    cat_rows: list[tuple[int, tuple[Any, ...]]] = []
    by_name: dict[str, list[tuple[int, tuple[Any, ...]]]] = defaultdict(list)
    for row_number, row in enumerate(catalogue_sheet.iter_rows(min_row=cat_header + 1, values_only=True), cat_header + 1):
        name = row[cat_columns["product_name"] - 1] if cat_columns["product_name"] <= len(row) else None
        if name is not None and str(name).strip():
            entry = (row_number, row)
            cat_rows.append(entry)
            by_name[str(name).strip()].append(entry)

    def describe_product_rows(name: str) -> str:
        descriptions = []
        for row_number, product_row in by_name.get(name, []):
            details = [f"row {row_number}"]
            if cat_columns.get("child_name"):
                child = product_row[cat_columns["child_name"] - 1]
                if child:
                    details.append(str(child))
            quantity_column, unit_column = cat_columns.get("catalogue_quantity"), cat_columns.get("unit")
            if quantity_column and unit_column:
                quantity = product_row[quantity_column - 1]
                unit = product_row[unit_column - 1]
                if quantity is not None or unit is not None:
                    details.append(f"{quantity or ''} {unit or ''}".strip())
            descriptions.append(" / ".join(details))
        return "; ".join(descriptions)

    names = list(by_name)
    overrides = load_overrides(args.overrides, farmer_sheet, catalogue_sheet)
    all_decisions: list[dict[str, Any]] = []
    candidates_report: list[dict[str, Any]] = []
    for source_row, row in enumerate(farmer_sheet.iter_rows(min_row=farmer_header + 1, values_only=True), farmer_header + 1):
        product_name = row[farmer_columns["product_name"] - 1] if farmer_columns["product_name"] <= len(row) else None
        delivered = as_decimal(row[farmer_columns["delivered"] - 1] if farmer_columns["delivered"] <= len(row) else None)
        sale = as_decimal(row[farmer_columns["sale_price"] - 1] if farmer_columns["sale_price"] <= len(row) else None)
        mrp = as_decimal(row[farmer_columns["mrp"] - 1] if farmer_columns["mrp"] <= len(row) else None)
        source_size = row[farmer_columns["pack_size"] - 1] if farmer_columns.get("pack_size") and farmer_columns["pack_size"] <= len(row) else None
        source_unit = row[farmer_columns["unit"] - 1] if farmer_columns.get("unit") and farmer_columns["unit"] <= len(row) else None
        decision: dict[str, Any] = {"source_row": source_row, "name": str(product_name or "").strip(), "delivered": delivered, "sale": sale, "mrp": mrp, "status": "", "reason": "", "candidate": None, "target": None, "score": 0.0, "method": "Fuzzy name + pack size", "candidate_list": []}
        if not decision["name"]:
            decision.update(status="Unmatched", reason="Farmer product name is blank.")
            all_decisions.append(decision)
            continue
        ranked = sorted(((name_score(product_name, name), name) for name in names), reverse=True)
        decision["candidate_list"] = ranked[:3]
        for score, candidate_name in ranked[:3]:
            candidates_report.append({"Farmer row": source_row, "Farmer product": product_name, "Candidate product": candidate_name, "Score": round(score, 1), "Catalogue rows": describe_product_rows(candidate_name)})
        if source_row in overrides:
            target_row = overrides[source_row]
            target_entry = next((entry for entry in cat_rows if entry[0] == target_row), None)
            if target_entry is None:
                decision.update(status="Manual Review", reason="Override row does not contain a catalogue product.")
            else:
                name_col = cat_columns["product_name"] - 1
                decision.update(status="Approved override", target=target_entry, candidate=str(target_entry[1][name_col]), method="Explicit CSV override", score=100.0)
        elif not ranked or ranked[0][0] < args.name_threshold:
            best_text = "; ".join(f"{name} ({score:.0f})" for score, name in ranked[:3])
            decision.update(status="Unmatched", reason=f"No confident name match (best score {ranked[0][0]:.0f}; minimum {args.name_threshold:.0f}). {best_text}")
        elif len(ranked) > 1 and ranked[0][0] - ranked[1][0] < args.ambiguity_margin:
            decision.update(status="Manual Review", reason=f"Top product names are too similar in score ({ranked[0][0]:.0f} vs {ranked[1][0]:.0f}).", candidate=ranked[0][1], score=ranked[0][0])
        else:
            best_name = ranked[0][1]
            chosen, issue = select_variant(by_name[best_name], source_size, source_unit, cat_columns)
            if issue:
                decision.update(status="Manual Review", reason=issue, candidate=best_name, score=ranked[0][0])
            else:
                decision.update(status="Matched", candidate=best_name, target=chosen, score=ranked[0][0])
        if decision["status"] in {"Matched", "Approved override"}:
            issues = []
            if delivered is None or delivered < 0:
                issues.append("Delivered quantity is missing, non-numeric, or negative.")
            if sale is None or sale < 0:
                issues.append("Sale Price is missing, non-numeric, or negative.")
            if mrp is None or mrp < 0:
                issues.append("MRP is missing, non-numeric, or negative.")
            if sale is not None and mrp is not None and mrp < sale:
                issues.append("MRP is lower than Sale Price.")
            if issues:
                decision.update(status="Manual Review", reason=" ".join(issues))
        all_decisions.append(decision)

    counts = Counter(d["target"][0] for d in all_decisions if d["target"] and d["status"] in {"Matched", "Approved override"})
    for decision in all_decisions:
        if decision["target"] and decision["status"] in {"Matched", "Approved override"} and counts[decision["target"][0]] > 1:
            decision.update(status="Manual Review", reason="Multiple farmer rows target the same catalogue row; resolve the conflict before applying either update.")

    applied: list[dict[str, Any]] = []
    reviews: list[dict[str, Any]] = []
    unmatched: list[dict[str, Any]] = []
    updates: dict[int, dict[int, str]] = defaultdict(dict)
    for decision in all_decisions:
        if decision["status"] in {"Matched", "Approved override"}:
            target_row, target_values = decision["target"]
            old_sale = as_decimal(target_values[cat_columns["sale_price"] - 1])
            old_mrp = as_decimal(target_values[cat_columns["mrp"] - 1])
            old_stock = as_decimal(target_values[cat_columns["stock"] - 1])
            if old_stock is None or old_stock < 0:
                decision.update(status="Manual Review", reason="Catalogue stock is blank, non-numeric, or negative; stock was not changed.")
            else:
                new_stock = old_stock + decision["delivered"]
                product_columns = {cat_columns["sale_price"]: decision["sale"], cat_columns["mrp"]: decision["mrp"], cat_columns["stock"]: new_stock}
                updates[target_row] = {column: decimal_text(value) for column, value in product_columns.items()}
                applied.append({"Farmer row": decision["source_row"], "Farmer product": decision["name"], "Catalogue product": decision["candidate"], "Product row": target_row, "Match score": round(decision["score"], 1), "Match method": decision["method"], "Sale price old": old_sale, "Sale price new": decision["sale"], "MRP old": old_mrp, "MRP new": decision["mrp"], "Delivered quantity added": decision["delivered"], "Stock old": old_stock, "Stock new": new_stock, "Notes": "Stock increased by Delivered Quantity (not Ordered Quantity or Count of Pack)."})
        if decision["status"] == "Manual Review":
            suggestions = "; ".join(f"{name} ({score:.0f}): {describe_product_rows(name)}" for score, name in decision["candidate_list"])
            suggested_name = decision["candidate"] or (decision["candidate_list"][0][1] if decision["candidate_list"] else "")
            suggested_rows = ", ".join(str(row_number) for row_number, _ in by_name.get(suggested_name, []))
            reviews.append({"Farmer row": decision["source_row"], "Farmer product": decision["name"], "Status": decision["status"], "Reason": decision["reason"], "Suggested catalogue product": suggested_name, "Suggested product row(s)": suggested_rows, "Match score": round(decision["score"], 1), "Candidates": suggestions})
        elif decision["status"] == "Unmatched":
            suggestions = "; ".join(f"{name} ({score:.0f}): {describe_product_rows(name)}" for score, name in decision["candidate_list"])
            unmatched.append({"Farmer row": decision["source_row"], "Farmer product": decision["name"], "Reason": decision["reason"], "Best suggestions": suggestions})

    output_dir = Path(args.output_dir)
    updated_path = output_dir / "Updated Product Details.xlsx"
    report_path = output_dir / "Matching Report.xlsx"
    write_preserving_package(product_path, updated_path, catalogue_sheet.title, updates)
    report_book(report_path, applied, reviews, unmatched, candidates_report)
    print(f"Updated workbook: {updated_path}")
    print(f"Matching report:  {report_path}")
    print(f"Applied: {len(applied)} | Manual review: {len(reviews)} | Unmatched: {len(unmatched)}")
    return len(applied), len(reviews), len(unmatched)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--product", default="Product Details XL.xls", help="Product catalogue workbook")
    parser.add_argument("--farmer", default="Farmer Extract XL.xls", help="Farmer extract workbook")
    parser.add_argument("--output-dir", default="output", help="Folder for the updated catalogue and matching report")
    parser.add_argument("--name-threshold", type=float, default=85.0, help="Minimum fuzzy name score to auto-match (0-100)")
    parser.add_argument("--ambiguity-margin", type=float, default=5.0, help="Minimum score gap between the top two product names")
    parser.add_argument("--overrides", type=Path, help="Optional CSV with farmer_row,product_row columns to resolve reviewed matches")
    args = parser.parse_args()
    if not 0 <= args.name_threshold <= 100 or args.ambiguity_margin < 0:
        parser.error("--name-threshold must be 0..100 and --ambiguity-margin must be non-negative")
    try:
        _, reviews, unmatched = run(args)
        return 0 if reviews == 0 and unmatched == 0 else 2
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
