
from __future__ import annotations

import csv
import re
import sys
from collections import OrderedDict
from pathlib import Path

from openpyxl import load_workbook


DOCTOR_COLUMNS = OrderedDict({
    "B": ["Pilka"],
    "C": ["Tomecka"],
    "D": ["Molitor"],
    "E": ["Oyur", "Özdemir"],
    "F": ["Yaman"],
})
STOP_VALUE = "ZAHNBEHANDLUNG"


def normalize_text(value: str | None) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r", "\n")
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.split("\n")]
    lines = [line for line in lines if line]
    return " ".join(lines).strip()


def clean_price_value(raw_price: str) -> int | float | None:
    if not raw_price:
        return None
    raw_price = re.sub(r"\s*,-$", "", raw_price)
    raw_price = raw_price.replace(".", "").replace(",", ".").strip()
    try:
        val = float(raw_price)
        return int(val) if val.is_integer() else val
    except ValueError:
        return None


def is_empty_price_text(text: str) -> bool:
    cleaned = normalize_text(text)
    return cleaned in {"", "-", "--", "—", "–"}


def count_significant_price_lines(lines: list[str]) -> int:
    count = 0
    for line in lines:
        line = normalize_text(line)
        if not line:
            continue
        if re.match(r"^\d+\)", line):
            count += 1
            continue
        if re.search(r"\d", line) or line in {"-", "--", "—", "–"}:
            count += 1
    return count


def extract_price_and_label(text: str) -> tuple[int | float | None, str | None]:
    text = normalize_text(text)
    if is_empty_price_text(text):
        return None, None

    m = re.search(r"(ab\s+)?(\d[\d\.\,]*\s*,-|\d[\d\.\,]*)", text, flags=re.IGNORECASE)
    if m:
        raw_price = m.group(2)
        price_val = clean_price_value(raw_price)
        label = normalize_text(text[m.end():]) or None
        return price_val, label

    return None, None


def parse_price_cell(value) -> list[dict]:
    if value is None:
        return []

    if isinstance(value, (int, float)):
        val = float(value)
        if val.is_integer():
            val = int(val)
        return [{"number": None, "price": val, "label": None}]

    raw = str(value).replace("\r", "\n")
    lines = [line.strip() for line in raw.split("\n") if normalize_text(line)]
    if not lines:
        return []

    numbered_entries = []
    all_numbered = True
    for line in lines:
        m = re.match(r"^\s*(\d+)\)\s*(.+?)\s*$", line)
        if m:
            price, label = extract_price_and_label(m.group(2))
            if price is not None:
                numbered_entries.append({
                    "number": int(m.group(1)),
                    "price": price,
                    "label": label,
                })
        else:
            all_numbered = False
            break
    if all_numbered and numbered_entries:
        return numbered_entries

    significant = count_significant_price_lines(lines)
    if significant <= 1:
        text = normalize_text(" ".join(lines))
        price, label = extract_price_and_label(text)
        return [{"number": None, "price": price, "label": label}] if price is not None else []

    entries = []
    for line in lines:
        line = normalize_text(line)
        if not line or is_empty_price_text(line):
            continue
        price, label = extract_price_and_label(line)
        if price is not None:
            entries.append({"number": None, "price": price, "label": label})
    return entries



def parse_numbered_operation(text: str) -> OrderedDict[int, str] | None:
    raw = str(text).replace("\r", "\n")
    lines = [line.rstrip() for line in raw.split("\n") if normalize_text(line)]

    # Case A: each option is on its own line, e.g.:
    # 1) Foo
    # 2) Bar
    numbered_line_indexes = [idx for idx, line in enumerate(lines) if re.match(r"^\s*\d+\)", line)]
    if len(numbered_line_indexes) >= 2:
        first = numbered_line_indexes[0]
        last = numbered_line_indexes[-1]
        prefix = normalize_text(" ".join(lines[:first]))
        suffix = normalize_text(" ".join(lines[last + 1:]))
        items = OrderedDict()
        for idx in numbered_line_indexes:
            m = re.match(r"^\s*(\d+)\)\s*(.+)$", normalize_text(lines[idx]))
            if m:
                number = int(m.group(1))
                option = normalize_text(m.group(2))
                pieces = [prefix, option, suffix]
                items[number] = " ".join([p for p in pieces if p]).strip()
        return items or None

    # Case B: multiple numbered options on the same line.
    option_line_index = None
    for idx, line in enumerate(lines):
        if len(re.findall(r"\d+\)", line)) >= 2:
            option_line_index = idx
            break

    if option_line_index is None:
        return None

    prefix = normalize_text(" ".join(lines[:option_line_index]))
    option_line = normalize_text(lines[option_line_index])
    suffix = normalize_text(" ".join(lines[option_line_index + 1:]))

    pattern = re.compile(r"(\d+)\)\s*(.*?)(?=(?:\s+\d+\)\s*)|$)")
    items = OrderedDict()
    for m in pattern.finditer(option_line):
        number = int(m.group(1))
        option = normalize_text(m.group(2))
        pieces = [prefix, option, suffix]
        items[number] = " ".join([p for p in pieces if p]).strip()

    return items or None


def is_operation_row(cell) -> bool:
    value = cell.value
    if not isinstance(value, str):
        return False
    if normalize_text(value).upper() == STOP_VALUE:
        return False
    font_size = cell.font.sz
    try:
        return font_size is not None and abs(float(font_size) - 10.0) < 0.01
    except Exception:
        return False


def build_variant_name(base_name: str, label: str) -> str:
    label = normalize_text(label)
    if not label:
        return base_name
    if label.lower() in base_name.lower():
        return base_name
    return f"{base_name} - {label}"


def row_to_records(ws, row_idx: int) -> list[dict]:
    name_cell = ws[f"A{row_idx}"]
    base_name = normalize_text(name_cell.value)
    if not base_name:
        return []

    numbered_operations = parse_numbered_operation(name_cell.value)
    doctor_entries: dict[str, list[dict]] = {}
    for col in DOCTOR_COLUMNS:
        doctor_entries[col] = parse_price_cell(ws[f"{col}{row_idx}"].value)

    # Case 1: operation split into numbered sub-operations.
    if numbered_operations:
        records = []
        for number, operation_name in numbered_operations.items():
            row = {"operation": operation_name}
            for col, doctors in DOCTOR_COLUMNS.items():
                value = None
                entries = doctor_entries[col]
                numbered_map = {e["number"]: e["price"] for e in entries if e["number"] is not None}
                if numbered_map:
                    value = numbered_map.get(number, None)
                else:
                    unnumbered = [e["price"] for e in entries if e["price"] is not None]
                    if len(unnumbered) >= number:
                        value = unnumbered[number - 1]
                for doctor in doctors:
                    row[doctor] = value
            records.append(row)
        return records

    # Case 2: operation split into variants by labels in price cells.
    labels_in_order = []
    seen_labels = set()
    for col in DOCTOR_COLUMNS:
        for entry in doctor_entries[col]:
            label = normalize_text(entry.get("label"))
            if label and label not in seen_labels:
                seen_labels.add(label)
                labels_in_order.append(label)

    if labels_in_order:
        records = []
        for label in labels_in_order:
            row = {"operation": build_variant_name(base_name, label)}
            for col, doctors in DOCTOR_COLUMNS.items():
                value = None
                for entry in doctor_entries[col]:
                    if normalize_text(entry.get("label")) == label:
                        value = entry["price"]
                        break
                for doctor in doctors:
                    row[doctor] = value
            records.append(row)
        return records

    # Case 3: regular single operation.
    row = {"operation": base_name}
    for col, doctors in DOCTOR_COLUMNS.items():
        entries = doctor_entries[col]
        value = entries[0]["price"] if entries else None
        for doctor in doctors:
            row[doctor] = value
    return [row]


def extract_rows(xlsx_path: str | Path, sheet_name: str | None = None) -> list[dict]:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet_name or wb.sheetnames[0]]

    records = []
    for row_idx in range(1, ws.max_row + 1):
        cell_a = ws[f"A{row_idx}"]
        value_a = normalize_text(cell_a.value if isinstance(cell_a.value, str) else "")
        if value_a.upper() == STOP_VALUE:
            break
        if is_operation_row(cell_a):
            records.extend(row_to_records(ws, row_idx))

    return records


def save_csv(records: list[dict], csv_path: str | Path) -> None:
    fieldnames = ["operation", "Pilka", "Tomecka", "Molitor", "Oyur", "Özdemir", "Yaman"]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, delimiter=";")
        writer.writeheader()
        for record in records:
            writer.writerow({
                field: (record.get(field) if record.get(field) is not None else "")
                for field in fieldnames
            })


def main() -> int:
    input_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("source/pricelist.xlsx")
    output_path = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("output/pricelist.csv")
    sheet_name = sys.argv[3] if len(sys.argv) > 3 else None

    records = extract_rows(input_path, sheet_name=sheet_name)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    save_csv(records, output_path)

    print(f"Saved {len(records)} rows to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
