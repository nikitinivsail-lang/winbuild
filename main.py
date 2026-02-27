import argparse
import json
import re
import sys
from dataclasses import asdict, dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Dict, List, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet


DATE_RE = re.compile(r"\b(\d{2}\.\d{2}\.\d{4})\b")


@dataclass
class Position:
    boxes: Optional[float]
    pallets: Optional[int]
    net_weight: Optional[float]
    gross_weight: Optional[float]
    description: str


@dataclass
class BillData:
    source_file: str
    positions_count: int
    bl_date: str
    bl_number: str
    total_boxes: Optional[float]
    total_net_weight: Optional[float]
    total_gross_weight: Optional[float]
    total_pallets: Optional[int]
    shipper_full: str
    shipper_short: str
    consignee: str
    hs_code: str
    vet_certificate: str
    positions: List[Position]


def value_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def parse_decimal(value: Any) -> Optional[float]:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = value_text(value).replace(" ", "").replace("\u00a0", "")
    text = re.sub(r"[^0-9,.\-]", "", text)
    if not text:
        return None

    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".")
    elif "," in text:
        text = text.replace(",", ".")

    try:
        return float(Decimal(text))
    except (InvalidOperation, ValueError):
        return None


def normalize_number(value: Optional[float]) -> Optional[float]:
    if value is None:
        return None
    if float(value).is_integer():
        return int(value)
    return round(float(value), 3)


def extract_date(ws: Worksheet) -> str:
    for addr in ("I74", "I78"):
        match = DATE_RE.search(value_text(ws[addr].value))
        if match:
            return match.group(1)

    for row in ws.iter_rows(min_row=1, max_row=min(200, ws.max_row), min_col=1, max_col=12):
        for cell in row:
            match = DATE_RE.search(value_text(cell.value))
            if match:
                return match.group(1)
    return ""


def find_total_row(ws: Worksheet) -> Optional[int]:
    for r in range(1, min(200, ws.max_row) + 1):
        if "TOTAL" in value_text(ws[f"A{r}"].value).upper():
            return r
    return None


def extract_first_int_from_pallets(text: str) -> Optional[int]:
    if not text:
        return None
    upper = text.upper()

    before = re.search(r"(\d[\d\s.]*)\s*PALLETS", upper)
    if before:
        numeric = before.group(1).replace(" ", "").replace(".", "")
        if numeric.isdigit():
            return int(numeric)

    after = re.search(r"PALLETS[^0-9]*(\d[\d\s.]*)", upper)
    if after:
        numeric = after.group(1).replace(" ", "").replace(".", "")
        if numeric.isdigit():
            return int(numeric)

    return None


def extract_total_pallets(ws: Worksheet) -> Optional[int]:
    for r in range(1, min(200, ws.max_row) + 1):
        text = value_text(ws[f"C{r}"].value)
        if "PALLETS" in text.upper():
            pallets = extract_first_int_from_pallets(text)
            if pallets is not None:
                return pallets
    return None


def extract_shipper_full(ws: Worksheet) -> str:
    parts: List[str] = []
    for r in range(3, 8):
        text = value_text(ws[f"B{r}"].value)
        if text:
            parts.append(text)
    return " ".join(parts)


def clean_description(text: str) -> str:
    src = value_text(text)
    upper = src.upper()
    pos = upper.find("FROZEN")
    if pos >= 0:
        return src[pos:].strip()
    return src


def extract_positions(ws: Worksheet) -> List[Position]:
    positions: List[Position] = []
    for r in range(28, min(80, ws.max_row) + 1):
        boxes = parse_decimal(ws[f"B{r}"].value)
        desc_raw = value_text(ws[f"C{r}"].value)
        if boxes is None or not desc_raw:
            if positions:
                break
            continue

        positions.append(
            Position(
                boxes=normalize_number(boxes),
                pallets=extract_first_int_from_pallets(value_text(ws[f"I{r}"].value)),
                net_weight=normalize_number(parse_decimal(ws[f"J{r}"].value)),
                gross_weight=normalize_number(parse_decimal(ws[f"K{r}"].value)),
                description=clean_description(desc_raw),
            )
        )
    return positions


def extract_vet_certificate(ws: Worksheet) -> str:
    for r in range(1, min(200, ws.max_row) + 1):
        text = value_text(ws[f"C{r}"].value)
        upper = text.upper()
        if "CERTIFICATE" not in upper:
            continue

        match = re.search(
            r"(?:HEALTH|VETERINARY)\s+CERTIFICATE(?:\s+NO)?\s*:\s*([A-Z0-9\-]+/[A-Z0-9]+/\d+)",
            upper,
        )
        if match:
            return match.group(1).strip()

        fallback = re.search(r"([A-Z0-9\-]+/[A-Z0-9]+/\d+)", upper)
        if fallback:
            return fallback.group(1).strip()
    return ""


def detect_hs_code(first_description: str) -> str:
    text = first_description.upper()
    if "CHICKEN" in text:
        return "0207141009"
    if "BEEF" in text:
        return "0202309008"
    return ""


def extract_bill(path: Path) -> BillData:
    wb = load_workbook(filename=path, data_only=True)
    ws = wb.active

    total_row = find_total_row(ws)
    total_boxes = normalize_number(parse_decimal(ws[f"C{total_row}"].value)) if total_row else None
    total_net = normalize_number(parse_decimal(ws[f"J{total_row}"].value)) if total_row else None
    total_gross = normalize_number(parse_decimal(ws[f"K{total_row}"].value)) if total_row else None
    total_pallets = extract_total_pallets(ws)

    positions = extract_positions(ws)
    if len(positions) == 1:
        only = positions[0]
        only.pallets = total_pallets
        only.net_weight = total_net
        only.gross_weight = total_gross

    first_desc = positions[0].description if positions else ""
    return BillData(
        source_file=path.name,
        positions_count=len(positions),
        bl_date=extract_date(ws),
        bl_number=value_text(ws["K3"].value),
        total_boxes=total_boxes,
        total_net_weight=total_net,
        total_gross_weight=total_gross,
        total_pallets=total_pallets,
        shipper_full=extract_shipper_full(ws),
        shipper_short=value_text(ws["B3"].value),
        consignee=value_text(ws["B9"].value),
        hs_code=detect_hs_code(first_desc),
        vet_certificate=extract_vet_certificate(ws),
        positions=positions,
    )


def build_headers(max_positions: int) -> List[str]:
    headers = [
        "positions_count",
        "bl_date",
        "bl_number",
        "total_boxes",
        "total_net_weight",
        "total_gross_weight",
        "total_pallets",
        "shipper_full",
        "shipper_short",
        "consignee",
        "pos1_boxes",
        "pos1_pallets",
        "pos1_net_weight",
        "pos1_gross_weight",
        "pos1_description",
        "hs_code",
        "vet_certificate",
        "blank_1",
    ]

    for idx in range(2, max_positions + 1):
        headers.extend(
            [
                f"pos{idx}_description",
                f"pos{idx}_boxes",
                f"pos{idx}_pallets",
                f"pos{idx}_net_weight",
                f"pos{idx}_gross_weight",
                f"pos{idx}_blank",
            ]
        )
    return headers


def bill_to_row(bill: BillData, max_positions: int) -> List[Any]:
    def compose_blank(description: str) -> str:
        desc = value_text(description)
        vet = value_text(bill.vet_certificate)
        if desc and vet:
            return f"{desc} Вет. Сертификат {vet}"
        return desc or vet

    row: List[Any] = [
        bill.positions_count,
        bill.bl_date,
        bill.bl_number,
        bill.total_boxes,
        bill.total_net_weight,
        bill.total_gross_weight,
        bill.total_pallets,
        bill.shipper_full,
        bill.shipper_short,
        bill.consignee,
    ]

    if bill.positions:
        p1 = bill.positions[0]
        row.extend([p1.boxes, p1.pallets, p1.net_weight, p1.gross_weight, p1.description])
    else:
        row.extend(["", "", "", "", ""])

    blank_1 = compose_blank(bill.positions[0].description if bill.positions else "")
    row.extend([bill.hs_code, bill.vet_certificate, blank_1])

    for idx in range(2, max_positions + 1):
        if len(bill.positions) >= idx:
            p = bill.positions[idx - 1]
            row.extend(
                [
                    p.description,
                    p.boxes,
                    p.pallets,
                    p.net_weight,
                    p.gross_weight,
                    compose_blank(p.description),
                ]
            )
        else:
            row.extend(["", "", "", "", "", ""])
    return row


def save_excel_report(path: Path, bills: List[BillData]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "extracted"

    max_positions = max((bill.positions_count for bill in bills), default=1)
    headers = build_headers(max_positions)
    ws.append(headers)

    for bill in bills:
        ws.append(bill_to_row(bill, max_positions))

    last_data_row = ws.max_row
    formula_row = last_data_row + 1
    for col_idx in range(1, ws.max_column + 1):
        col = get_column_letter(col_idx)
        ws.cell(formula_row, col_idx).value = f"=SUM({col}2:{col}{last_data_row})"

    wb.save(path)


def collect_input_files(input_path: Path) -> List[Path]:
    if input_path.is_file():
        return [input_path]
    if not input_path.is_dir():
        raise FileNotFoundError(f"Путь не найден: {input_path}")

    files = sorted(
        [
            p
            for p in input_path.glob("*.xlsx")
            if not p.name.startswith("~$")
            and not p.name.startswith(".")
            and not p.name.startswith("Summary Data [")
        ]
    )
    if not files:
        raise FileNotFoundError(f"В папке нет .xlsx файлов: {input_path}")
    return files


def get_runtime_dir() -> Path:
    # In bundled mode (PyInstaller), use executable location.
    if getattr(sys, "frozen", False):
        exe_path = Path(sys.executable).resolve()
        # For macOS .app, executable lives in:
        # <Folder>/<AppName>.app/Contents/MacOS/<binary>
        # We need the outer folder where user keeps .app and .xlsx files.
        if sys.platform == "darwin" and len(exe_path.parents) >= 4:
            app_bundle = exe_path.parents[2]
            if app_bundle.suffix == ".app":
                return exe_path.parents[3]
        return exe_path.parent
    # In script mode, use script location.
    return Path(__file__).resolve().parent


def notify_frozen_app(title: str, message: str, error: bool = False) -> None:
    if not getattr(sys, "frozen", False):
        return
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        if error:
            messagebox.showerror(title, message, parent=root)
        else:
            messagebox.showinfo(title, message, parent=root)
        root.destroy()
    except Exception:
        pass


def main() -> None:
    runtime_dir = get_runtime_dir()

    parser = argparse.ArgumentParser(description="Извлечение данных коносамента из Excel.")
    parser.add_argument(
        "-i",
        "--input",
        default=None,
        help="Входной путь: .xlsx файл или папка с .xlsx файлами (по умолчанию папка программы)",
    )
    parser.add_argument(
        "-x",
        "--excel-output",
        default=None,
        help="Итоговый Excel (по умолчанию Summary Data [dd.mm.yyyy].xlsx)",
    )
    parser.add_argument(
        "-j",
        "--json-output",
        default=None,
        help="JSON с детальными данными (по умолчанию Summary Data [dd.mm.yyyy].json)",
    )
    args = parser.parse_args()

    input_path = Path(args.input) if args.input else runtime_dir
    try:
        files = collect_input_files(input_path)
        bills = [extract_bill(path) for path in files]

        today = datetime.now().strftime("%d.%m.%Y")
        excel_output = (
            Path(args.excel_output)
            if args.excel_output
            else runtime_dir / f"Summary Data [{today}].xlsx"
        )
        json_output = (
            Path(args.json_output)
            if args.json_output
            else runtime_dir / f"Summary Data [{today}].json"
        )

        save_excel_report(excel_output, bills)
        payload = [asdict(bill) for bill in bills]
        json_output.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )

        print(f"Обработано файлов: {len(bills)}")
        print(f"Excel: {excel_output}")
        print(f"JSON: {json_output}")
        notify_frozen_app(
            "BLS Summary",
            f"Готово. Обработано файлов: {len(bills)}\n\n{excel_output.name}",
            error=False,
        )
    except Exception as exc:
        notify_frozen_app("BLS Summary - ошибка", str(exc), error=True)
        if getattr(sys, "frozen", False):
            return
        raise


if __name__ == "__main__":
    main()
