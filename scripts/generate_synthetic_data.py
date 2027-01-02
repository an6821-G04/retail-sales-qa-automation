"""
Synthetic 60-Store Weekly Sales Dataset Generator with Controlled Ground-Truth Anomalies.

Generates realistic, intentionally inconsistent store workbooks (varied header aliases, column
orders, sheet names, decorative banner rows, mixed .xlsx/.csv formats) plus exactly 50 seeded
anomalies logged to ground_truth_anomalies.csv for 100%-recall verification.

Usage:
    python scripts/generate_synthetic_data.py --seed 42
    python scripts/generate_synthetic_data.py --seed 42 --demo-structural
"""

from __future__ import annotations

import argparse
import csv
import random
import re
import shutil
import sys
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from src.ingestion import load_store_roster  # noqa: E402

PERIOD_START = date(2026, 11, 23)  # Monday
PERIOD_END = date(2026, 11, 29)  # Sunday
DATE_TAG = PERIOD_END.strftime("%Y%m%d")

CATEGORIES: dict[str, list[tuple[str, float]]] = {
    "Beverages": [("Mineral Water 1.5L", 1.20), ("Green Tea 500ml", 1.80), ("Cola 1.5L", 2.65),
                  ("Orange Juice 1L", 3.95), ("Cold Brew Coffee", 4.50)],
    "Snacks": [("Potato Chips 150g", 2.95), ("Chocolate Bar", 1.65), ("Mixed Nuts 200g", 6.90),
               ("Butter Cookies", 4.25), ("Seaweed Snack", 2.10)],
    "Dairy": [("Fresh Milk 1L", 3.35), ("Greek Yogurt", 2.80), ("Cheddar Slices", 5.45),
              ("Salted Butter 250g", 4.95), ("Soy Milk 1L", 2.40)],
    "Bakery": [("Wholemeal Bread", 2.95), ("Croissant 4pk", 4.80), ("Kaya Toast Set", 3.60),
               ("Muffin 2pk", 3.20), ("Bagel 4pk", 4.10)],
    "Fresh Produce": [("Bananas 1kg", 2.60), ("Fuji Apples 4pk", 4.40), ("Baby Spinach 200g", 3.15),
                      ("Cherry Tomatoes", 3.90), ("Avocado 2pk", 4.70)],
    "Frozen Foods": [("Frozen Dumplings", 7.80), ("Ice Cream Tub", 8.95), ("Frozen Pizza", 9.50),
                     ("Fish Fillet 400g", 10.40), ("Mixed Vegetables", 3.45)],
    "Household": [("Dish Soap 500ml", 3.25), ("Laundry Pods 30s", 18.90), ("Paper Towels 6pk", 8.40),
                  ("Trash Bags 30s", 5.60), ("Surface Cleaner", 4.85)],
    "Personal Care": [("Shampoo 400ml", 9.90), ("Toothpaste 2pk", 6.20), ("Body Wash 1L", 11.50),
                      ("Hand Cream", 7.35), ("Face Wash", 12.80)],
}

SKU_CATALOG: list[dict[str, Any]] = []
_counter = 1001
for _cat, _items in CATEGORIES.items():
    for _name, _price in _items:
        SKU_CATALOG.append({"SKU_Code": f"SKU-{_counter}", "Category": _cat, "Name": _name, "Unit_Price": _price})
        _counter += 1

HEADER_ALIASES: dict[str, list[str]] = {
    "Transaction_ID": ["Transaction_ID", "Txn_ID", "Order ID", "Receipt No", "Invoice No"],
    "Store_ID": ["Store_ID", "Outlet_ID", "Shop Code", "Store Code", "Branch ID"],
    "Store_Name": ["Store_Name", "Outlet", "Branch", "Outlet Name", "Shop Name"],
    "Sale_Date": ["Sale_Date", "Date", "Transaction Date", "Order Date", "Txn Date"],
    "SKU_Code": ["SKU_Code", "SKU", "Item Code", "Product ID", "Barcode"],
    "Category": ["Category", "Dept", "Department", "Product Line"],
    "Quantity": ["Quantity", "Qty", "Units", "Sold Qty"],
    "Unit_Price": ["Unit_Price", "Price", "Selling Price", "Unit Rate"],
    "Discount": ["Discount", "Discount Amt", "Promo Deduction", "Disc"],
    "Reported_Sales": ["Reported_Sales", "Total Amount", "Net Sales", "Revenue", "Sales Amount"],
    "Remarks": ["Remarks", "Notes", "Txn Type"],
}
FIELD_ORDER = list(HEADER_ALIASES.keys())
SHEET_NAMES = ["Sales", "Transactions", "Weekly_Sales", "Sheet1", "POS Export"]
DAY_WEIGHTS = [0.12, 0.12, 0.13, 0.13, 0.15, 0.18, 0.17]  # Mon..Sun

# 12 anomaly stores; cross-store duplicate sources come from S001-S003 (lower IDs, kept "first")
ANOMALY_PLAN: dict[str, list[str]] = {
    "S004": ["R3", "R4", "R5", "R2"],
    "S009": ["R3", "R4", "R6", "R7"],
    "S015": ["R3", "R4", "R4", "R5"],
    "S018": ["R3x", "R4", "R6", "R2"],
    "S022": ["R3", "R4", "R5", "R7"],
    "S027": ["R3x", "R4", "R4", "R6"],
    "S031": ["R3", "R4", "R5", "R6", "R2"],
    "S036": ["R3x", "R4", "R5", "R7"],
    "S042": ["R3", "R4", "R6", "R2"],
    "S047": ["R3x", "R4", "R5", "R7"],
    "S053": ["R4", "R4", "R5", "R6", "R2"],
    "S058": ["R4", "R5", "R6", "R7"],
}
CSV_STORES = {"S012", "S026", "S044", "S053"}
DDMMYYYY_STORES = {"S007", "S033", "S049"}


def _slug(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", text).strip("_")


def generate_clean_rows(rng: random.Random, sid: str, sname: str, n_rows: int) -> list[dict[str, Any]]:
    """Generate clean, arithmetically consistent transaction rows for one store."""
    rows: list[dict[str, Any]] = []
    days = [PERIOD_START + timedelta(days=i) for i in range(7)]
    # Each store has a mild SKU preference profile so store-level mixes differ
    weights = [rng.uniform(0.5, 1.5) for _ in SKU_CATALOG]
    for i in range(1, n_rows + 1):
        sku = rng.choices(SKU_CATALOG, weights=weights, k=1)[0]
        qty = rng.choices([1, 2, 3, 4, 5, 6], weights=[38, 26, 16, 10, 6, 4], k=1)[0]
        price = sku["Unit_Price"]
        gross = round(qty * price, 2)
        disc = 0.0
        if rng.random() < 0.15:
            disc = round(gross * rng.choice([0.05, 0.10, 0.15, 0.20]), 2)
        remarks = None
        if rng.random() < 0.006:  # Legitimate tagged returns (must NOT trigger R6)
            qty = -qty
            disc = 0.0
            remarks = rng.choice(["Customer Return", "Refund", "Exchange - Return"])
        reported = round(qty * price - disc, 2)
        rows.append({
            "Transaction_ID": f"TXN-{sid}-{i:05d}",
            "Store_ID": sid,
            "Store_Name": sname,
            "Sale_Date": rng.choices(days, weights=DAY_WEIGHTS, k=1)[0],
            "SKU_Code": sku["SKU_Code"],
            "Category": sku["Category"],
            "Quantity": qty,
            "Unit_Price": price,
            "Discount": disc,
            "Reported_Sales": reported,
            "Remarks": remarks,
        })
    return rows


def _pick_clean_index(rng: random.Random, rows: list[dict[str, Any]], used: set[int]) -> int:
    while True:
        idx = rng.randrange(len(rows))
        r = rows[idx]
        if idx not in used and r["Remarks"] is None and r["Quantity"] > 0:
            used.add(idx)
            return idx


def inject_anomalies(
    rng: random.Random,
    sid: str,
    rows: list[dict[str, Any]],
    plan: list[str],
    source_pool: dict[str, list[dict[str, Any]]],
    r2_cycle: list[str],
) -> list[tuple[int, str, str]]:
    """Mutate/append rows in place; return list of (row_index, rule, detail)."""
    injected: list[tuple[int, str, str]] = []
    used: set[int] = set()
    r5_bad_dates = ["2026-11-31", "2026-02-30", "2026-13-05"]
    r5_out_dates = [date(2026, 11, 20), date(2026, 11, 30), date(2026, 12, 3), date(2026, 11, 16)]

    for rule in plan:
        if rule == "R3":
            src_idx = _pick_clean_index(rng, rows, used)
            dup = dict(rows[src_idx])
            rows.append(dup)
            used.add(len(rows) - 1)
            injected.append((len(rows) - 1, "R3", f"Intra-store duplicate of {dup['Transaction_ID']}"))
        elif rule == "R3x":
            src_sid = rng.choice(sorted(source_pool.keys()))
            src_row = dict(rng.choice([r for r in source_pool[src_sid][:200] if r["Remarks"] is None]))
            src_row["Store_ID"] = sid
            src_row["Store_Name"] = rows[0]["Store_Name"]
            rows.append(src_row)
            used.add(len(rows) - 1)
            injected.append((len(rows) - 1, "R3", f"Cross-store duplicate of {src_row['Transaction_ID']} from {src_sid}"))
        elif rule == "R4":
            idx = _pick_clean_index(rng, rows, used)
            delta = rng.choice([5.00, 10.00, 12.50, 20.00, 50.00, -8.00, -15.00])
            rows[idx]["Reported_Sales"] = round(rows[idx]["Reported_Sales"] + delta, 2)
            injected.append((idx, "R4", f"Reported_Sales shifted by {delta:+.2f}"))
        elif rule == "R5":
            idx = _pick_clean_index(rng, rows, used)
            if rng.random() < 0.5:
                bad = rng.choice(r5_bad_dates)
                rows[idx]["Sale_Date"] = bad
                injected.append((idx, "R5", f"Impossible calendar date '{bad}'"))
            else:
                out = rng.choice(r5_out_dates)
                rows[idx]["Sale_Date"] = out
                injected.append((idx, "R5", f"Out-of-period date {out.isoformat()}"))
        elif rule == "R6":
            idx = _pick_clean_index(rng, rows, used)
            r = rows[idx]
            if rng.random() < 0.55:
                r["Quantity"] = -abs(r["Quantity"])
                r["Discount"] = 0.0
                r["Reported_Sales"] = round(r["Quantity"] * r["Unit_Price"], 2)
                injected.append((idx, "R6", f"Unmarked negative quantity {r['Quantity']}"))
            else:
                r["Unit_Price"] = 0.0
                r["Discount"] = 0.0
                r["Reported_Sales"] = 0.0
                injected.append((idx, "R6", "Unit_Price set to $0.00 (giveaway)"))
        elif rule == "R7":
            idx = _pick_clean_index(rng, rows, used)
            r = rows[idx]
            factor = rng.choice([10.0, 0.1])
            r["Unit_Price"] = round(r["Unit_Price"] * factor, 2)
            r["Discount"] = 0.0
            r["Reported_Sales"] = round(r["Quantity"] * r["Unit_Price"], 2)
            injected.append((idx, "R7", f"Decimal-shift unit price x{factor:g} -> {r['Unit_Price']:.2f}"))
        elif rule == "R2":
            idx = _pick_clean_index(rng, rows, used)
            field = r2_cycle.pop(0)
            rows[idx][field] = None
            injected.append((idx, "R2", f"Blank critical field {field}"))
    return injected


def _cell_value(field: str, val: Any, ddmm: bool) -> Any:
    if field == "Sale_Date" and isinstance(val, date) and ddmm:
        return val.strftime("%d/%m/%Y")
    return val


def write_store_file(
    out_dir: Path,
    rng: random.Random,
    sid: str,
    sname: str,
    rows: list[dict[str, Any]],
    drop_fields: tuple[str, ...] = (),
    as_csv: bool | None = None,
) -> tuple[Path, int]:
    """Write a store workbook/CSV with randomized formatting; return (path, header_row_number)."""
    fields = [f for f in FIELD_ORDER if f not in drop_fields]
    # Shuffle the middle columns while keeping Transaction_ID near the front for realism
    middle = fields[1:]
    rng.shuffle(middle)
    fields = [fields[0]] + middle
    headers = [rng.choice(HEADER_ALIASES[f]) for f in fields]
    use_csv = (sid in CSV_STORES) if as_csv is None else as_csv
    ddmm = sid in DDMMYYYY_STORES

    banner: list[list[Any]] = []
    if not use_csv and rng.random() < 0.45:
        n_banner = rng.randint(1, 3)
        banner.append([f"{sname} ({sid}) — Weekly POS Sales Export"])
        if n_banner >= 2:
            banner.append([f"Period {PERIOD_START:%d %b %Y} to {PERIOD_END:%d %b %Y}"])
        if n_banner >= 3:
            banner.append([])
    header_row = len(banner) + 1

    style = rng.choice(["{sid}_{slug}_Weekly_Sales_{tag}", "{slug}_{sid}_sales_{tag}", "Weekly Report {sid} {slug}"])
    stem = style.format(sid=sid, slug=_slug(sname), tag=DATE_TAG)

    if use_csv:
        path = out_dir / f"{stem}.csv"
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.writer(fh)
            writer.writerow(headers)
            for r in rows:
                vals = []
                for f in fields:
                    v = r.get(f)
                    if isinstance(v, date):
                        v = v.isoformat()
                    vals.append("" if v is None else v)
                writer.writerow(vals)
        return path, header_row

    path = out_dir / f"{stem}.xlsx"
    wb = openpyxl.Workbook(write_only=True)
    sheet_name = rng.choice(SHEET_NAMES)
    if rng.random() < 0.25:  # Decoy notes tab placed first
        notes = wb.create_sheet("Notes")
        notes.append(["Prepared by store supervisor. Do not edit formulas."])
    ws = wb.create_sheet(sheet_name)
    for b in banner:
        ws.append(b)
    ws.append(headers)
    for r in rows:
        ws.append([_cell_value(f, r.get(f), ddmm) for f in fields])
    wb.save(path)
    return path, header_row


def generate_main_dataset(out_root: Path, seed: int) -> None:
    rng = random.Random(seed)
    roster = load_store_roster(PROJECT_ROOT / "config" / "master_store_roster.csv")
    input_dir = out_root / "input_stores"
    if input_dir.exists():
        shutil.rmtree(input_dir)
    input_dir.mkdir(parents=True, exist_ok=True)

    store_rows: dict[str, list[dict[str, Any]]] = {}
    for sid in sorted(roster):
        n = rng.randint(920, 1080)
        store_rows[sid] = generate_clean_rows(rng, sid, roster[sid]["Store_Name"], n)

    source_pool = {s: store_rows[s] for s in ("S001", "S002", "S003")}
    r2_cycle = ["Transaction_ID", "Sale_Date", "Quantity", "Unit_Price", "Reported_Sales"]

    ground_truth: list[dict[str, Any]] = []
    injected_by_store: dict[str, list[tuple[int, str, str]]] = {}
    for sid, plan in ANOMALY_PLAN.items():
        injected_by_store[sid] = inject_anomalies(rng, sid, store_rows[sid], plan, source_pool, r2_cycle)

    total_rows = 0
    for sid in sorted(roster):
        rows = store_rows[sid]
        path, header_row = write_store_file(input_dir, rng, sid, roster[sid]["Store_Name"], rows)
        total_rows += len(rows)
        for idx, rule, detail in injected_by_store.get(sid, []):
            ground_truth.append({
                "Store_ID": sid,
                "Source_File": path.name,
                "Original_Row_Num": header_row + 1 + idx,
                "Expected_Rule": rule,
                "Injected_Detail": detail,
            })

    ground_truth.sort(key=lambda g: (g["Store_ID"], g["Original_Row_Num"]))
    gt_path = out_root / "ground_truth_anomalies.csv"
    with open(gt_path, "w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=["Anomaly_ID", "Store_ID", "Source_File", "Original_Row_Num", "Expected_Rule", "Injected_Detail"])
        writer.writeheader()
        for i, g in enumerate(ground_truth, start=1):
            writer.writerow({"Anomaly_ID": f"GT-{i:03d}", **g})

    print(f"Generated {len(roster)} store files ({total_rows:,} rows) in {input_dir}")
    print(f"Seeded {len(ground_truth)} ground-truth anomalies across {len(ANOMALY_PLAN)} stores -> {gt_path}")


def generate_structural_demo(out_root: Path, seed: int) -> None:
    """Small companion scenario demonstrating R1 (missing column), R8 (qty outlier) and R9 (missing/empty)."""
    rng = random.Random(seed + 1)
    roster = load_store_roster(PROJECT_ROOT / "config" / "master_store_roster.csv")
    demo_dir = out_root / "demo_structural"
    if demo_dir.exists():
        shutil.rmtree(demo_dir)
    demo_dir.mkdir(parents=True, exist_ok=True)

    demo_sids = [f"S{i:03d}" for i in range(1, 7)]
    for sid in demo_sids:
        sname = roster[sid]["Store_Name"]
        rows = generate_clean_rows(rng, sid, sname, 120)
        if sid == "S002":  # R1: Reported_Sales column missing
            write_store_file(demo_dir, rng, sid, sname, rows, drop_fields=("Reported_Sales",), as_csv=False)
        elif sid == "S003":  # R8: barcode accidentally scanned into Quantity
            rows[10]["Quantity"] = 8888
            rows[10]["Reported_Sales"] = round(8888 * rows[10]["Unit_Price"] - rows[10]["Discount"], 2)
            write_store_file(demo_dir, rng, sid, sname, rows, as_csv=False)
        elif sid == "S004":  # R9: header-only empty workbook
            write_store_file(demo_dir, rng, sid, sname, [], as_csv=False)
        else:
            write_store_file(demo_dir, rng, sid, sname, rows, as_csv=False)
    print(f"Generated structural demo scenario ({len(demo_sids)} files; S007-S060 missing -> R9) in {demo_dir}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate synthetic 60-store weekly sales dataset.")
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--output", type=Path, default=PROJECT_ROOT / "sample_data")
    parser.add_argument("--demo-structural", action="store_true", help="Also generate the R1/R8/R9 demo folder.")
    args = parser.parse_args()

    generate_main_dataset(args.output, args.seed)
    if args.demo_structural:
        generate_structural_demo(args.output, args.seed)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
