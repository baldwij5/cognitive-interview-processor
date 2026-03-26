"""
score_agreement.py

Reads a reviewed Excel file, calculates inter-coder agreement including
missed items, updates the Agreement sheet, and tracks results over time.

Agreement formula:  correct / (correct + incorrect + missed)

Usage (from project root):
    python scripts/score_agreement.py output/reviews/review_interview001_20260308_1430.xlsx
"""

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
TRACKING_FILE = PROJECT_ROOT / "output" / "tracking" / "agreement_tracking.json"

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)


def count_missed_items(wb) -> int:
    if "Missed Items" not in wb.sheetnames:
        return 0
    ws_missed = wb["Missed Items"]
    missed = 0
    for row in ws_missed.iter_rows(min_row=2, max_row=31, values_only=False):
        item_type_cell = row[1]
        if item_type_cell.value and str(item_type_cell.value).strip():
            missed += 1
    return missed


def score_excel(filepath: str):
    wb = load_workbook(filepath)
    ws = wb["Review"]

    total = 0
    correct = 0
    incorrect = 0
    blank = 0
    by_type = {"question": {"total": 0, "correct": 0}, "probe": {"total": 0, "correct": 0}}
    by_confidence = {"high": {"total": 0, "correct": 0}, "medium": {"total": 0, "correct": 0}, "low": {"total": 0, "correct": 0}}

    for row in ws.iter_rows(min_row=2, values_only=False):
        item_type_cell = row[1]
        confidence_cell = row[9]
        correct_cell = row[11]

        if item_type_cell.value is None:
            continue

        val = str(correct_cell.value or "").strip().upper()
        item_type = str(item_type_cell.value or "").strip().lower()
        confidence = str(confidence_cell.value or "").strip().lower()

        if val == "":
            blank += 1
            continue

        total += 1
        is_correct = val in ("Y", "YES", "1", "TRUE")

        if is_correct:
            correct += 1
        else:
            incorrect += 1

        if item_type in by_type:
            by_type[item_type]["total"] += 1
            if is_correct:
                by_type[item_type]["correct"] += 1

        if confidence in by_confidence:
            by_confidence[confidence]["total"] += 1
            if is_correct:
                by_confidence[confidence]["correct"] += 1

    if blank > 0:
        print(f"NOTE: {blank} rows have no Correct? value yet (skipped).")

    if total == 0:
        print("ERROR: No reviewed rows found. Fill in the 'Correct? (Y/N)' column first.")
        sys.exit(1)

    missed = count_missed_items(wb)
    denominator = correct + incorrect + missed
    agreement_pct = (correct / denominator) * 100 if denominator > 0 else 0

    # Update Agreement sheet
    ws3 = wb["Agreement"]
    ws3.cell(row=6, column=2, value=total)
    ws3.cell(row=7, column=2, value=correct)
    ws3.cell(row=8, column=2, value=incorrect)
    ws3.cell(row=9, column=2, value=missed)
    pct_cell = ws3.cell(row=10, column=2, value=f"{agreement_pct:.1f}%")
    pct_cell.font = Font(name="Arial", bold=True, size=16)
    if agreement_pct >= 90:
        pct_cell.fill = PatternFill("solid", fgColor="C6EFCE")
    elif agreement_pct >= 70:
        pct_cell.fill = PatternFill("solid", fgColor="FFF2CC")
    else:
        pct_cell.fill = PatternFill("solid", fgColor="FFC7CE")

    ws3.cell(row=12, column=1, value="Breakdown by Type").font = Font(name="Arial", bold=True, size=12)
    ws3.cell(row=13, column=1, value="Questions:")
    q = by_type["question"]
    ws3.cell(row=13, column=2, value=f"{q['correct']}/{q['total']} ({(q['correct']/q['total']*100) if q['total'] else 0:.1f}%)")
    ws3.cell(row=14, column=1, value="Probes:")
    p = by_type["probe"]
    ws3.cell(row=14, column=2, value=f"{p['correct']}/{p['total']} ({(p['correct']/p['total']*100) if p['total'] else 0:.1f}%)")

    ws3.cell(row=16, column=1, value="Breakdown by Confidence").font = Font(name="Arial", bold=True, size=12)
    row_idx = 17
    for level in ["high", "medium", "low"]:
        c = by_confidence[level]
        pct = (c["correct"] / c["total"] * 100) if c["total"] else 0
        ws3.cell(row=row_idx, column=1, value=f"{level.title()} confidence:")
        ws3.cell(row=row_idx, column=2, value=f"{c['correct']}/{c['total']} ({pct:.1f}%)")
        row_idx += 1

    ws3.cell(row=21, column=1, value="Error Analysis").font = Font(name="Arial", bold=True, size=12)
    ws3.cell(row=22, column=1, value="Misclassified (N on Review):")
    ws3.cell(row=22, column=2, value=incorrect)
    ws3.cell(row=23, column=1, value="Missed (from Missed Items):")
    ws3.cell(row=23, column=2, value=missed)
    total_errors = incorrect + missed
    ws3.cell(row=24, column=1, value="Total errors:")
    ws3.cell(row=24, column=2, value=total_errors)
    if total_errors > 0:
        ws3.cell(row=25, column=1, value="Misclassified share of errors:")
        ws3.cell(row=25, column=2, value=f"{(incorrect/total_errors*100):.0f}%")
        ws3.cell(row=26, column=1, value="Missed share of errors:")
        ws3.cell(row=26, column=2, value=f"{(missed/total_errors*100):.0f}%")

    wb.save(filepath)
    print(f"Agreement sheet updated in: {filepath}")

    print(f"\n{'='*50}")
    print(f"AGREEMENT RESULTS")
    print(f"{'='*50}")
    print(f"Total reviewed:  {total}")
    print(f"Correct:         {correct}")
    print(f"Incorrect:       {incorrect}")
    print(f"Missed:          {missed}")
    print(f"{'='*50}")
    print(f"Agreement:       {agreement_pct:.1f}%")
    print(f"  (= {correct} / ({correct} + {incorrect} + {missed}))")
    print(f"{'='*50}")
    print(f"Questions: {q['correct']}/{q['total']}")
    print(f"Probes:    {p['correct']}/{p['total']}")

    # Read schema metadata from Summary sheet
    schema_version = "unknown"
    run_number = 0
    snapshot_name = ""
    if "Summary" in wb.sheetnames:
        ws_sum = wb["Summary"]
        for row in ws_sum.iter_rows(min_row=1, max_row=10, values_only=False):
            label = str(row[0].value or "")
            val = str(row[1].value or "") if len(row) > 1 and row[1].value else ""
            if label.startswith("Schema version:"):
                schema_version = label.replace("Schema version:", "").strip()
            if label.startswith("Run number:"):
                try:
                    run_number = int(label.replace("Run number:", "").strip())
                except ValueError:
                    pass
            if label.startswith("Schema snapshot:"):
                snapshot_name = label.replace("Schema snapshot:", "").strip()

    update_tracking(filepath, total, correct, incorrect, missed, agreement_pct,
                    schema_version=schema_version, run_number=run_number,
                    snapshot_name=snapshot_name)
    return agreement_pct


def update_tracking(filepath: str, total: int, correct: int, incorrect: int,
                    missed: int, pct: float, schema_version: str = "unknown",
                    run_number: int = 0, snapshot_name: str = ""):
    TRACKING_FILE.parent.mkdir(parents=True, exist_ok=True)

    if TRACKING_FILE.exists():
        with open(TRACKING_FILE, "r") as f:
            tracking = json.load(f)
    else:
        tracking = {"runs": []}

    tracking["runs"].append({
        "timestamp": datetime.now().isoformat(),
        "file": str(filepath),
        "run_number": run_number,
        "schema_version": schema_version,
        "schema_snapshot": snapshot_name,
        "total": total,
        "correct": correct,
        "incorrect": incorrect,
        "missed": missed,
        "agreement_pct": round(pct, 1),
    })

    with open(TRACKING_FILE, "w") as f:
        json.dump(tracking, f, indent=2)

    print(f"\nTracking log updated: {TRACKING_FILE}")
    print(f"Total runs tracked: {len(tracking['runs'])}")

    if len(tracking["runs"]) >= 2:
        prev = tracking["runs"][-2]["agreement_pct"]
        delta = pct - prev
        direction = "up" if delta > 0 else "down" if delta < 0 else "unchanged"
        print(f"Change from last run: {delta:+.1f}% ({direction})")


def main():
    parser = argparse.ArgumentParser(description="Calculate inter-coder agreement from a reviewed Excel file.")
    parser.add_argument("excel_file", help="Path to the reviewed Excel file")
    args = parser.parse_args()

    if not Path(args.excel_file).exists():
        print(f"ERROR: File not found: {args.excel_file}")
        sys.exit(1)

    score_excel(args.excel_file)


if __name__ == "__main__":
    main()
