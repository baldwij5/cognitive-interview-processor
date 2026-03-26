"""
build_pooled_dataset.py

Reads all review Excel files from output/reviews/, applies corrections
from reviewer notes and missed items, and produces a single pooled dataset.

Usage (from project root):
    python scripts/build_pooled_dataset.py

Inputs:
    output/reviews/review_*.xlsx  (all reviewed interview files)

Outputs:
    output/pooled_cognitive_interview_data.xlsx
    output/analysis/pooled_data.json (intermediate, used by other scripts)
"""

import json
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
REVIEWS_DIR = PROJECT_ROOT / "output" / "reviews"
ANALYSIS_DIR = PROJECT_ROOT / "output" / "analysis"
ANALYSIS_DIR.mkdir(parents=True, exist_ok=True)

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)


# =========================================================================
# CONFIGURATION — Update these to match your run order and schema versions
# =========================================================================

# Map transcript IDs to their run order
RUN_ORDER = {
    "plPW1Zf1": 1,
    "tN9tpbDh": 2,
    "YTQr8m03": 3,
    "osM58QEC": 4,
    "x9bgu10a": 5,
    "kUajyL5y": 6,
    "l69qvxki": 7,
    "5W3JUqT9": 8,
    "BLvH1EWE": 9,
    "9fFlTnya": 10,
    "tVdkfpiF": 11,
}

# Map run numbers to schema versions used
SCHEMA_BY_RUN = {
    1: "1.0", 2: "1.0", 3: "1.1", 4: "1.2", 5: "1.3",
    6: "1.4", 7: "1.4", 8: "1.5", 9: "1.5", 10: "1.5", 11: "1.5",
}

# Manual corrections for items the auto-parser doesn't catch.
# Key: (transcript_id, claude_item_id) -> fields to override
MANUAL_CORRECTIONS = {
    ("YTQr8m03", "VIG_PADHOC2"): {"item_id_corrected": "VIG_P5", "parent_corrected": "VIGNETTE", "item_type_corrected": "probe"},
    ("YTQr8m03", "VIG_PADHOC3"): {"item_id_corrected": "NC5_P2", "parent_corrected": "Q-NC5", "item_type_corrected": "probe"},
    ("YTQr8m03", "VIGNETTE"): {"item_id_corrected": "VIGNETTE"},
    ("YTQr8m03", "VIG_PADHOC1"): {"item_id_corrected": "VIG_PADHOC1"},
    ("l69qvxki", "VIG_P6"): {"item_id_corrected": "Q-C3", "parent_corrected": "", "item_type_corrected": "question"},
    ("l69qvxki", "VIG_P1"): {"item_id_corrected": "Q1b_PADHOC", "parent_corrected": "Q1b", "item_type_corrected": "probe"},
    ("tVdkfpiF", "VIG_P6"): {"item_id_corrected": "Q-C3", "parent_corrected": "", "item_type_corrected": "question"},
    ("9fFlTnya", "Q2b"): {"item_id_corrected": "Q2b_DUPLICATE", "item_type_corrected": "question"},
    ("9fFlTnya", "Q1b"): {"item_id_corrected": "VIG_PADHOC", "parent_corrected": "VIGNETTE", "item_type_corrected": "probe"},
    ("9fFlTnya", "Q1b_PADHOC2"): {"item_id_corrected": "Q1b_PADHOC", "parent_corrected": "Q1b", "item_type_corrected": "probe"},
    ("BLvH1EWE", "Q1_PADHOC1"): {"item_id_corrected": "Q1", "parent_corrected": "", "item_type_corrected": "question"},
    ("BLvH1EWE", "Q11_PADHOC3"): {"item_id_corrected": "Q3b_PADHOC", "parent_corrected": "Q3b", "item_type_corrected": "probe"},
    ("5W3JUqT9", "NC2_P1"): {"item_id_corrected": "Q8_PADHOC", "parent_corrected": "Q8", "item_type_corrected": "probe"},
    ("5W3JUqT9", "VIG_PADHOC3"): {"item_id_corrected": "Q3b_PADHOC", "parent_corrected": "Q3b", "item_type_corrected": "probe"},
    ("5W3JUqT9", "VIG_PADHOC4"): {"item_id_corrected": "Q3b_PADHOC", "parent_corrected": "Q3b", "item_type_corrected": "probe"},
    ("5W3JUqT9", "VIG_PADHOC5"): {"item_id_corrected": "Q3b_PADHOC", "parent_corrected": "Q3b", "item_type_corrected": "probe"},
    ("kUajyL5y", "Q2b"): {"item_id_corrected": "Q2c", "parent_corrected": "", "item_type_corrected": "question"},
    ("kUajyL5y", "Q2c"): {"item_id_corrected": "Q2c_PADHOC", "parent_corrected": "Q2c", "item_type_corrected": "probe"},
    ("x9bgu10a", "Q2c_PADHOC16"): {"item_id_corrected": "Q2c_PADHOC16", "parent_corrected": "Q2c", "item_type_corrected": "probe"},
}


# =========================================================================
# MAIN LOGIC
# =========================================================================

def extract_transcript_id(filename):
    """Extract transcript ID from review filename."""
    name = filename.replace("review_", "")
    name = name.split("_refined")[0].split("_processed")[0]
    return name


def auto_correct_from_notes(item_id, item_type, parent, reviewer_notes):
    """Try to extract corrected classification from reviewer notes."""
    notes = str(reviewer_notes).lower().strip()
    corrected = {"item_id": item_id, "item_type": str(item_type), "parent": parent}

    known_qids = [
        "Q-NC5", "Q-NC4", "Q-NC3", "Q-NC2", "Q-NC1", "Q-C5a", "Q-C4", "Q-C3", "Q-C2", "Q-C1",
        "Q11", "Q10", "Q9", "Q8", "Q7b", "Q7", "Q6", "Q5b", "Q5a",
        "Q4", "Q3b", "Q3", "Q2g", "Q2f", "Q2e", "Q2d", "Q2c", "Q2b", "Q2a",
        "Q1c", "Q1b", "Q1",
    ]

    if notes.startswith(("this is ", "this ia ", "this would be")):
        for qid in known_qids:
            if qid.lower() in notes:
                corrected["item_id"] = qid
                if "probe" in notes:
                    corrected["item_type"] = "probe"
                    corrected["parent"] = qid
                break
        if "q2c probe" in notes or "q2c_p" in notes:
            corrected["item_type"] = "probe"
            corrected["item_id"] = "Q2c_CORRECTED"
            corrected["parent"] = "Q2c"
    elif "q2b" in notes and item_id != "Q2b":
        corrected["item_id"] = "Q2b"
        corrected["item_type"] = "question"
        corrected["parent"] = ""
    elif "q2c" in notes and "probe" in notes:
        corrected["item_type"] = "probe"
        corrected["item_id"] = "Q2c_CORRECTED"
        corrected["parent"] = "Q2c"
    elif "q1b" in notes or ("q1" in notes and "q11" not in notes and "q10" not in notes):
        target = "Q1b" if "q1b" in notes else "Q1"
        if "probe" in notes or "adhoc" in notes or "after" in notes:
            corrected["item_type"] = "probe"
            corrected["parent"] = target
            corrected["item_id"] = f"{target}_CORRECTED"
        else:
            corrected["item_id"] = target
    elif "q11" in notes:
        corrected["item_type"] = "probe"
        corrected["item_id"] = "Q11_CORRECTED"
        corrected["parent"] = "Q11"

    return corrected


def process_review_file(filepath):
    """Process one review Excel file into pooled rows."""
    filename = os.path.basename(filepath)
    tid = extract_transcript_id(filename)
    run_num = RUN_ORDER.get(tid, 0)

    wb = load_workbook(filepath)
    ws = wb["Review"]
    rows = []

    for row in ws.iter_rows(min_row=2, values_only=False):
        item_type = row[1].value
        if item_type is None:
            continue

        item_id = str(row[2].value or "")
        parent = str(row[3].value or "")
        track = str(row[4].value or "")
        section = str(row[5].value or "")
        guide_text = str(row[6].value or "")
        transcript_text = str(row[7].value or "")
        respondent_answer = str(row[8].value or "")
        confidence = str(row[9].value or "")
        claude_notes = str(row[10].value or "")
        correct_val = str(row[11].value or "").strip().upper()
        reviewer_notes = str(row[12].value or "")

        is_correct = correct_val in ("Y", "YES")
        is_incorrect = correct_val in ("N", "NO")

        if is_correct:
            source = "claude_correct"
            corrected = {"item_id": item_id, "item_type": str(item_type), "parent": parent}
        elif is_incorrect:
            source = "claude_corrected"
            corrected = auto_correct_from_notes(item_id, item_type, parent, reviewer_notes)
        else:
            source = "blank"
            corrected = {"item_id": item_id, "item_type": str(item_type), "parent": parent}

        rows.append({
            "transcript_id": tid,
            "run_number": run_num,
            "source": source,
            "item_type_claude": str(item_type),
            "item_id_claude": item_id,
            "parent_claude": parent,
            "item_type_corrected": corrected["item_type"],
            "item_id_corrected": corrected["item_id"],
            "parent_corrected": corrected["parent"],
            "track": track,
            "section": section,
            "guide_text": guide_text,
            "transcript_text": transcript_text,
            "respondent_answer": respondent_answer,
            "confidence": confidence,
            "claude_notes": claude_notes,
            "correct": correct_val,
            "reviewer_notes": reviewer_notes,
        })

    # Missed items
    if "Missed Items" in wb.sheetnames:
        ws_m = wb["Missed Items"]
        for row in ws_m.iter_rows(min_row=2, max_row=31, values_only=False):
            m_type = row[1].value
            if not m_type or not str(m_type).strip():
                continue
            rows.append({
                "transcript_id": tid,
                "run_number": run_num,
                "source": "missed",
                "item_type_claude": "",
                "item_id_claude": "",
                "parent_claude": "",
                "item_type_corrected": str(m_type).strip(),
                "item_id_corrected": str(row[2].value or "").strip(),
                "parent_corrected": str(row[3].value or "").strip(),
                "track": "",
                "section": "",
                "guide_text": "",
                "transcript_text": str(row[4].value or ""),
                "respondent_answer": str(row[5].value or ""),
                "confidence": "",
                "claude_notes": "",
                "correct": "MISSED",
                "reviewer_notes": str(row[6].value or ""),
            })

    return rows


def apply_manual_corrections(all_rows):
    """Apply manual corrections for items the auto-parser missed."""
    applied = 0
    for row in all_rows:
        if row["source"] != "claude_corrected":
            continue
        key = (row["transcript_id"], row["item_id_claude"])
        if key in MANUAL_CORRECTIONS:
            for field, val in MANUAL_CORRECTIONS[key].items():
                row[field] = val
            applied += 1
    return applied


def build_excel(all_rows):
    """Build the pooled Excel workbook."""
    wb = Workbook()
    hf = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    hfill = PatternFill("solid", fgColor="2F5496")
    wrap = Alignment(wrap_text=True, vertical="top")
    tb = Border(left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))
    source_fills = {
        "claude_correct": PatternFill("solid", fgColor="C6EFCE"),
        "claude_corrected": PatternFill("solid", fgColor="FFF2CC"),
        "missed": PatternFill("solid", fgColor="FFC7CE"),
        "blank": PatternFill("solid", fgColor="D9D9D9"),
    }

    # Sheet 1: Pooled Data
    ws = wb.active
    ws.title = "Pooled Data"
    headers = ["Row", "Transcript ID", "Run #", "Source",
               "Item Type (corrected)", "Item ID (corrected)", "Parent (corrected)",
               "Item Type (Claude)", "Item ID (Claude)", "Parent (Claude)",
               "Track", "Section", "Transcript Text", "Respondent Answer",
               "Confidence", "Reviewer Notes"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb

    sorted_rows = sorted(all_rows, key=lambda x: (x["run_number"], x.get("item_id_corrected", "")))
    for ri, item in enumerate(sorted_rows, 2):
        vals = [ri-1, item["transcript_id"], item["run_number"], item["source"],
                item["item_type_corrected"], item["item_id_corrected"], item["parent_corrected"],
                item["item_type_claude"], item["item_id_claude"], item["parent_claude"],
                item["track"], item["section"], item["transcript_text"], item["respondent_answer"],
                item["confidence"], item["reviewer_notes"]]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = tb; c.alignment = wrap
            if ci == 4:
                c.fill = source_fills.get(str(val), PatternFill())

    for i, w in enumerate([5,14,6,16,14,20,16,14,20,16,6,25,45,45,10,35], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(sorted_rows)+1}"

    # Sheet 2: Question Coverage
    ws2 = wb.create_sheet("Question Coverage")

    def get_base_question(item):
        if item["item_type_corrected"] == "question":
            qid = item["item_id_corrected"]
            return qid.split("_")[0] if "_DUPLICATE" in qid or "_CORRECTED" in qid else qid
        else:
            p = item["parent_corrected"]
            return p.split("_")[0] if p else ""

    q_by_t = defaultdict(set); q_total = Counter(); q_q = Counter(); q_p = Counter()
    for item in all_rows:
        if item["source"] == "blank":
            continue
        bq = get_base_question(item)
        if not bq:
            continue
        q_by_t[bq].add(item["transcript_id"])
        q_total[bq] += 1
        if item["item_type_corrected"] == "question":
            q_q[bq] += 1
        else:
            q_p[bq] += 1

    guide_order = [
        "Q1","Q1b","Q1c","Q2a","Q2b","Q2c","Q2d","Q2e","Q2f","Q2g",
        "Q3","Q3b","Q4","Q5a","Q5b","Q6","VIGNETTE","Q7","Q7b","Q8","Q9","Q10","Q11",
        "Q-NC1","Q-NC2","Q-NC3a","Q-NC3b","Q-NC3c","Q-NC3d","Q-NC3e","Q-NC4","Q-NC5",
        "Q-C1","Q-C2","Q-C3","Q-C4","Q-C5a","DEMOGRAPHICS","MC1","MC2","FINAL",
    ]
    extra = sorted(set(q_by_t.keys()) - set(guide_order))
    n_interviews = len(set(item["transcript_id"] for item in all_rows))

    ch = ["Question ID", "# Transcripts", f"Coverage (of {n_interviews})", "# Items Total",
          "# as Question", "# as Probe", "Transcripts"]
    for ci, h in enumerate(ch, 1):
        c = ws2.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb
    ri = 2
    for qid in guide_order + extra:
        nt = len(q_by_t.get(qid, set()))
        vals = [qid, nt, f"{nt}/{n_interviews}", q_total.get(qid,0), q_q.get(qid,0),
                q_p.get(qid,0), ", ".join(sorted(q_by_t.get(qid, set())))]
        for ci, val in enumerate(vals, 1):
            c = ws2.cell(row=ri, column=ci, value=val)
            c.border = tb; c.alignment = wrap
            if ci == 3:
                if nt == 0: c.fill = PatternFill("solid", fgColor="FFC7CE")
                elif nt < 3: c.fill = PatternFill("solid", fgColor="FFF2CC")
                else: c.fill = PatternFill("solid", fgColor="C6EFCE")
        ri += 1
    for i, w in enumerate([14,14,14,12,12,12,60], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"

    # Sheet 3: Agreement by Run
    ws3 = wb.create_sheet("Agreement by Run")
    run_stats = defaultdict(lambda: {"correct":0, "incorrect":0, "missed":0, "blank":0})
    tid_by_run = {}
    for item in all_rows:
        rn = item["run_number"]
        tid_by_run[rn] = item["transcript_id"]
        s = item["source"]
        if s == "claude_correct": run_stats[rn]["correct"] += 1
        elif s == "claude_corrected": run_stats[rn]["incorrect"] += 1
        elif s == "missed": run_stats[rn]["missed"] += 1
        elif s == "blank": run_stats[rn]["blank"] += 1

    ah = ["Run #", "Transcript", "Schema", "Correct", "Incorrect", "Missed", "Total", "Agreement %"]
    for ci, h in enumerate(ah, 1):
        c = ws3.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb
    for rn in sorted(run_stats.keys()):
        if rn == 0: continue
        r = run_stats[rn]
        d = r["correct"] + r["incorrect"] + r["missed"]
        pct = r["correct"] / d * 100 if d else 0
        vals = [rn, tid_by_run.get(rn,""), SCHEMA_BY_RUN.get(rn,""),
                r["correct"], r["incorrect"], r["missed"], d, f"{pct:.1f}%"]
        for ci, val in enumerate(vals, 1):
            c = ws3.cell(row=rn+1, column=ci, value=val)
            c.border = tb; c.alignment = wrap
    for i, w in enumerate([6,18,8,10,10,8,8,12], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    return wb


def main():
    files = sorted(REVIEWS_DIR.glob("review_*.xlsx"))
    if not files:
        print(f"ERROR: No review files found in {REVIEWS_DIR}")
        print("Place your reviewed Excel files there first.")
        sys.exit(1)

    print(f"Found {len(files)} review files in {REVIEWS_DIR}")

    all_rows = []
    for filepath in files:
        rows = process_review_file(str(filepath))
        tid = extract_transcript_id(filepath.name)
        print(f"  {tid}: {len(rows)} items")
        all_rows.extend(rows)

    n_corrected = apply_manual_corrections(all_rows)
    print(f"\nApplied {n_corrected} manual corrections")

    # Summary
    sources = Counter(r["source"] for r in all_rows)
    total_scored = sources["claude_correct"] + sources["claude_corrected"] + sources["missed"]
    pct = sources["claude_correct"] / total_scored * 100 if total_scored else 0
    print(f"\nPooled dataset: {len(all_rows)} total items")
    print(f"  Correct: {sources['claude_correct']}")
    print(f"  Corrected: {sources['claude_corrected']}")
    print(f"  Missed: {sources['missed']}")
    print(f"  Blank: {sources['blank']}")
    print(f"  Overall agreement: {pct:.1f}%")

    # Save JSON (used by other scripts)
    json_path = ANALYSIS_DIR / "pooled_data.json"
    with open(json_path, "w") as f:
        json.dump(all_rows, f, indent=2)
    print(f"\nSaved: {json_path}")

    # Save Excel
    wb = build_excel(all_rows)
    excel_path = PROJECT_ROOT / "output" / "pooled_cognitive_interview_data.xlsx"
    try:
        wb.save(str(excel_path))
    except PermissionError:
        alt = str(excel_path).replace('.xlsx', '_new.xlsx')
        print(f"  WARNING: Cannot write to {excel_path} (file may be open). Saving to {alt}")
        wb.save(alt)
    print(f"Saved: {excel_path}")


if __name__ == "__main__":
    main()
