"""
classify_tourangeau.py

Classifies all probes into Tourangeau's 4-stage cognitive response model:
  Comprehension, Retrieval/Recall, Judgment, Response

Uses schema probe_type labels for guide probes and keyword-based content
matching for ad-hoc probes. Conservatively leaves ambiguous items as
'Unclassified' for manual review.

Usage (from project root):
    python scripts/classify_tourangeau.py

Inputs:
    output/analysis/pooled_data.json     (from build_pooled_dataset.py)
    config/schema.json                    (for probe_type labels)

Outputs:
    output/analysis/tourangeau_classified.json
    output/tourangeau_analysis.xlsx
"""

import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
POOLED_JSON = PROJECT_ROOT / "output" / "analysis" / "pooled_data.json"
SCHEMA_FILE = PROJECT_ROOT / "config" / "schema.json"
ANALYSIS_DIR = PROJECT_ROOT / "output" / "analysis"
ANALYSIS_DIR.mkdir(parents=True, exist_ok=True)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)


# =========================================================================
# CONFIGURATION
# =========================================================================

# Mapping from schema probe_type labels to Tourangeau stages
TOURANGEAU_MAP = {
    "Comprehension": "Comprehension",
    "Think Aloud": "Retrieval/Recall",
    "Paraphrase": "Comprehension",
    "Response": "Response",
    "Confidence Judgment": "Judgment",
}

# Key terms for matching
KEY_TERMS = {
    "AI / Artificial Intelligence": [
        "ai", "artificial intelligence", "chatgpt", "chatbot", "siri", "alexa",
        "ai tool", "ai-assisted", "robot", "terminator", "machine learning",
    ],
    "Government Programs": [
        "government program", "government assistance", "government benefit",
        "snap", "medicaid", "tanf", "wic", "ssi", "ssdi", "chip",
        "section 8", "housing assistance", "energy assistance", "liheap",
        "public assistance", "food stamps", "unemployment insurance",
        "public housing", "heap", "dss",
    ],
    "Welfare": ["welfare"],
    "Nonprofit": ["nonprofit", "non-profit", "non profit"],
    "Encrypted Database": [
        "encrypt", "encrypted database", "secure", "security",
        "personal information", "personal data",
    ],
    "Caseworker": [
        "caseworker", "case worker", "government worker", "bureaucrat", "program worker",
    ],
    "Recertify": ["recertif", "recertify", "recertification", "renewal", "renew"],
}

# Keyword patterns for auto-classifying ad-hoc probes
COMPREHENSION_PATTERNS = [
    r"what does .* mean", r"what do you (understand|think) (by|of|about)",
    r"what did you (understand|picture|imagine)", r"in your own words",
    r"can you (paraphrase|describe what)",
    r"what (is|are) .*(ai|artificial|nonprofit|welfare|encrypt|caseworker|government)",
    r"what comes to mind when", r"what do you (mean|think) (when|by|about)",
    r"how would you define", r"what kind of (organization|person|tool)",
    r"does .* mean .* to you", r"do you consider",
    r"were .* (clear|confusing|unfamiliar)", r"what did you think .* meant",
]

RETRIEVAL_PATTERNS = [
    r"tell me (about|more about|a bit about)",
    r"can you (tell me|walk me|describe|explain)",
    r"how did you (find out|go about|apply|get|navigate|hear)",
    r"what (happened|was that like|was your experience)",
    r"do you remember", r"have you (ever|used|tried)",
    r"did you (have|apply|use|find|know|get|experience)",
    r"was there (any|a time|anything)",
    r"were you (able|communicat|using|homeless|on)",
    r"which (one|program) (was|had|did)",
    r"and (then |so )?(what|how|when|where|did|were|was)",
    r"is that (right|when|where|correct|how)",
    r"so (you|at the time|then|that|when|what)",
    r"between .* which", r"and .* what about",
    r"anything (else|more) .*(share|add|mention|say)",
    r"for (example|instance)",
]

JUDGMENT_PATTERNS = [
    r"how did you decide",
    r"why (did you|is that|would you|do you think)",
    r"what (influenced|made you|was the main)",
    r"how (likely|willing|confident|risky|comfortable|concerned)",
    r"would you (be willing|trust|use|prefer|say)",
    r"do you think (that|it|ai|the)",
    r"if .* would (you|that)",
    r"what would (make you|be|it take)",
    r"how much .* (trust|save|time|risk)",
    r"would there be a difference",
    r"which (method|program) would",
]

RESPONSE_PATTERNS = [
    r"how (easy|difficult|hard|do you feel|did that make you feel)",
    r"(was|were) .* (easy|difficult|hard|confusing|comfortable|uncomfortable)",
    r"how (did|does) (that|it|this) (feel|make you)",
    r"are you (concerned|worried|scared|nervous)",
    r"did (that|it|this) (change|affect|bother|surprise)",
    r"what (concerns|worries) you",
    r"how did you feel (about|when)",
]


# =========================================================================
# CLASSIFICATION LOGIC
# =========================================================================

def classify_probe(transcript_text):
    """Classify an ad-hoc probe based on its transcript text content."""
    text = str(transcript_text).lower().strip()

    if not text or text in ("none", "nan") or len(text) < 5:
        return "Unclassified", "too_short"

    scores = {"Comprehension": 0, "Retrieval/Recall": 0, "Judgment": 0, "Response": 0}
    matched = {"Comprehension": [], "Retrieval/Recall": [], "Judgment": [], "Response": []}

    for pattern in COMPREHENSION_PATTERNS:
        if re.search(pattern, text):
            scores["Comprehension"] += 1
            matched["Comprehension"].append(pattern)

    for pattern in RETRIEVAL_PATTERNS:
        if re.search(pattern, text):
            scores["Retrieval/Recall"] += 1
            matched["Retrieval/Recall"].append(pattern)

    for pattern in JUDGMENT_PATTERNS:
        if re.search(pattern, text):
            scores["Judgment"] += 1
            matched["Judgment"].append(pattern)

    for pattern in RESPONSE_PATTERNS:
        if re.search(pattern, text):
            scores["Response"] += 1
            matched["Response"].append(pattern)

    total = sum(scores.values())
    if total == 0:
        return "Unclassified", "no_match"

    max_score = max(scores.values())
    winners = [s for s, sc in scores.items() if sc == max_score]

    if len(winners) == 1:
        winner = winners[0]
        if max_score == 1 and total > 1:
            return "Unclassified", f"ambiguous:{'/'.join(winners)}"
        return winner, f"matched:{matched[winner][0]}"
    else:
        return "Unclassified", f"tie:{'/'.join(winners)}"


def load_probe_types(schema_path):
    """Load probe_type labels from schema."""
    with open(schema_path) as f:
        schema = json.load(f)
    lookup = {}
    for section in schema["sections"]:
        for q in section["questions"]:
            for probe in q.get("cognitive_probes", []):
                lookup[probe["probe_id"]] = probe["probe_type"]
    return lookup


# =========================================================================
# MAIN
# =========================================================================

def main():
    if not POOLED_JSON.exists():
        print(f"ERROR: {POOLED_JSON} not found. Run build_pooled_dataset.py first.")
        sys.exit(1)

    with open(POOLED_JSON) as f:
        data = json.load(f)

    probe_types = load_probe_types(SCHEMA_FILE)
    print(f"Loaded {len(probe_types)} probe types from schema")

    # Classify each item
    results = []
    before = Counter()
    after = Counter()

    for item in data:
        if item["source"] == "blank":
            continue

        cid = item["item_id_corrected"]
        ctype = item["item_type_corrected"]
        pt = probe_types.get(cid) or probe_types.get(item.get("item_id_claude", ""))
        is_adhoc = any(x in cid for x in ("PADHOC", "ADHOC", "CORRECTED"))

        if ctype == "question":
            orig = "N/A (question)"; classified = orig; method = "question"
        elif pt and pt in TOURANGEAU_MAP:
            orig = TOURANGEAU_MAP[pt]; classified = orig; method = f"schema:{pt}"
        else:
            orig = "Unclassified"
            classified, method = classify_probe(item.get("transcript_text", ""))

        before[orig] += 1
        after[classified] += 1

        # Match key terms
        combined = (str(item.get("transcript_text","")) + " " +
                    str(item.get("respondent_answer","")) + " " +
                    str(item.get("guide_text",""))).lower()
        matched_terms = [k for k, kws in KEY_TERMS.items() if any(kw in combined for kw in kws)]

        results.append({
            **item,
            "is_adhoc": is_adhoc,
            "probe_type_original": pt or ("N/A" if ctype == "question" else "none (ad-hoc)"),
            "tourangeau_stage_original": orig,
            "tourangeau_stage_classified": classified,
            "classification_method": method,
            "matched_terms": "; ".join(matched_terms) if matched_terms else "",
            "needs_manual_review": "Yes" if classified == "Unclassified" else "No",
        })

    # Print summary
    print("\nBEFORE auto-classification:")
    for s in ["N/A (question)", "Comprehension", "Retrieval/Recall", "Judgment", "Response", "Unclassified"]:
        print(f"  {s}: {before.get(s, 0)}")
    print("\nAFTER auto-classification:")
    for s in ["N/A (question)", "Comprehension", "Retrieval/Recall", "Judgment", "Response", "Unclassified"]:
        print(f"  {s}: {after.get(s, 0)}")

    reclassified = sum(1 for r in results if r["tourangeau_stage_original"] != r["tourangeau_stage_classified"])
    still_unclassified = sum(1 for r in results if r["tourangeau_stage_classified"] == "Unclassified")
    print(f"\nReclassified: {reclassified} items")
    print(f"Still unclassified: {still_unclassified} items (need manual review)")

    # Save JSON
    json_path = ANALYSIS_DIR / "tourangeau_classified.json"
    with open(json_path, "w") as f:
        json.dump(results, f, indent=2)
    print(f"\nSaved: {json_path}")

    # Save term understanding data (used by extract_term_themes.py)
    term_data = defaultdict(list)
    for r in results:
        if r["source"] == "blank" or r["item_type_corrected"] != "probe":
            continue
        resp = str(r.get("respondent_answer", "")).strip()
        if not resp or resp.lower() in ("", "none", "nan"):
            continue
        combined = (str(r.get("transcript_text","")) + " " + resp).lower()
        for term_name, keywords in KEY_TERMS.items():
            if any(kw in combined for kw in keywords):
                term_data[term_name].append({
                    "transcript_id": r["transcript_id"],
                    "item_id": r["item_id_corrected"],
                    "parent": r["parent_corrected"],
                    "tourangeau_stage": r["tourangeau_stage_classified"],
                    "interviewer_question": str(r.get("transcript_text", "")),
                    "respondent_answer": resp,
                })
    td_path = ANALYSIS_DIR / "term_understanding_data.json"
    with open(td_path, "w") as f:
        json.dump(dict(term_data), f, indent=2)
    print(f"Saved: {td_path}")

    # Build Excel
    build_excel(results)


def build_excel(results):
    """Build the Tourangeau analysis Excel workbook."""
    wb = Workbook()
    hf = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    hfill = PatternFill("solid", fgColor="2F5496")
    wrap = Alignment(wrap_text=True, vertical="top")
    tb = Border(left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))
    stage_fills = {
        "Comprehension": PatternFill("solid", fgColor="BDD7EE"),
        "Retrieval/Recall": PatternFill("solid", fgColor="C6EFCE"),
        "Judgment": PatternFill("solid", fgColor="D9E2F3"),
        "Response": PatternFill("solid", fgColor="FCE4D6"),
        "Unclassified": PatternFill("solid", fgColor="FFF2CC"),
        "N/A (question)": PatternFill("solid", fgColor="D9D9D9"),
    }
    review_fill = PatternFill("solid", fgColor="FFF2CC")
    stages_order = ["Comprehension", "Retrieval/Recall", "Judgment", "Response", "Unclassified"]

    # Sheet 1: Full data
    ws = wb.active; ws.title = "Tourangeau Analysis"
    headers = ["Row","Transcript","Run #","Source","Item Type","Item ID","Parent",
               "Ad-hoc?","Probe Type (original)","Tourangeau Stage","Classification Method",
               "Matched Terms","Needs Review","Transcript Text","Respondent Answer"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb

    df_items = [r for r in results]
    for ri, row in enumerate(df_items, 2):
        vals = [ri-1, row["transcript_id"], row["run_number"], row["source"],
                row["item_type_corrected"], row["item_id_corrected"], row["parent_corrected"],
                "Yes" if row.get("is_adhoc") else "No", row.get("probe_type_original",""),
                row["tourangeau_stage_classified"], row.get("classification_method",""),
                row.get("matched_terms",""), row.get("needs_manual_review",""),
                row.get("transcript_text",""), row.get("respondent_answer","")]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = tb; c.alignment = wrap
            if ci == 10: c.fill = stage_fills.get(str(val), PatternFill())
            if ci == 13 and val == "Yes": c.fill = review_fill

    for i, w in enumerate([5,14,6,16,10,20,16,8,18,18,22,30,10,45,45], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(df_items)+1}"

    # Sheet 2: Term x Stage crosstab
    ws2 = wb.create_sheet("Term x Stage")
    probes_with_terms = [r for r in results if r.get("matched_terms") and r["item_type_corrected"] == "probe"]
    term_stage_counts = defaultdict(lambda: defaultdict(int))
    for r in probes_with_terms:
        for t in r["matched_terms"].split("; "):
            term_stage_counts[t][r["tourangeau_stage_classified"]] += 1

    terms_order = sorted(KEY_TERMS.keys())
    ws2.cell(row=1, column=1, value="Key Term").font = hf
    ws2.cell(row=1, column=1).fill = hfill; ws2.cell(row=1, column=1).border = tb
    for ci, s in enumerate(stages_order, 2):
        c = ws2.cell(row=1, column=ci, value=s)
        c.font = hf; c.fill = hfill; c.border = tb; c.alignment = wrap
    ws2.cell(row=1, column=len(stages_order)+2, value="Total").font = hf
    ws2.cell(row=1, column=len(stages_order)+2).fill = hfill
    ws2.cell(row=1, column=len(stages_order)+2).border = tb

    for ri, term in enumerate(terms_order, 2):
        ws2.cell(row=ri, column=1, value=term).border = tb
        ws2.cell(row=ri, column=1).font = Font(name="Arial", bold=True)
        rt = 0
        for ci, s in enumerate(stages_order, 2):
            v = term_stage_counts.get(term, {}).get(s, 0)
            c = ws2.cell(row=ri, column=ci, value=v)
            c.border = tb; c.fill = stage_fills.get(s, PatternFill())
            rt += v
        ws2.cell(row=ri, column=len(stages_order)+2, value=rt).border = tb
        ws2.cell(row=ri, column=len(stages_order)+2).font = Font(name="Arial", bold=True)

    ws2.column_dimensions["A"].width = 28
    for ci in range(2, len(stages_order)+3):
        ws2.column_dimensions[get_column_letter(ci)].width = 16

    # Sheet 3: Manual Review
    ws3 = wb.create_sheet("Manual Review Needed")
    unclass = [r for r in results if r["tourangeau_stage_classified"] == "Unclassified" and r["item_type_corrected"] == "probe"]
    rh = ["Row","Transcript","Item ID","Parent","Classification Method",
          "Transcript Text","Respondent Answer","Your Stage Classification"]
    for ci, h in enumerate(rh, 1):
        c = ws3.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb
    for ri, row in enumerate(unclass, 2):
        vals = [ri-1, row["transcript_id"], row["item_id_corrected"], row["parent_corrected"],
                row.get("classification_method",""), row.get("transcript_text",""),
                row.get("respondent_answer",""), ""]
        for ci, val in enumerate(vals, 1):
            c = ws3.cell(row=ri, column=ci, value=val)
            c.border = tb; c.alignment = wrap
            if ci == 8: c.fill = review_fill
    for i, w in enumerate([5,14,20,16,20,50,50,22], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = "A2"

    path = PROJECT_ROOT / "output" / "tourangeau_analysis.xlsx"
    try:
        wb.save(str(path))
    except PermissionError:
        alt = str(path).replace('.xlsx', '_new.xlsx')
        print(f"  WARNING: Cannot write to {path} (file may be open). Saving to {alt}")
        wb.save(alt)
    print(f"Saved: {path}")


if __name__ == "__main__":
    main()
