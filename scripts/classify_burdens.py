"""
classify_burdens.py

Classifies respondent answers into Herd & Moynihan's administrative burden
framework: Learning Costs, Compliance Costs, and Psychological Costs.
Parses by mentioned government program.

Usage (from project root):
    python scripts/classify_burdens.py

Inputs:
    output/analysis/pooled_data.json  (from build_pooled_dataset.py)

Outputs:
    output/analysis/burden_classification.json
    output/burden_analysis.xlsx
    output/analysis/burden_*.png  (visualizations)
"""

import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
ANALYSIS_DIR = PROJECT_ROOT / "output" / "analysis"
POOLED_JSON = ANALYSIS_DIR / "pooled_data.json"
ANALYSIS_DIR.mkdir(parents=True, exist_ok=True)

try:
    import pandas as pd
    import matplotlib.pyplot as plt
    import seaborn as sns
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: Missing packages. Run: pip install pandas seaborn matplotlib openpyxl")
    sys.exit(1)

sns.set_theme(style="whitegrid", font_scale=1.1)

# =========================================================================
# BURDEN CLASSIFICATION SCHEMA
# =========================================================================

BURDEN_TYPES = {
    "Learning Costs": {
        "definition": "Costs of learning about programs, eligibility, application processes, and rights",
        "subtypes": {
            "Information gaps": {
                "definition": "Not knowing about program existence, eligibility, or how to apply",
                "keywords": [
                    r"didn.t know", r"never knew", r"never heard", r"didn.t realize",
                    r"no one told", r"found out", r"didn.t understand",
                    r"information gap", r"lack of information", r"unaware",
                    r"first time .* navigat", r"didn.t even know .* eligible",
                    r"friend .* told me", r"someone .* like .* can.t believe .* haven.t",
                    r"how (did|do) you (find|learn|hear|know)",
                ],
            },
            "Program confusion": {
                "definition": "Confusion about which programs exist, overlap, or differences between them",
                "keywords": [
                    r"confus", r"didn.t know (which|the difference)",
                    r"complicated", r"complex", r"hard to understand",
                    r"which (program|one|category)", r"overlap",
                    r"unclear", r"not sure (which|what|how|if)",
                ],
            },
            "Eligibility uncertainty": {
                "definition": "Uncertainty about whether one qualifies for a program",
                "keywords": [
                    r"eligible", r"eligibility", r"qualify", r"qualif",
                    r"income (limit|requirement|threshold)", r"not sure if (i|we) (could|can)",
                    r"thought .* (too much|didn.t deserve|wasn.t poor enough)",
                    r"technically (under|above|eligible)",
                    r"assets .* combined", r"income .* prove",
                ],
            },
        },
    },
    "Compliance Costs": {
        "definition": "Time and effort to complete administrative requirements",
        "subtypes": {
            "Paperwork burden": {
                "definition": "Effort to complete forms, gather documents, and submit applications",
                "keywords": [
                    r"paperwork", r"document", r"form", r"application",
                    r"fill out", r"submit", r"proof", r"birth certificate",
                    r"tax (information|return|document)", r"pay stub",
                    r"divorce paper", r"lengthy", r"time.consuming",
                    r"packet", r"resubmit",
                ],
            },
            "Wait times and office visits": {
                "definition": "Time spent waiting, traveling to offices, attending appointments",
                "keywords": [
                    r"wait", r"waiting", r"hour", r"office",
                    r"in person", r"appointment", r"travel",
                    r"sitting at dss", r"go (all the way|back)",
                    r"running around", r"long (time|process|line)",
                ],
            },
            "Communication barriers": {
                "definition": "Difficulty communicating with program staff or receiving notifications",
                "keywords": [
                    r"phone", r"call", r"message", r"app (wasn.t|not) linked",
                    r"missed .* (message|notification|deadline)",
                    r"couldn.t (reach|contact|get ahold)",
                    r"email", r"mail", r"notification",
                    r"communic", r"on hold",
                ],
            },
            "Recertification burden": {
                "definition": "Effort required for periodic renewals and recertification",
                "keywords": [
                    r"recertif", r"renew", r"re.?apply", r"every (year|few|month)",
                    r"(send|submit) .* again", r"periodic", r"annual",
                    r"nothing (has )?changed .* (still|again|why)",
                    r"kicked off", r"lost .* benefits",
                ],
            },
            "Technology barriers": {
                "definition": "Difficulty using online systems, apps, or digital tools for applications",
                "keywords": [
                    r"website", r"online", r"app", r"computer",
                    r"platform", r"digital", r"technical",
                    r"couldn.t (figure|use|navigate|log)",
                    r"glitch", r"system", r"portal",
                ],
            },
        },
    },
    "Psychological Costs": {
        "definition": "Stress, stigma, and loss of autonomy from participating in programs",
        "subtypes": {
            "Stigma and shame": {
                "definition": "Feelings of shame, embarrassment, or being judged for using programs",
                "keywords": [
                    r"shame", r"ashamed", r"embarrass", r"judg",
                    r"stigma", r"guilty", r"guilt",
                    r"people (looking|think|staring|watching)",
                    r"self.?checkout", r"didn.t want .* (know|see)",
                    r"ebt .* (debit|discreet|recognizable)",
                    r"don.t deserve", r"worse off .* (than|should)",
                    r"feel (bad|like|weird) about",
                ],
            },
            "Loss of autonomy": {
                "definition": "Feeling controlled, surveilled, or stripped of dignity by program requirements",
                "keywords": [
                    r"fingerprint", r"criminal", r"degrading",
                    r"treated (like|as)", r"make you (do|go|prove)",
                    r"forced", r"require", r"mandate",
                    r"surveillance", r"monitor",
                ],
            },
            "Stress and frustration": {
                "definition": "General stress, anxiety, or frustration from the application process",
                "keywords": [
                    r"stress", r"frustrat", r"anxiety", r"anxious",
                    r"overwhelm", r"exhaust", r"mental block",
                    r"scared", r"intimidat", r"dread",
                    r"nightmare", r"horrible", r"terrible",
                    r"so (hard|difficult|much|many)",
                    r"give up", r"gave up", r"not worth",
                ],
            },
            "Distrust": {
                "definition": "Distrust of government, program staff, or the system itself",
                "keywords": [
                    r"(don.t|didn.t|doesn.t) trust",
                    r"scam", r"fraud", r"legit",
                    r"don.t (believe|think) .* (help|care|want)",
                    r"waste", r"corrupt",
                    r"they (don.t|didn.t) (want|care|help)",
                    r"depend on dss",
                ],
            },
            "Food insecurity and deprivation": {
                "definition": "Experiences of food insecurity, deprivation, or desperate need that motivated program participation",
                "keywords": [
                    r"hungry", r"food insecur", r"couldn.t afford (food|to eat)",
                    r"frugal", r"tight", r"(low|no) (income|money|salary)",
                    r"budget .* (week|month)", r"pantry", r"food bank",
                    r"couldn.t .* (eat|afford|buy)",
                ],
            },
        },
    },
}

# Program normalization
PROGRAM_MAP = {
    "snap": "SNAP", "food stamps": "SNAP", "ebt": "SNAP",
    "medicaid": "Medicaid",
    "tanf": "TANF", "public assistance": "TANF", "cash assistance": "TANF",
    "wic": "WIC",
    "ssi": "SSI",
    "ssdi": "SSDI",
    "section 8": "Housing", "housing": "Housing", "public housing": "Housing",
    "energy": "Energy/LIHEAP", "liheap": "Energy/LIHEAP", "heap": "Energy/LIHEAP",
    "unemployment": "Unemployment", "ui": "Unemployment",
    "chip": "CHIP",
    "dss": "DSS (general)",
}


# =========================================================================
# CLASSIFICATION LOGIC
# =========================================================================

def classify_burden(text):
    """Classify text into burden types and subtypes."""
    text_lower = text.lower()
    findings = []

    for burden_type, type_info in BURDEN_TYPES.items():
        for subtype, sub_info in type_info["subtypes"].items():
            for pattern in sub_info["keywords"]:
                if re.search(pattern, text_lower):
                    findings.append({
                        "burden_type": burden_type,
                        "subtype": subtype,
                        "matched_pattern": pattern,
                    })
                    break  # one match per subtype is enough

    return findings


def extract_programs(text):
    """Extract mentioned government programs from text."""
    text_lower = text.lower()
    programs = set()

    for keyword, normalized in PROGRAM_MAP.items():
        if keyword in text_lower:
            programs.add(normalized)

    return sorted(programs) if programs else ["General/Unspecified"]


# =========================================================================
# MAIN
# =========================================================================

def main():
    if not POOLED_JSON.exists():
        print(f"ERROR: {POOLED_JSON} not found. Run build_pooled_dataset.py first.")
        sys.exit(1)

    with open(POOLED_JSON) as f:
        data = json.load(f)

    # Process all items (not just Q2c — burdens can surface anywhere)
    all_classified = []

    for item in data:
        if item["source"] == "blank":
            continue

        combined = str(item.get("respondent_answer", "")) + " " + str(item.get("transcript_text", ""))
        if not combined.strip():
            continue

        burdens = classify_burden(combined)
        programs = extract_programs(combined)

        if burdens:
            for b in burdens:
                all_classified.append({
                    "transcript_id": item["transcript_id"],
                    "run_number": item["run_number"],
                    "item_id": item["item_id_corrected"],
                    "parent": item["parent_corrected"],
                    "item_type": item["item_type_corrected"],
                    "burden_type": b["burden_type"],
                    "subtype": b["subtype"],
                    "matched_pattern": b["matched_pattern"],
                    "programs_mentioned": programs,
                    "transcript_text": item.get("transcript_text", ""),
                    "respondent_answer": item.get("respondent_answer", ""),
                })

    print(f"Total burden instances identified: {len(all_classified)}")
    print(f"Across {len(set(r['transcript_id'] for r in all_classified))} interviews")

    # Summary
    type_counts = Counter(r["burden_type"] for r in all_classified)
    print(f"\nBy burden type:")
    for bt, count in type_counts.most_common():
        print(f"  {bt}: {count}")

    subtype_counts = Counter(r["subtype"] for r in all_classified)
    print(f"\nBy subtype:")
    for st, count in subtype_counts.most_common():
        print(f"  {st}: {count}")

    program_counts = Counter()
    for r in all_classified:
        for p in r["programs_mentioned"]:
            program_counts[p] += 1
    print(f"\nBy program:")
    for p, count in program_counts.most_common():
        print(f"  {p}: {count}")

    # Save JSON
    json_path = ANALYSIS_DIR / "burden_classification.json"
    with open(json_path, "w") as f:
        json.dump(all_classified, f, indent=2)
    print(f"\nSaved: {json_path}")

    # Build DataFrame for analysis
    df = pd.DataFrame(all_classified)
    df["programs_str"] = df["programs_mentioned"].apply(lambda x: "; ".join(x))

    # Explode programs for per-program analysis
    rows_exploded = []
    for r in all_classified:
        for prog in r["programs_mentioned"]:
            rows_exploded.append({**r, "program": prog})
    df_prog = pd.DataFrame(rows_exploded)

    # =====================================================================
    # EXCEL
    # =====================================================================
    wb = Workbook()
    hf = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    hfill = PatternFill("solid", fgColor="2F5496")
    wrap = Alignment(wrap_text=True, vertical="top")
    tb = Border(left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))

    burden_fills = {
        "Learning Costs": PatternFill("solid", fgColor="BDD7EE"),
        "Compliance Costs": PatternFill("solid", fgColor="FCE4D6"),
        "Psychological Costs": PatternFill("solid", fgColor="E2BCDC"),
    }

    # Sheet 1: All classified items
    ws = wb.active; ws.title = "Burden Classification"
    headers = ["Row", "Transcript", "Item ID", "Burden Type", "Subtype",
               "Programs Mentioned", "Respondent Answer", "Interviewer Question"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb

    for ri, r in enumerate(all_classified, 2):
        vals = [ri-1, r["transcript_id"], r["item_id"],
                r["burden_type"], r["subtype"],
                "; ".join(r["programs_mentioned"]),
                r["respondent_answer"], r["transcript_text"]]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = tb; c.alignment = wrap
            if ci == 4: c.fill = burden_fills.get(str(val), PatternFill())

    for i, w in enumerate([5, 14, 20, 18, 22, 25, 50, 45], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(all_classified)+1}"

    # Sheet 2: Program x Burden Type matrix
    ws2 = wb.create_sheet("Program x Burden Type")
    programs_order = [p for p, _ in program_counts.most_common()]
    burden_types_order = ["Learning Costs", "Compliance Costs", "Psychological Costs"]

    prog_burden = pd.crosstab(df_prog["program"], df_prog["burden_type"])
    for bt in burden_types_order:
        if bt not in prog_burden.columns: prog_burden[bt] = 0
    prog_burden = prog_burden[burden_types_order]
    prog_burden = prog_burden.reindex(programs_order).fillna(0).astype(int)
    prog_burden["Total"] = prog_burden.sum(axis=1)

    ws2.cell(row=1, column=1, value="Program").font = hf
    ws2.cell(row=1, column=1).fill = hfill; ws2.cell(row=1, column=1).border = tb
    for ci, bt in enumerate(burden_types_order + ["Total"], 2):
        c = ws2.cell(row=1, column=ci, value=bt)
        c.font = hf; c.fill = hfill; c.border = tb

    for ri, prog in enumerate(programs_order, 2):
        ws2.cell(row=ri, column=1, value=prog).border = tb
        ws2.cell(row=ri, column=1).font = Font(name="Arial", bold=True)
        for ci, bt in enumerate(burden_types_order, 2):
            v = int(prog_burden.loc[prog, bt])
            c = ws2.cell(row=ri, column=ci, value=v); c.border = tb
            if v > 0: c.fill = burden_fills.get(bt, PatternFill())
        ws2.cell(row=ri, column=len(burden_types_order)+2,
                 value=int(prog_burden.loc[prog, "Total"])).border = tb
        ws2.cell(row=ri, column=len(burden_types_order)+2).font = Font(name="Arial", bold=True)

    ws2.column_dimensions["A"].width = 20
    for ci in range(2, len(burden_types_order)+3):
        ws2.column_dimensions[get_column_letter(ci)].width = 18

    # Sheet 3: Program x Subtype matrix
    ws3 = wb.create_sheet("Program x Subtype")
    subtypes_order = []
    for bt in burden_types_order:
        for st in BURDEN_TYPES[bt]["subtypes"]:
            subtypes_order.append((bt, st))

    ws3.cell(row=1, column=1, value="Program").font = hf
    ws3.cell(row=1, column=1).fill = hfill; ws3.cell(row=1, column=1).border = tb
    for ci, (bt, st) in enumerate(subtypes_order, 2):
        c = ws3.cell(row=1, column=ci, value=st)
        c.font = Font(name="Arial", bold=True, size=9, color="FFFFFF")
        c.fill = hfill; c.border = tb; c.alignment = Alignment(wrap_text=True, text_rotation=45)

    prog_sub = pd.crosstab(df_prog["program"], df_prog["subtype"])
    for ri, prog in enumerate(programs_order, 2):
        ws3.cell(row=ri, column=1, value=prog).border = tb
        ws3.cell(row=ri, column=1).font = Font(name="Arial", bold=True)
        for ci, (bt, st) in enumerate(subtypes_order, 2):
            v = int(prog_sub.loc[prog, st]) if prog in prog_sub.index and st in prog_sub.columns else 0
            c = ws3.cell(row=ri, column=ci, value=v); c.border = tb
            if v > 0: c.fill = burden_fills.get(bt, PatternFill())

    ws3.column_dimensions["A"].width = 20
    for ci in range(2, len(subtypes_order)+2):
        ws3.column_dimensions[get_column_letter(ci)].width = 14

    # Sheet 4: By interview
    ws4 = wb.create_sheet("By Interview")
    transcript_order = sorted(set(r["transcript_id"] for r in all_classified))
    int_burden = df.groupby(["transcript_id", "burden_type"]).size().unstack(fill_value=0)
    for bt in burden_types_order:
        if bt not in int_burden.columns: int_burden[bt] = 0

    ws4.cell(row=1, column=1, value="Transcript").font = hf
    ws4.cell(row=1, column=1).fill = hfill; ws4.cell(row=1, column=1).border = tb
    for ci, bt in enumerate(burden_types_order + ["Total"], 2):
        c = ws4.cell(row=1, column=ci, value=bt)
        c.font = hf; c.fill = hfill; c.border = tb

    for ri, tid in enumerate(transcript_order, 2):
        ws4.cell(row=ri, column=1, value=tid).border = tb
        row_total = 0
        for ci, bt in enumerate(burden_types_order, 2):
            v = int(int_burden.loc[tid, bt]) if tid in int_burden.index else 0
            ws4.cell(row=ri, column=ci, value=v).border = tb
            row_total += v
        ws4.cell(row=ri, column=len(burden_types_order)+2, value=row_total).border = tb

    ws4.column_dimensions["A"].width = 18
    for ci in range(2, 6): ws4.column_dimensions[get_column_letter(ci)].width = 18

    excel_path = PROJECT_ROOT / "output" / "burden_analysis.xlsx"
    try:
        wb.save(str(excel_path))
    except PermissionError:
        alt = str(excel_path).replace('.xlsx', '_new.xlsx')
        print(f"  WARNING: Cannot write to {excel_path} (file may be open). Saving to {alt}")
        wb.save(alt)
    print(f"Saved: {excel_path}")

    # =====================================================================
    # VISUALIZATIONS
    # =====================================================================

    # 1. Overall burden type distribution
    fig, ax = plt.subplots(figsize=(8, 5))
    burden_colors = {"Learning Costs": "#4472C4", "Compliance Costs": "#ED7D31", "Psychological Costs": "#A855F7"}
    bars = ax.bar(type_counts.keys(), type_counts.values(),
                  color=[burden_colors[k] for k in type_counts.keys()])
    ax.bar_label(bars, padding=3, fontweight="bold")
    ax.set_ylabel("# Burden Instances", fontsize=12)
    ax.set_title("Administrative Burden by Type\n(Herd & Moynihan Framework)", fontsize=14, fontweight="bold")
    plt.xticks(rotation=0)
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "burden_by_type.png", dpi=200); plt.close()
    print("Saved: burden_by_type.png")

    # 2. Subtype breakdown
    fig, ax = plt.subplots(figsize=(14, 6))
    sub_df = df.groupby(["burden_type", "subtype"]).size().reset_index(name="count")
    sub_df = sub_df.sort_values(["burden_type", "count"], ascending=[True, False])
    colors = [burden_colors[bt] for bt in sub_df["burden_type"]]
    bars = ax.barh(sub_df["subtype"], sub_df["count"], color=colors)
    ax.bar_label(bars, padding=3)
    ax.set_xlabel("# Instances", fontsize=12)
    ax.set_title("Administrative Burden Subtypes", fontsize=14, fontweight="bold")
    ax.invert_yaxis()
    # Add legend
    from matplotlib.patches import Patch
    legend_elements = [Patch(facecolor=burden_colors[bt], label=bt) for bt in burden_types_order]
    ax.legend(handles=legend_elements, loc="lower right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "burden_subtypes.png", dpi=200); plt.close()
    print("Saved: burden_subtypes.png")

    # 3. Program x Burden Type heatmap
    fig, ax = plt.subplots(figsize=(10, max(6, len(programs_order)*0.5)))
    hm_data = prog_burden[burden_types_order]
    sns.heatmap(hm_data, annot=True, fmt="d", cmap="YlOrRd", linewidths=0.8, ax=ax,
                cbar_kws={"label": "# Burden Instances"})
    ax.set_title("Administrative Burden by Program\n(Herd & Moynihan Framework)", fontsize=14, fontweight="bold")
    ax.set_xlabel("Burden Type", fontsize=12)
    ax.set_ylabel("Government Program", fontsize=12)
    plt.xticks(rotation=30, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "burden_program_heatmap.png", dpi=200); plt.close()
    print("Saved: burden_program_heatmap.png")

    # 4. Program x Subtype detailed heatmap
    sub_cols = [st for _, st in subtypes_order]
    for st in sub_cols:
        if st not in prog_sub.columns: prog_sub[st] = 0
    prog_sub_ordered = prog_sub.reindex(programs_order).fillna(0).astype(int)[sub_cols]

    fig, ax = plt.subplots(figsize=(16, max(6, len(programs_order)*0.5)))
    sns.heatmap(prog_sub_ordered, annot=True, fmt="d", cmap="YlOrRd", linewidths=0.5, ax=ax,
                cbar_kws={"label": "# Instances"})
    ax.set_title("Burden Subtypes by Program (Detailed)", fontsize=14, fontweight="bold")
    ax.set_xlabel("Burden Subtype", fontsize=11)
    ax.set_ylabel("Program", fontsize=12)
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "burden_program_subtype_heatmap.png", dpi=200); plt.close()
    print("Saved: burden_program_subtype_heatmap.png")

    # 5. Burden by interview (stacked bar)
    fig, ax = plt.subplots(figsize=(12, 6))
    int_burden_plot = int_burden.reindex(transcript_order)[burden_types_order]
    int_burden_plot.plot(kind="bar", stacked=True, ax=ax,
                         color=[burden_colors[bt] for bt in burden_types_order])
    ax.set_xlabel("Interview", fontsize=12)
    ax.set_ylabel("# Burden Instances", fontsize=12)
    ax.set_title("Administrative Burden by Interview", fontsize=14, fontweight="bold")
    ax.legend(title="Burden Type")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "burden_by_interview.png", dpi=200); plt.close()
    print("Saved: burden_by_interview.png")

    # 6. Burden type proportion pie
    fig, ax = plt.subplots(figsize=(8, 8))
    vals = [type_counts[bt] for bt in burden_types_order]
    labs = [f"{bt}\n({type_counts[bt]})" for bt in burden_types_order]
    cols = [burden_colors[bt] for bt in burden_types_order]
    ax.pie(vals, labels=labs, colors=cols, autopct="%1.1f%%", startangle=90,
           textprops={"fontsize": 12})
    ax.set_title("Administrative Burden Distribution\n(Herd & Moynihan, 2018)", fontsize=14, fontweight="bold")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "burden_pie.png", dpi=200); plt.close()
    print("Saved: burden_pie.png")

    print(f"\nAll outputs saved to: {ANALYSIS_DIR}")
    print("Done!")


if __name__ == "__main__":
    main()
