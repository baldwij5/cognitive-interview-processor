"""
analyze_errors.py

Analyzes Type 1 (misclassified) and Type 2 (missed) errors from Claude's
interview processing, including confidence analysis for Type 1 errors.

Usage (from project root):
    python scripts/analyze_errors.py

Inputs:
    output/analysis/pooled_data.json  (from build_pooled_dataset.py)

Outputs:
    output/error_analysis.xlsx
    output/analysis/error_*.png
    output/analysis/confidence_*.png
"""

import json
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
    from matplotlib.patches import Patch
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: Missing packages. Run: pip install pandas seaborn matplotlib openpyxl")
    sys.exit(1)

sns.set_theme(style="whitegrid", font_scale=1.1)

SCHEMA_BY_RUN = {
    1: "1.0", 2: "1.0", 3: "1.1", 4: "1.2", 5: "1.3",
    6: "1.4", 7: "1.4", 8: "1.5", 9: "1.5", 10: "1.5", 11: "1.5",
}
VERSION_CHANGES = {3: "v1.1", 4: "v1.2", 5: "v1.3", 6: "v1.4", 8: "v1.5"}
ERROR_COLORS = {"Correct": "#70AD47", "Type 1": "#FFC000", "Type 2": "#EF476F"}


def categorize_type1(r):
    cid, corrected = r["item_id_claude"], r["item_id_corrected"]
    ct, crt = r["item_type_claude"], r["item_type_corrected"]
    notes = r.get("reviewer_notes", "").lower()
    if ct == "question" and crt == "probe": return "Question -> should be Probe"
    if ct == "probe" and crt == "question": return "Probe -> should be Question"
    if cid.startswith("VIG") and not corrected.startswith("VIG"): return "Vignette -> other section"
    if "PADHOC" in cid and "PADHOC" not in corrected: return "Ad-hoc -> guide probe"
    if cid.split("_")[0] != corrected.split("_")[0]: return "Wrong parent question"
    if "response" in notes: return "Response boundary issue"
    return "Other misclassification"


def categorize_type2(r):
    iid = r["item_id_corrected"]
    notes = r.get("reviewer_notes", "").lower()
    if "adhoc" in iid.lower() or "ad-hoc" in notes or "ad hoc" in notes: return "Ad-hoc probe (not in guide)"
    if "NEW" in iid: return "New item (not in guide)"
    if "not phrased" in notes: return "Statement, not question"
    if r["item_type_corrected"] == "question": return "Missed guide question"
    return "Missed guide probe"


def main():
    if not POOLED_JSON.exists():
        print(f"ERROR: {POOLED_JSON} not found. Run build_pooled_dataset.py first.")
        sys.exit(1)

    with open(POOLED_JSON) as f:
        data = json.load(f)

    correct = [r for r in data if r["source"] == "claude_correct"]
    type1 = [r for r in data if r["source"] == "claude_corrected"]
    type2 = [r for r in data if r["source"] == "missed"]

    total_scored = len(correct) + len(type1) + len(type2)
    print(f"Total scored items: {total_scored}")
    print(f"  Correct: {len(correct)} ({len(correct)/total_scored*100:.1f}%)")
    print(f"  Type 1 (misclassified): {len(type1)} ({len(type1)/total_scored*100:.1f}%)")
    print(f"  Type 2 (missed): {len(type2)} ({len(type2)/total_scored*100:.1f}%)")

    # By run
    run_stats = defaultdict(lambda: {"correct": 0, "type1": 0, "type2": 0, "total": 0, "tid": ""})
    for r in data:
        if r["source"] == "blank": continue
        rn = r["run_number"]
        run_stats[rn]["tid"] = r["transcript_id"]
        run_stats[rn]["total"] += 1
        if r["source"] == "claude_correct": run_stats[rn]["correct"] += 1
        elif r["source"] == "claude_corrected": run_stats[rn]["type1"] += 1
        elif r["source"] == "missed": run_stats[rn]["type2"] += 1

    # Confidence
    correct_conf = Counter(r.get("confidence", "") for r in correct if r.get("confidence"))
    type1_conf = Counter(r.get("confidence", "") for r in type1 if r.get("confidence"))

    # Error categories
    t1_cats = Counter(categorize_type1(r) for r in type1)
    t2_cats = Counter(categorize_type2(r) for r in type2)

    print(f"\nType 1 categories: {dict(t1_cats.most_common())}")
    print(f"Type 2 categories: {dict(t2_cats.most_common())}")
    print(f"\nConfidence (correct): {dict(correct_conf)}")
    print(f"Confidence (type1): {dict(type1_conf)}")

    # =====================================================================
    # EXCEL
    # =====================================================================
    hf = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    hfill = PatternFill("solid", fgColor="2F5496")
    wrap = Alignment(wrap_text=True, vertical="top")
    tb = Border(left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))
    t1_fill = PatternFill("solid", fgColor="FFF2CC")
    t2_fill = PatternFill("solid", fgColor="FFC7CE")
    correct_fill = PatternFill("solid", fgColor="C6EFCE")
    conf_fills = {"high": PatternFill("solid", fgColor="C6EFCE"),
                  "medium": PatternFill("solid", fgColor="FFF2CC"),
                  "low": PatternFill("solid", fgColor="FFC7CE")}

    wb = Workbook()

    # Sheet 1: Summary by run
    ws = wb.active; ws.title = "Error Summary by Run"
    ws.cell(row=1, column=1, value="Error Analysis: Type 1 and Type 2").font = Font(name="Arial", bold=True, size=14)
    rh = ["Run #", "Transcript", "Schema", "Total", "Correct", "Type 1", "Type 2", "Agreement %", "Type 1 Rate", "Type 2 Rate"]
    for ci, h in enumerate(rh, 1):
        c = ws.cell(row=3, column=ci, value=h); c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb
    for rn in sorted(run_stats.keys()):
        s = run_stats[rn]; pct = s["correct"]/s["total"]*100 if s["total"] else 0
        t1r = s["type1"]/s["total"]*100 if s["total"] else 0
        t2r = s["type2"]/s["total"]*100 if s["total"] else 0
        vals = [rn, s["tid"], SCHEMA_BY_RUN.get(rn,""), s["total"], s["correct"],
                s["type1"], s["type2"], f"{pct:.1f}%", f"{t1r:.1f}%", f"{t2r:.1f}%"]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=rn+3, column=ci, value=val); c.border = tb
            if ci == 6 and s["type1"] > 0: c.fill = t1_fill
            if ci == 7 and s["type2"] > 0: c.fill = t2_fill
    for i, w in enumerate([6,16,8,8,8,8,8,12,10,10], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Sheet 2: Type 1 details
    ws2 = wb.create_sheet("Type 1 Errors")
    ws2.cell(row=1, column=1, value=f"Type 1 Errors: {len(type1)} misclassified").font = Font(name="Arial", bold=True, size=14)
    t1h = ["Row","Run","Schema","Transcript","Confidence","Claude ID","Claude Type","Claude Parent",
           "Corrected ID","Corrected Type","Corrected Parent","Reviewer Notes","Interviewer Q","Respondent A"]
    for ci, h in enumerate(t1h, 1):
        c = ws2.cell(row=3, column=ci, value=h); c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb
    for ri, r in enumerate(sorted(type1, key=lambda x: x["run_number"]), 4):
        vals = [ri-3, r["run_number"], SCHEMA_BY_RUN.get(r["run_number"],""), r["transcript_id"],
                r.get("confidence",""), r["item_id_claude"], r["item_type_claude"], r["parent_claude"],
                r["item_id_corrected"], r["item_type_corrected"], r["parent_corrected"],
                r.get("reviewer_notes",""), r.get("transcript_text",""), r.get("respondent_answer","")]
        for ci, val in enumerate(vals, 1):
            c = ws2.cell(row=ri, column=ci, value=val); c.border = tb; c.alignment = wrap
            if ci == 5: c.fill = conf_fills.get(str(val), PatternFill())
            if ci in (6,7,8): c.fill = t1_fill
            if ci in (9,10,11): c.fill = correct_fill
    for i, w in enumerate([5,5,7,14,10,20,10,16,20,10,16,35,45,45], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A4"

    # Sheet 3: Type 2 details
    ws3 = wb.create_sheet("Type 2 Errors")
    ws3.cell(row=1, column=1, value=f"Type 2 Errors: {len(type2)} missed").font = Font(name="Arial", bold=True, size=14)
    t2h = ["Row","Run","Schema","Transcript","Item Type","Item ID","Parent","Reviewer Notes","Interviewer Q","Respondent A"]
    for ci, h in enumerate(t2h, 1):
        c = ws3.cell(row=3, column=ci, value=h); c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb
    for ri, r in enumerate(sorted(type2, key=lambda x: x["run_number"]), 4):
        vals = [ri-3, r["run_number"], SCHEMA_BY_RUN.get(r["run_number"],""), r["transcript_id"],
                r["item_type_corrected"], r["item_id_corrected"], r["parent_corrected"],
                r.get("reviewer_notes",""), r.get("transcript_text",""), r.get("respondent_answer","")]
        for ci, val in enumerate(vals, 1):
            c = ws3.cell(row=ri, column=ci, value=val); c.border = tb; c.alignment = wrap
            if ci in (5,6,7): c.fill = t2_fill
    for i, w in enumerate([5,5,7,14,10,20,16,40,50,50], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = "A4"

    # Sheet 4: Confidence analysis
    ws4 = wb.create_sheet("Confidence Analysis")
    ws4.cell(row=1, column=1, value="Claude's Confidence vs Accuracy").font = Font(name="Arial", bold=True, size=14)
    ch = ["Confidence", "Correct", "Type 1", "Total", "Error Rate"]
    for ci, h in enumerate(ch, 1):
        c = ws4.cell(row=3, column=ci, value=h); c.font = hf; c.fill = hfill; c.border = tb
    for ri, conf in enumerate(["high", "medium", "low"], 4):
        nc = correct_conf.get(conf, 0); nt = type1_conf.get(conf, 0); tot = nc + nt
        rate = nt/tot*100 if tot else 0
        vals = [conf.title(), nc, nt, tot, f"{rate:.1f}%"]
        for ci, val in enumerate(vals, 1):
            c = ws4.cell(row=ri, column=ci, value=val); c.border = tb
            if ci == 1: c.fill = conf_fills.get(conf, PatternFill())
    ws4.cell(row=8, column=1, value="Note: Type 2 errors have no confidence (Claude never identified them)").font = Font(name="Arial", italic=True)
    for i, w in enumerate([14,10,10,8,12], 1): ws4.column_dimensions[get_column_letter(i)].width = w

    # Sheet 5: Error categories
    ws5 = wb.create_sheet("Error Categories")
    ws5.cell(row=1, column=1, value="Error Category Breakdown").font = Font(name="Arial", bold=True, size=14)
    ws5.cell(row=3, column=1, value="Type 1 Categories").font = Font(name="Arial", bold=True, size=12)
    for ci, h in enumerate(["Category", "Count"], 1):
        c = ws5.cell(row=4, column=ci, value=h); c.font = hf; c.fill = hfill; c.border = tb
    for ri, (cat, count) in enumerate(t1_cats.most_common(), 5):
        ws5.cell(row=ri, column=1, value=cat).border = tb; ws5.cell(row=ri, column=1).fill = t1_fill
        ws5.cell(row=ri, column=2, value=count).border = tb
    off = 5 + len(t1_cats) + 2
    ws5.cell(row=off, column=1, value="Type 2 Categories").font = Font(name="Arial", bold=True, size=12)
    for ci, h in enumerate(["Category", "Count"], 1):
        c = ws5.cell(row=off+1, column=ci, value=h); c.font = hf; c.fill = hfill; c.border = tb
    for ri, (cat, count) in enumerate(t2_cats.most_common(), off+2):
        ws5.cell(row=ri, column=1, value=cat).border = tb; ws5.cell(row=ri, column=1).fill = t2_fill
        ws5.cell(row=ri, column=2, value=count).border = tb
    ws5.column_dimensions["A"].width = 35; ws5.column_dimensions["B"].width = 10

    excel_path = PROJECT_ROOT / "output" / "error_analysis.xlsx"
    try:
        wb.save(str(excel_path))
    except PermissionError:
        alt = str(excel_path).replace('.xlsx', '_new.xlsx')
        print(f"  WARNING: Cannot write to {excel_path} (file may be open). Saving to {alt}")
        wb.save(alt)
    print(f"\nSaved: {excel_path}")

    # =====================================================================
    # VISUALIZATIONS
    # =====================================================================
    runs = sorted(run_stats.keys())

    # 1. Error types by run
    fig, ax = plt.subplots(figsize=(12, 6))
    ax.bar(runs, [run_stats[r]["correct"] for r in runs], label="Correct", color=ERROR_COLORS["Correct"])
    ax.bar(runs, [run_stats[r]["type1"] for r in runs],
           bottom=[run_stats[r]["correct"] for r in runs], label="Type 1 (Misclassified)", color=ERROR_COLORS["Type 1"])
    ax.bar(runs, [run_stats[r]["type2"] for r in runs],
           bottom=[run_stats[r]["correct"]+run_stats[r]["type1"] for r in runs],
           label="Type 2 (Missed)", color=ERROR_COLORS["Type 2"])
    for rn, vl in VERSION_CHANGES.items():
        ax.axvline(x=rn-0.5, color="#C00000", linestyle="--", alpha=0.5, linewidth=1)
    ax.set_xlabel("Interview (Run #)"); ax.set_ylabel("# Items")
    ax.set_title("Type 1 and Type 2 Errors Across Runs", fontsize=14, fontweight="bold")
    ax.set_xticks(runs); ax.set_xticklabels([f"Run {r}" for r in runs], rotation=45, ha="right")
    ax.legend(); plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "error_types_by_run.png", dpi=200); plt.close()
    print("Saved: error_types_by_run.png")

    # 2. Error rates over time
    fig, ax = plt.subplots(figsize=(12, 6))
    t1r = [run_stats[r]["type1"]/run_stats[r]["total"]*100 for r in runs]
    t2r = [run_stats[r]["type2"]/run_stats[r]["total"]*100 for r in runs]
    ax.plot(runs, t1r, "o-", color=ERROR_COLORS["Type 1"], linewidth=2.5, markersize=9, label="Type 1 Rate")
    ax.plot(runs, t2r, "s--", color=ERROR_COLORS["Type 2"], linewidth=2.5, markersize=9, label="Type 2 Rate")
    for rn, vl in VERSION_CHANGES.items():
        ax.axvline(x=rn-0.5, color="#C00000", linestyle="--", alpha=0.4, linewidth=1)
        ax.text(rn-0.5, max(max(t1r),max(t2r))+3, vl, ha="center", fontsize=8, color="#C00000",
                bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor="#C00000", alpha=0.8))
    for r, v1, v2 in zip(runs, t1r, t2r):
        if v1 > 0: ax.annotate(f"{v1:.0f}%", (r, v1), textcoords="offset points", xytext=(8, 5), fontsize=9)
        if v2 > 0: ax.annotate(f"{v2:.0f}%", (r, v2), textcoords="offset points", xytext=(8, -12), fontsize=9)
    ax.set_xlabel("Interview (Run #)"); ax.set_ylabel("Error Rate (%)")
    ax.set_title("Type 1 and Type 2 Error Rates Over Time", fontsize=14, fontweight="bold")
    ax.set_xticks(runs); ax.set_xticklabels([f"Run {r}" for r in runs], rotation=45, ha="right")
    ax.legend(); plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "error_rates_over_time.png", dpi=200); plt.close()
    print("Saved: error_rates_over_time.png")

    # 3. Confidence vs accuracy
    fig, ax = plt.subplots(figsize=(9, 5))
    conf_levels = ["High", "Medium", "Low"]; x = range(3); w = 0.35
    cc = [correct_conf.get(c.lower(),0) for c in conf_levels]
    ct = [type1_conf.get(c.lower(),0) for c in conf_levels]
    b1 = ax.bar([i-w/2 for i in x], cc, w, label="Correct", color=ERROR_COLORS["Correct"])
    b2 = ax.bar([i+w/2 for i in x], ct, w, label="Type 1", color=ERROR_COLORS["Type 1"])
    ax.bar_label(b1, padding=3, fontweight="bold"); ax.bar_label(b2, padding=3, fontweight="bold")
    ax.set_xlabel("Claude's Confidence"); ax.set_ylabel("# Items")
    ax.set_title("Confidence Level: Correct vs Type 1 Errors", fontsize=14, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(conf_levels); ax.legend(); plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "confidence_vs_accuracy.png", dpi=200); plt.close()
    print("Saved: confidence_vs_accuracy.png")

    # 4. Confidence error rate
    fig, ax = plt.subplots(figsize=(8, 5))
    rates = [type1_conf.get(c.lower(),0)/(correct_conf.get(c.lower(),0)+type1_conf.get(c.lower(),0))*100
             if (correct_conf.get(c.lower(),0)+type1_conf.get(c.lower(),0)) > 0 else 0 for c in conf_levels]
    bar_colors = ["#70AD47", "#FFC000", "#EF476F"]
    bars = ax.bar(conf_levels, rates, color=bar_colors)
    ax.bar_label(bars, fmt="%.1f%%", padding=3, fontweight="bold")
    ax.set_xlabel("Claude's Confidence"); ax.set_ylabel("Type 1 Error Rate (%)")
    ax.set_title("Error Rate by Confidence Level", fontsize=14, fontweight="bold")
    ax.set_ylim(0, max(rates)*1.4 if max(rates) > 0 else 20); plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "confidence_error_rate.png", dpi=200); plt.close()
    print("Saved: confidence_error_rate.png")

    # 5. Error categories
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(16, 5))
    c1, v1 = zip(*t1_cats.most_common()); c2, v2 = zip(*t2_cats.most_common())
    ax1.barh(c1, v1, color=ERROR_COLORS["Type 1"]); ax1.invert_yaxis()
    ax1.set_title("Type 1 Categories (Misclassified)", fontweight="bold")
    ax2.barh(c2, v2, color=ERROR_COLORS["Type 2"]); ax2.invert_yaxis()
    ax2.set_title("Type 2 Categories (Missed)", fontweight="bold")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "error_categories.png", dpi=200); plt.close()
    print("Saved: error_categories.png")

    # 6. Overall pie
    fig, ax = plt.subplots(figsize=(8, 8))
    ax.pie([len(correct), len(type1), len(type2)],
           labels=[f"Correct\n({len(correct)})", f"Type 1\n({len(type1)})", f"Type 2\n({len(type2)})"],
           colors=[ERROR_COLORS["Correct"], ERROR_COLORS["Type 1"], ERROR_COLORS["Type 2"]],
           autopct="%1.1f%%", startangle=90, textprops={"fontsize": 12})
    ax.set_title(f"Overall Error Distribution\n({total_scored} items, 11 interviews)", fontsize=14, fontweight="bold")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "error_overall_pie.png", dpi=200); plt.close()
    print("Saved: error_overall_pie.png")

    print(f"\nAll outputs in: {ANALYSIS_DIR}")


if __name__ == "__main__":
    main()
