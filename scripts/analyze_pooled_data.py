"""
analyze_pooled_data.py

Reads the pooled Excel file and generates seaborn/matplotlib visualizations.

Usage (from project root):
    python scripts/analyze_pooled_data.py

Inputs:
    output/pooled_cognitive_interview_data.xlsx
    output/analysis/tourangeau_classified.json  (optional, for Tourangeau plots)

Outputs go to output/analysis/
"""

import json
import sys
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import seaborn as sns

PROJECT_ROOT = Path(__file__).resolve().parent.parent
POOLED_FILE = PROJECT_ROOT / "output" / "pooled_cognitive_interview_data.xlsx"
TOURANGEAU_FILE = PROJECT_ROOT / "output" / "analysis" / "tourangeau_classified.json"
ANALYSIS_DIR = PROJECT_ROOT / "output" / "analysis"
ANALYSIS_DIR.mkdir(parents=True, exist_ok=True)

sns.set_theme(style="whitegrid", font_scale=1.1)
PALETTE = sns.color_palette("muted")

# Schema version introduced at each run (vertical line drawn BEFORE this run)
VERSION_CHANGES = {3: "v1.1", 4: "v1.2", 5: "v1.3", 6: "v1.4", 8: "v1.5"}

# Transcript order by run
TRANSCRIPT_ORDER = [
    "plPW1Zf1", "tN9tpbDh", "YTQr8m03", "osM58QEC", "x9bgu10a",
    "kUajyL5y", "l69qvxki", "5W3JUqT9", "BLvH1EWE", "9fFlTnya", "tVdkfpiF",
]


def load_data():
    if not POOLED_FILE.exists():
        print(f"ERROR: {POOLED_FILE} not found. Run build_pooled_dataset.py first.")
        sys.exit(1)
    df = pd.read_excel(POOLED_FILE, sheet_name="Pooled Data")
    df_runs = pd.read_excel(POOLED_FILE, sheet_name="Agreement by Run")
    return df, df_runs


# =========================================================================
# 1. RELIABILITY OVER TIME (with version markers)
# =========================================================================

def plot_reliability(df_runs):
    df_runs = df_runs.copy()
    df_runs["Agreement_num"] = df_runs["Agreement %"].str.rstrip("%").astype(float)

    fig, ax = plt.subplots(figsize=(12, 6.5))
    ax.plot(df_runs["Run #"], df_runs["Agreement_num"], "o-",
            color="#2F5496", linewidth=2.5, markersize=9, zorder=5)

    ax.axhspan(90, 100, alpha=0.12, color="green", label="Target (90-95%)")
    ax.axhline(y=90, color="green", linestyle="--", alpha=0.5)

    for run_num, vlabel in VERSION_CHANGES.items():
        ax.axvline(x=run_num - 0.5, color="#C00000", linestyle="--", alpha=0.6, linewidth=1.5)
        ax.text(run_num - 0.5, 103, vlabel, ha="center", va="bottom",
                fontsize=9, fontweight="bold", color="#C00000",
                bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor="#C00000", alpha=0.9))

    for _, row in df_runs.iterrows():
        ax.annotate(f"{row['Agreement_num']:.0f}%",
                     (row["Run #"], row["Agreement_num"]),
                     textcoords="offset points", xytext=(0, 13),
                     ha="center", fontsize=10, fontweight="bold")

    ax.set_xlabel("Interview (Run #)", fontsize=12)
    ax.set_ylabel("Agreement %", fontsize=12)
    ax.set_title("Inter-Coder Reliability: Claude vs. Human Coding\nAcross Iterative Schema Refinement",
                 fontsize=14, fontweight="bold")
    ax.set_ylim(0, 110)
    ax.set_xlim(0.3, len(df_runs) + 0.7)
    ax.yaxis.set_major_formatter(mticker.PercentFormatter(100))
    ax.set_xticks(df_runs["Run #"])
    ax.set_xticklabels([f"Run {r}" for r in df_runs["Run #"]], rotation=45, ha="right")
    ax.legend(loc="lower right")
    ax.grid(axis="y", alpha=0.3)

    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "reliability_over_time.png", dpi=200)
    plt.close()
    print("Saved: reliability_over_time.png")


# =========================================================================
# 2. ERROR BREAKDOWN (with version markers)
# =========================================================================

def plot_error_breakdown(df_runs):
    fig, ax = plt.subplots(figsize=(11, 6))
    x = df_runs["Run #"]; w = 0.6
    ax.bar(x, df_runs["Correct"], w, label="Correct", color=PALETTE[2])
    ax.bar(x, df_runs["Incorrect"], w, bottom=df_runs["Correct"], label="Incorrect", color=PALETTE[1])
    ax.bar(x, df_runs["Missed"], w,
           bottom=df_runs["Correct"] + df_runs["Incorrect"], label="Missed", color=PALETTE[3])

    for run_num, vlabel in VERSION_CHANGES.items():
        ax.axvline(x=run_num - 0.5, color="#C00000", linestyle="--", alpha=0.4, linewidth=1)

    ax.set_xlabel("Interview (Run #)", fontsize=12)
    ax.set_ylabel("Number of Items", fontsize=12)
    ax.set_title("Error Composition Across Runs", fontsize=14, fontweight="bold")
    ax.set_xticks(x)
    ax.legend()
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "error_breakdown.png", dpi=200)
    plt.close()
    print("Saved: error_breakdown.png")


# =========================================================================
# 3. COVERAGE HEATMAP (transcripts ordered by run)
# =========================================================================

def plot_coverage_heatmap(df):
    df_items = df[df["Source"] != "blank"].copy()

    def get_base_q(row):
        if row["Item Type (corrected)"] == "question":
            qid = str(row["Item ID (corrected)"])
            return qid.split("_")[0] if "_DUPLICATE" in qid or "_CORRECTED" in qid else qid
        else:
            p = str(row["Parent (corrected)"] or "")
            return p.split("_")[0] if p else ""

    df_items["base_question"] = df_items.apply(get_base_q, axis=1)
    df_items = df_items[df_items["base_question"] != ""]

    questions = [q for q in [
        "Q1","Q1b","Q2a","Q2b","Q2c","Q3b","Q4",
        "VIGNETTE","Q7","Q8","Q11",
        "Q-NC2","Q-NC5",
        "Q-C3","Q-C4","Q-C5a","FINAL",
    ] if q in df_items["base_question"].values]

    transcript_order = [t for t in TRANSCRIPT_ORDER if t in df_items["Transcript ID"].values]
    matrix = pd.DataFrame(0, index=questions, columns=transcript_order)
    for _, row in df_items.iterrows():
        q = row["base_question"]; t = row["Transcript ID"]
        if q in matrix.index and t in matrix.columns:
            matrix.loc[q, t] += 1

    fig, ax = plt.subplots(figsize=(14, max(8, len(questions) * 0.4)))
    sns.heatmap(matrix, annot=True, fmt="d", cmap="YlGnBu", linewidths=0.5, ax=ax,
                cbar_kws={"label": "# Items"})
    ax.set_title("Question Coverage Across Interviews (ordered by run)", fontsize=14, fontweight="bold")
    ax.set_xlabel("Transcript (ordered by run #)", fontsize=12)
    ax.set_ylabel("Interview Guide Question", fontsize=12)
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "coverage_heatmap.png", dpi=200)
    plt.close()
    print("Saved: coverage_heatmap.png")


# =========================================================================
# 4. PROBE DENSITY
# =========================================================================

def plot_probe_density(df):
    df_items = df[df["Source"] != "blank"].copy()

    def get_base_q(row):
        if row["Item Type (corrected)"] == "question":
            return ""
        p = str(row["Parent (corrected)"] or "")
        return p.split("_")[0] if p else ""

    df_items["base_question"] = df_items.apply(get_base_q, axis=1)
    df_probes = df_items[(df_items["Item Type (corrected)"] == "probe") & (df_items["base_question"] != "")]
    probe_counts = df_probes.groupby(["base_question", "Transcript ID"]).size().reset_index(name="n_probes")

    fig, ax = plt.subplots(figsize=(12, 6))
    order = probe_counts.groupby("base_question")["n_probes"].mean().sort_values(ascending=False).index
    sns.boxplot(data=probe_counts, x="base_question", y="n_probes", order=order, ax=ax,
                hue="base_question", palette="Set2", legend=False)
    sns.stripplot(data=probe_counts, x="base_question", y="n_probes", order=order,
                  ax=ax, color="black", alpha=0.4, size=4, jitter=True)
    ax.set_xlabel("Interview Guide Question", fontsize=12)
    ax.set_ylabel("# Probes per Interview", fontsize=12)
    ax.set_title("Cognitive Probe Density by Question", fontsize=14, fontweight="bold")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "probe_density.png", dpi=200)
    plt.close()
    print("Saved: probe_density.png")


# =========================================================================
# 5. SOURCE DISTRIBUTION
# =========================================================================

def plot_source_distribution(df):
    source_counts = df["Source"].value_counts()
    for k in ["claude_correct","claude_corrected","missed","blank"]:
        if k not in source_counts: source_counts[k] = 0

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5))
    colors_map = {"claude_correct":"#86BC25","claude_corrected":"#FFD166","missed":"#EF476F","blank":"#CCCCCC"}
    vals = [source_counts[k] for k in ["claude_correct","claude_corrected","missed","blank"]]
    labs = [f"Correct ({source_counts['claude_correct']})", f"Corrected ({source_counts['claude_corrected']})",
            f"Missed ({source_counts['missed']})", f"Blank ({source_counts['blank']})"]
    cols = [colors_map[k] for k in ["claude_correct","claude_corrected","missed","blank"]]
    ax1.pie(vals, labels=labs, colors=cols, autopct="%1.1f%%", startangle=90)
    ax1.set_title("Overall Item Classification", fontsize=13, fontweight="bold")

    df_by_run = df[df["Source"] != "blank"].copy()
    df_by_run = df_by_run[df_by_run["Run #"] > 0]
    ct = df_by_run.groupby(["Run #", "Source"]).size().unstack(fill_value=0)
    for c in ["claude_correct","claude_corrected","missed"]:
        if c not in ct.columns: ct[c] = 0
    ct = ct[["claude_correct","claude_corrected","missed"]]
    ct.plot(kind="bar", stacked=True, ax=ax2, color=["#86BC25","#FFD166","#EF476F"])
    ax2.set_xlabel("Run #", fontsize=12); ax2.set_ylabel("# Items", fontsize=12)
    ax2.set_title("Classification by Run", fontsize=13, fontweight="bold")
    ax2.legend(["Correct","Corrected","Missed"])
    plt.xticks(rotation=0)
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "source_distribution.png", dpi=200)
    plt.close()
    print("Saved: source_distribution.png")


# =========================================================================
# 6. TOURANGEAU VISUALIZATIONS (if classified data exists)
# =========================================================================

def plot_tourangeau(tourangeau_data):
    stages_order = ["Comprehension", "Retrieval/Recall", "Judgment", "Response", "Unclassified"]
    stage_colors = {"Comprehension":"#4472C4", "Retrieval/Recall":"#70AD47",
                    "Judgment":"#7030A0", "Response":"#ED7D31", "Unclassified":"#FFC000"}

    probes = [r for r in tourangeau_data if r["item_type_corrected"] == "probe"]

    # Overall stage distribution
    fig, ax = plt.subplots(figsize=(9, 5))
    sc = Counter(r["tourangeau_stage_classified"] for r in probes)
    vals = [sc.get(s, 0) for s in stages_order]
    bars = ax.bar(stages_order, vals, color=[stage_colors[s] for s in stages_order])
    ax.bar_label(bars, padding=3, fontweight="bold")
    ax.set_xlabel("Tourangeau Stage", fontsize=12)
    ax.set_ylabel("# Probes", fontsize=12)
    ax.set_title(f"Probe Distribution by Cognitive Stage\n({len(probes)} total probes across 11 interviews)",
                 fontsize=14, fontweight="bold")
    plt.xticks(rotation=20, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "tourangeau_overall_stages.png", dpi=200)
    plt.close()
    print("Saved: tourangeau_overall_stages.png")

    # Term x Stage heatmap
    KEY_TERMS = {
        "AI / Artificial Intelligence": ["ai","artificial intelligence","chatgpt","chatbot","siri","alexa","ai tool","robot","terminator"],
        "Government Programs": ["government program","government assistance","snap","medicaid","tanf","wic","ssi","ssdi","chip","section 8","housing assistance","energy assistance","liheap","public assistance","food stamps","dss","heap"],
        "Welfare": ["welfare"],
        "Nonprofit": ["nonprofit","non-profit","non profit"],
        "Encrypted Database": ["encrypt","encrypted database","secure","security","personal information","personal data"],
        "Caseworker": ["caseworker","case worker","government worker","bureaucrat","program worker"],
        "Recertify": ["recertif","recertify","recertification","renewal","renew"],
    }
    terms_order = sorted(KEY_TERMS.keys())

    term_stage = defaultdict(lambda: defaultdict(int))
    for r in probes:
        terms = r.get("matched_terms", "")
        if not terms: continue
        for t in terms.split("; "):
            term_stage[t][r["tourangeau_stage_classified"]] += 1

    ct = pd.DataFrame(0, index=terms_order, columns=stages_order)
    for t in terms_order:
        for s in stages_order:
            ct.loc[t, s] = term_stage.get(t, {}).get(s, 0)

    fig, ax = plt.subplots(figsize=(12, 7))
    sns.heatmap(ct, annot=True, fmt="d", cmap="YlOrRd", linewidths=0.8, ax=ax,
                cbar_kws={"label": "# Probes"})
    ax.set_title("Key Terms x Tourangeau Cognitive Stage\n(Auto-classified, conservative unclassified retained)",
                 fontsize=14, fontweight="bold")
    ax.set_xlabel("Tourangeau Stage", fontsize=12)
    ax.set_ylabel("Key Term", fontsize=12)
    plt.xticks(rotation=30, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "tourangeau_term_stage_heatmap.png", dpi=200)
    plt.close()
    print("Saved: tourangeau_term_stage_heatmap.png")

    # Stacked bar per term
    fig, ax = plt.subplots(figsize=(13, 6))
    bottom = pd.Series([0]*len(terms_order), index=terms_order)
    for stage in stages_order:
        vals = ct[stage]
        ax.bar(terms_order, vals, bottom=bottom, label=stage, color=stage_colors[stage])
        bottom += vals
    ax.set_xlabel("Key Term", fontsize=12); ax.set_ylabel("# Probes", fontsize=12)
    ax.set_title("Cognitive Stage Distribution per Key Term", fontsize=14, fontweight="bold")
    ax.legend(title="Tourangeau Stage", bbox_to_anchor=(1.02, 1), loc="upper left")
    plt.xticks(rotation=35, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "tourangeau_stacked_by_term.png", dpi=200)
    plt.close()
    print("Saved: tourangeau_stacked_by_term.png")

    # Classification method transparency
    fig, ax = plt.subplots(figsize=(10, 5))
    method_cats = []
    for r in probes:
        m = r.get("classification_method", "")
        if m.startswith("schema:"): method_cats.append("From schema (guide probes)")
        elif m.startswith("matched:"): method_cats.append("Auto-classified (keyword match)")
        elif m in ("no_match","too_short"): method_cats.append("Unclassified (no match)")
        elif m.startswith("tie:"): method_cats.append("Unclassified (tied)")
        elif m.startswith("ambiguous:"): method_cats.append("Unclassified (ambiguous)")
        else: method_cats.append("Other")
    mc = Counter(method_cats)
    labels = ["From schema (guide probes)", "Auto-classified (keyword match)",
              "Unclassified (no match)", "Unclassified (tied)", "Unclassified (ambiguous)"]
    vals = [mc.get(l, 0) for l in labels]
    colors = ["#4472C4", "#70AD47", "#FFC000", "#ED7D31", "#FF6384"]
    bars = ax.barh(labels, vals, color=colors)
    ax.bar_label(bars, padding=3, fontweight="bold")
    ax.set_xlabel("# Probes", fontsize=12)
    ax.set_title("Probe Classification Method Transparency", fontsize=14, fontweight="bold")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "tourangeau_classification_method.png", dpi=200)
    plt.close()
    print("Saved: tourangeau_classification_method.png")

    # Comprehension by term
    comp_data = [(r.get("matched_terms","").split("; "), r["transcript_id"])
                 for r in probes if r["tourangeau_stage_classified"] == "Comprehension" and r.get("matched_terms")]
    if comp_data:
        rows_exp = [{"term": t, "tid": tid} for terms, tid in comp_data for t in terms]
        df_comp = pd.DataFrame(rows_exp)
        comp_by = df_comp.groupby(["term","tid"]).size().reset_index(name="n")
        fig, ax = plt.subplots(figsize=(12, 6))
        order = comp_by.groupby("term")["n"].sum().sort_values(ascending=False).index
        sns.boxplot(data=comp_by, x="term", y="n", order=order, ax=ax,
                    hue="term", palette="Blues_d", legend=False)
        sns.stripplot(data=comp_by, x="term", y="n", order=order,
                      ax=ax, color="black", alpha=0.4, size=5, jitter=True)
        ax.set_xlabel("Key Term", fontsize=12)
        ax.set_ylabel("# Comprehension Probes per Interview", fontsize=12)
        ax.set_title("Comprehension Probe Coverage by Key Term\n(Basis for measurement error confidence)",
                     fontsize=14, fontweight="bold")
        plt.xticks(rotation=35, ha="right")
        plt.tight_layout()
        plt.savefig(ANALYSIS_DIR / "tourangeau_comprehension_by_term.png", dpi=200)
        plt.close()
        print("Saved: tourangeau_comprehension_by_term.png")

    # Term by transcript heatmap
    term_transcript = defaultdict(lambda: defaultdict(int))
    for r in probes:
        if not r.get("matched_terms"): continue
        for t in r["matched_terms"].split("; "):
            term_transcript[t][r["transcript_id"]] += 1

    ct2 = pd.DataFrame(0, index=terms_order,
                        columns=[t for t in TRANSCRIPT_ORDER if t in set(r["transcript_id"] for r in probes)])
    for t in terms_order:
        for tid in ct2.columns:
            ct2.loc[t, tid] = term_transcript.get(t, {}).get(tid, 0)

    fig, ax = plt.subplots(figsize=(12, 6))
    sns.heatmap(ct2, annot=True, fmt="d", cmap="Purples", linewidths=0.5, ax=ax)
    ax.set_title("Key Term Mentions by Interview", fontsize=14, fontweight="bold")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()
    plt.savefig(ANALYSIS_DIR / "term_by_transcript.png", dpi=200)
    plt.close()
    print("Saved: term_by_transcript.png")


# =========================================================================
# MAIN
# =========================================================================

def main():
    df, df_runs = load_data()

    print("Generating pooled visualizations...")
    plot_reliability(df_runs)
    plot_error_breakdown(df_runs)
    plot_coverage_heatmap(df)
    plot_probe_density(df)
    plot_source_distribution(df)

    if TOURANGEAU_FILE.exists():
        print("\nGenerating Tourangeau visualizations...")
        with open(TOURANGEAU_FILE) as f:
            tourangeau_data = json.load(f)
        plot_tourangeau(tourangeau_data)
    else:
        print(f"\nSkipping Tourangeau plots ({TOURANGEAU_FILE} not found).")
        print("Run classify_tourangeau.py first to generate Tourangeau data.")

    print(f"\nAll outputs saved to: {ANALYSIS_DIR}")


if __name__ == "__main__":
    main()
