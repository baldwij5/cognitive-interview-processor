"""
integrate_themes_stages.py

Maps each probe to its identified theme(s) using the Claude API, then
crosses with Tourangeau stages to produce a Term x Stage x Theme matrix.

Usage (from project root):
    python scripts/integrate_themes_stages.py

Inputs:
    output/analysis/tourangeau_classified.json  (from classify_tourangeau.py)
    output/analysis/term_themes.json            (from extract_term_themes.py)

Outputs:
    output/analysis/probe_theme_mapping.json    (each probe -> theme assignment)
    output/analysis/term_stage_theme.xlsx       (integrated Excel with matrices)
    output/analysis/term_stage_theme_*.png       (visualizations)
"""

import json
import os
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
ANALYSIS_DIR = PROJECT_ROOT / "output" / "analysis"
TOURANGEAU_FILE = ANALYSIS_DIR / "tourangeau_classified.json"
THEMES_FILE = ANALYSIS_DIR / "term_themes.json"
TERM_DATA_FILE = ANALYSIS_DIR / "term_understanding_data.json"
ANALYSIS_DIR.mkdir(parents=True, exist_ok=True)

try:
    import anthropic
except ImportError:
    print("ERROR: anthropic not installed. Run: pip install anthropic")
    sys.exit(1)

try:
    import pandas as pd
    import matplotlib.pyplot as plt
    import seaborn as sns
except ImportError:
    print("ERROR: pandas/seaborn not installed. Run: pip install pandas seaborn matplotlib")
    sys.exit(1)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)

sns.set_theme(style="whitegrid", font_scale=1.1)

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

STAGES_ORDER = ["Comprehension", "Retrieval/Recall", "Judgment", "Response", "Unclassified"]


def load_api_key():
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        env_path = PROJECT_ROOT / ".env"
        if env_path.exists():
            with open(env_path) as f:
                for line in f:
                    line = line.strip()
                    if line.startswith("ANTHROPIC_API_KEY="):
                        api_key = line.split("=", 1)[1].strip().strip('"').strip("'")
                        break
    if not api_key:
        print(f"ERROR: ANTHROPIC_API_KEY not found. Set in {PROJECT_ROOT / '.env'}")
        sys.exit(1)
    return api_key


def build_mapping_prompt(term_name, themes, probes):
    """Build prompt to map each probe to one or more themes."""
    theme_list = ""
    for i, theme in enumerate(themes, 1):
        theme_list += f"\n{i}. \"{theme['label']}\" — {theme['definition']}"

    probe_list = ""
    for i, p in enumerate(probes, 1):
        probe_list += f"\n--- Probe {i} ---\n"
        probe_list += f"ID: {p['item_id']}\n"
        probe_list += f"Transcript: {p['transcript_id']}\n"
        probe_list += f"Tourangeau Stage: {p['tourangeau_stage']}\n"
        probe_list += f"Interviewer: {p['interviewer_question']}\n"
        probe_list += f"Respondent: {p['respondent_answer']}\n"

    prompt = f"""You are mapping cognitive interview probes to previously identified themes for the term "{term_name}".

IDENTIFIED THEMES:
{theme_list}

YOUR TASK:
For each probe below, determine which theme(s) the respondent's answer best matches. A probe may match:
- ONE theme (most common)
- MULTIPLE themes (if the response covers several themes)
- NO theme — use "none" if the probe mentions the term but the response doesn't reveal understanding of it (e.g., the interviewer mentions AI but the respondent's answer is about something else entirely)

Be conservative: only assign a theme if the respondent's answer clearly demonstrates that understanding. Do not assign a theme just because the interviewer's question mentions the topic.

Return ONLY valid JSON — an array with one entry per probe:
[
  {{
    "probe_index": 1,
    "probe_id": "the probe ID",
    "transcript_id": "transcript ID",
    "assigned_themes": ["theme label 1"] or ["theme label 1", "theme label 2"] or ["none"],
    "confidence": "high" or "medium" or "low",
    "reasoning": "brief explanation (1 sentence)"
  }}
]

PROBES TO CLASSIFY:
{probe_list}
"""
    return prompt


def map_probes_to_themes(client, term_name, themes, probes):
    """Call Claude API to map probes to themes for one term."""
    # Process in batches of 25 to avoid token limits
    batch_size = 25
    all_mappings = []

    for batch_start in range(0, len(probes), batch_size):
        batch = probes[batch_start:batch_start + batch_size]
        prompt = build_mapping_prompt(term_name, themes, batch)

        print(f"    Batch {batch_start//batch_size + 1} ({len(batch)} probes)...")
        message = client.messages.create(
            model="claude-sonnet-4-20250514",
            max_tokens=4000,
            messages=[{"role": "user", "content": prompt}],
        )

        response_text = ""
        for block in message.content:
            if hasattr(block, "text"):
                response_text += block.text

        # Parse JSON
        text = response_text.strip()
        if text.startswith("```"):
            text = text.split("\n", 1)[1] if "\n" in text else text[3:]
        if text.endswith("```"):
            text = text[:-3]
        text = text.strip()
        if text.startswith("json"):
            text = text[4:].strip()

        try:
            batch_mappings = json.loads(text)
            # Adjust probe_index for batch offset
            for m in batch_mappings:
                m["probe_index"] = m.get("probe_index", 0) + batch_start
            all_mappings.extend(batch_mappings)
        except json.JSONDecodeError as e:
            print(f"    WARNING: Initial parse failed: {e}")
            print(f"    Attempting JSON repair...")

            repaired = text
            repaired = re.sub(r'(?<=\w)"(?=\w)', "'", repaired)
            repaired = re.sub(r',\s*}', '}', repaired)
            repaired = re.sub(r',\s*]', ']', repaired)
            repaired = re.sub(r'"\s*\n\s*"', '",\n"', repaired)

            try:
                batch_mappings = json.loads(repaired)
                for m in batch_mappings:
                    m["probe_index"] = m.get("probe_index", 0) + batch_start
                all_mappings.extend(batch_mappings)
                print(f"    JSON repair successful!")
            except json.JSONDecodeError:
                # Try extracting the array
                try:
                    start = repaired.index('[')
                    depth = 0
                    for i, ch in enumerate(repaired[start:], start):
                        if ch == '[': depth += 1
                        elif ch == ']': depth -= 1
                        if depth == 0:
                            batch_mappings = json.loads(repaired[start:i+1])
                            for m in batch_mappings:
                                m["probe_index"] = m.get("probe_index", 0) + batch_start
                            all_mappings.extend(batch_mappings)
                            print(f"    Extracted valid JSON subset!")
                            break
                except (ValueError, json.JSONDecodeError):
                    print(f"    Repair failed. Saving raw response.")
                    raw_path = ANALYSIS_DIR / f"raw_mapping_{term_name.replace('/', '_')}_batch{batch_start}.txt"
                    with open(raw_path, "w") as f:
                        f.write(response_text)

    return all_mappings


def build_integration_excel(all_mappings, tourangeau_data):
    """Build the integrated Term x Stage x Theme Excel."""
    wb = Workbook()
    hf = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    hfill = PatternFill("solid", fgColor="2F5496")
    wrap = Alignment(wrap_text=True, vertical="top")
    tb = Border(left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))
    review_fill = PatternFill("solid", fgColor="FFF2CC")

    stage_fills = {
        "Comprehension": PatternFill("solid", fgColor="BDD7EE"),
        "Retrieval/Recall": PatternFill("solid", fgColor="C6EFCE"),
        "Judgment": PatternFill("solid", fgColor="D9E2F3"),
        "Response": PatternFill("solid", fgColor="FCE4D6"),
        "Unclassified": PatternFill("solid", fgColor="FFF2CC"),
    }

    # Sheet 1: Probe-level mapping (for review)
    ws = wb.active
    ws.title = "Probe Theme Mapping"
    headers = ["Row", "Term", "Transcript", "Probe ID", "Tourangeau Stage",
               "Assigned Theme(s)", "Confidence", "Reasoning",
               "Interviewer Question", "Respondent Answer",
               "Correct? (Y/N)", "Reviewer Notes"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb

    ri = 2
    for m in all_mappings:
        themes_str = "; ".join(m.get("assigned_themes", []))
        vals = [ri-1, m.get("term",""), m.get("transcript_id",""), m.get("probe_id",""),
                m.get("tourangeau_stage",""), themes_str, m.get("confidence",""),
                m.get("reasoning",""), m.get("interviewer_question",""),
                m.get("respondent_answer",""), "", ""]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = tb; c.alignment = wrap
            if ci == 5: c.fill = stage_fills.get(str(val), PatternFill())
            if ci in (11, 12): c.fill = review_fill
        ri += 1

    col_widths = [5, 25, 14, 20, 18, 35, 10, 40, 45, 45, 10, 25]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ri-1}"

    # Sheet 2: Term x Stage x Theme matrices (one section per term)
    ws2 = wb.create_sheet("Stage x Theme Matrices")
    ws2.cell(row=1, column=1, value="Term × Stage × Theme Integration").font = Font(name="Arial", bold=True, size=14)
    ws2.cell(row=2, column=1, value="Each matrix shows how many probes at each cognitive stage revealed each theme.")

    current_row = 4
    for term in sorted(set(m["term"] for m in all_mappings)):
        term_mappings = [m for m in all_mappings if m["term"] == term]

        # Get unique themes for this term
        themes_for_term = set()
        for m in term_mappings:
            for t in m.get("assigned_themes", []):
                if t != "none":
                    themes_for_term.add(t)
        themes_list = sorted(themes_for_term)

        if not themes_list:
            continue

        # Write term header
        ws2.cell(row=current_row, column=1, value=term).font = Font(name="Arial", bold=True, size=12)
        current_row += 1

        # Header row: stages
        ws2.cell(row=current_row, column=1, value="Theme").font = Font(name="Arial", bold=True)
        ws2.cell(row=current_row, column=1).border = tb
        for ci, stage in enumerate(STAGES_ORDER, 2):
            c = ws2.cell(row=current_row, column=ci, value=stage)
            c.font = Font(name="Arial", bold=True); c.border = tb
            c.fill = stage_fills.get(stage, PatternFill())
        ws2.cell(row=current_row, column=len(STAGES_ORDER)+2, value="Total").font = Font(name="Arial", bold=True)
        ws2.cell(row=current_row, column=len(STAGES_ORDER)+2).border = tb
        current_row += 1

        # Build counts
        stage_theme_counts = defaultdict(lambda: defaultdict(int))
        for m in term_mappings:
            stage = m.get("tourangeau_stage", "Unclassified")
            for t in m.get("assigned_themes", []):
                if t != "none":
                    stage_theme_counts[t][stage] += 1

        for theme in themes_list:
            ws2.cell(row=current_row, column=1, value=theme).border = tb
            ws2.cell(row=current_row, column=1).alignment = wrap
            row_total = 0
            for ci, stage in enumerate(STAGES_ORDER, 2):
                v = stage_theme_counts[theme][stage]
                c = ws2.cell(row=current_row, column=ci, value=v)
                c.border = tb
                if v > 0:
                    c.fill = stage_fills.get(stage, PatternFill())
                row_total += v
            ws2.cell(row=current_row, column=len(STAGES_ORDER)+2, value=row_total).border = tb
            ws2.cell(row=current_row, column=len(STAGES_ORDER)+2).font = Font(name="Arial", bold=True)
            current_row += 1

        current_row += 2  # spacing between terms

    ws2.column_dimensions["A"].width = 35
    for ci in range(2, len(STAGES_ORDER)+3):
        ws2.column_dimensions[get_column_letter(ci)].width = 16

    # Sheet 3: Summary statistics
    ws3 = wb.create_sheet("Summary")
    ws3.cell(row=1, column=1, value="Integration Summary").font = Font(name="Arial", bold=True, size=14)

    summary_rows = [
        ("Total probes mapped", len(all_mappings)),
        ("Probes with theme assigned", sum(1 for m in all_mappings if "none" not in m.get("assigned_themes", ["none"]))),
        ("Probes with no theme", sum(1 for m in all_mappings if m.get("assigned_themes") == ["none"])),
        ("High confidence", sum(1 for m in all_mappings if m.get("confidence") == "high")),
        ("Medium confidence", sum(1 for m in all_mappings if m.get("confidence") == "medium")),
        ("Low confidence", sum(1 for m in all_mappings if m.get("confidence") == "low")),
        ("", ""),
        ("By term:", ""),
    ]
    for term in sorted(set(m["term"] for m in all_mappings)):
        tm = [m for m in all_mappings if m["term"] == term]
        assigned = sum(1 for m in tm if "none" not in m.get("assigned_themes", ["none"]))
        summary_rows.append((f"  {term}", f"{assigned}/{len(tm)} probes assigned themes"))

    for ri, (label, val) in enumerate(summary_rows, 3):
        ws3.cell(row=ri, column=1, value=label).font = Font(name="Arial", bold=True) if not label.startswith("  ") else Font(name="Arial")
        ws3.cell(row=ri, column=2, value=val)
    ws3.column_dimensions["A"].width = 35
    ws3.column_dimensions["B"].width = 40

    path = ANALYSIS_DIR / "term_stage_theme.xlsx"
    try:
        wb.save(str(path))
    except PermissionError:
        alt = str(path).replace('.xlsx', '_new.xlsx')
        print(f"  WARNING: Cannot write to {path} (file may be open). Saving to {alt}")
        wb.save(alt)
    return path


def generate_visualizations(all_mappings):
    """Generate heatmaps for each term's Stage x Theme matrix."""
    for term in sorted(set(m["term"] for m in all_mappings)):
        term_mappings = [m for m in all_mappings if m["term"] == term]

        themes = set()
        for m in term_mappings:
            for t in m.get("assigned_themes", []):
                if t != "none":
                    themes.add(t)
        themes_list = sorted(themes)
        if not themes_list:
            continue

        # Build matrix
        matrix = pd.DataFrame(0, index=themes_list, columns=STAGES_ORDER)
        for m in term_mappings:
            stage = m.get("tourangeau_stage", "Unclassified")
            if stage not in matrix.columns:
                continue
            for t in m.get("assigned_themes", []):
                if t in matrix.index:
                    matrix.loc[t, stage] += 1

        # Drop empty columns
        matrix = matrix.loc[:, (matrix != 0).any()]
        if matrix.empty:
            continue

        fig, ax = plt.subplots(figsize=(max(8, len(matrix.columns)*2), max(5, len(themes_list)*0.6)))
        sns.heatmap(matrix, annot=True, fmt="d", cmap="YlOrRd", linewidths=0.8, ax=ax,
                    cbar_kws={"label": "# Probes"})
        safe_term = term.replace("/", "_").replace(" ", "_")
        ax.set_title(f"{term}\nTheme × Tourangeau Stage", fontsize=13, fontweight="bold")
        ax.set_xlabel("Cognitive Stage", fontsize=11)
        ax.set_ylabel("Theme", fontsize=11)
        plt.xticks(rotation=30, ha="right")
        plt.yticks(rotation=0)
        plt.tight_layout()
        plt.savefig(ANALYSIS_DIR / f"term_stage_theme_{safe_term}.png", dpi=200)
        plt.close()
        print(f"  Saved: term_stage_theme_{safe_term}.png")

    # Combined overview: alignment by stage
    alignment_stage = defaultdict(lambda: defaultdict(int))
    # We need theme alignment info — load from term_themes.json
    if THEMES_FILE.exists():
        with open(THEMES_FILE) as f:
            theme_results = json.load(f)
        theme_alignment = {}
        for tr in theme_results:
            if tr is None: continue
            for th in tr.get("themes", []):
                theme_alignment[th["label"]] = th.get("alignment", "unknown")

        for m in all_mappings:
            stage = m.get("tourangeau_stage", "Unclassified")
            for t in m.get("assigned_themes", []):
                if t != "none":
                    align = theme_alignment.get(t, "unknown")
                    alignment_stage[stage][align] += 1

        if alignment_stage:
            stages = [s for s in STAGES_ORDER if s in alignment_stage]
            aligns = ["aligned", "partial", "misaligned"]
            align_colors = {"aligned": "#70AD47", "partial": "#FFC000", "misaligned": "#EF476F"}

            matrix = pd.DataFrame(0, index=aligns, columns=stages)
            for stage in stages:
                for align in aligns:
                    matrix.loc[align, stage] = alignment_stage[stage].get(align, 0)

            fig, ax = plt.subplots(figsize=(10, 5))
            matrix.T.plot(kind="bar", stacked=True, ax=ax,
                          color=[align_colors[a] for a in aligns])
            ax.set_xlabel("Tourangeau Stage", fontsize=12)
            ax.set_ylabel("# Probes", fontsize=12)
            ax.set_title("Theme Alignment by Cognitive Stage\n(Does the stage of probing affect quality of understanding?)",
                         fontsize=13, fontweight="bold")
            ax.legend(title="Alignment")
            plt.xticks(rotation=20, ha="right")
            plt.tight_layout()
            plt.savefig(ANALYSIS_DIR / "alignment_by_stage.png", dpi=200)
            plt.close()
            print("  Saved: alignment_by_stage.png")


def main():
    for f, name in [(TOURANGEAU_FILE, "tourangeau_classified.json"),
                    (THEMES_FILE, "term_themes.json"),
                    (TERM_DATA_FILE, "term_understanding_data.json")]:
        if not f.exists():
            print(f"ERROR: {f} not found.")
            print(f"Run the prerequisite scripts first.")
            sys.exit(1)

    with open(TOURANGEAU_FILE) as f:
        tourangeau_data = json.load(f)
    with open(THEMES_FILE) as f:
        theme_results = json.load(f)
    with open(TERM_DATA_FILE) as f:
        term_data = json.load(f)

    api_key = load_api_key()
    client = anthropic.Anthropic(api_key=api_key)

    # Build theme lookup per term
    themes_by_term = {}
    for tr in theme_results:
        if tr is None: continue
        themes_by_term[tr["term"]] = tr.get("themes", [])

    # Build tourangeau stage lookup
    stage_lookup = {}
    for r in tourangeau_data:
        key = (r["transcript_id"], r["item_id_corrected"])
        stage_lookup[key] = r.get("tourangeau_stage_classified", "Unclassified")

    all_mappings = []
    for term_name in sorted(term_data.keys()):
        themes = themes_by_term.get(term_name, [])
        probes = term_data[term_name]

        if not themes:
            print(f"\nSkipping {term_name} (no themes found)")
            continue

        # Enrich probes with tourangeau stage
        for p in probes:
            key = (p["transcript_id"], p["item_id"])
            p["tourangeau_stage"] = stage_lookup.get(key, "Unclassified")

        print(f"\n{'='*60}")
        print(f"{term_name}: {len(probes)} probes, {len(themes)} themes")
        print(f"{'='*60}")

        mappings = map_probes_to_themes(client, term_name, themes, probes)

        # Enrich mappings with metadata
        for m in mappings:
            idx = m.get("probe_index", 0)
            if 0 < idx <= len(probes):
                p = probes[idx - 1]
            elif idx < len(probes):
                p = probes[idx]
            else:
                p = {}
            m["term"] = term_name
            m["transcript_id"] = m.get("transcript_id") or p.get("transcript_id", "")
            m["probe_id"] = m.get("probe_id") or p.get("item_id", "")
            m["tourangeau_stage"] = p.get("tourangeau_stage", "Unclassified")
            m["interviewer_question"] = p.get("interviewer_question", "")
            m["respondent_answer"] = p.get("respondent_answer", "")

        all_mappings.extend(mappings)
        assigned = sum(1 for m in mappings if "none" not in m.get("assigned_themes", ["none"]))
        print(f"  Mapped: {assigned}/{len(mappings)} probes assigned themes")

    # Save raw mappings
    json_path = ANALYSIS_DIR / "probe_theme_mapping.json"
    with open(json_path, "w") as f:
        json.dump(all_mappings, f, indent=2)
    print(f"\nSaved: {json_path}")

    # Build Excel
    excel_path = build_integration_excel(all_mappings, tourangeau_data)
    print(f"Saved: {excel_path}")

    # Generate visualizations
    print("\nGenerating visualizations...")
    generate_visualizations(all_mappings)

    # Print summary
    print(f"\n{'='*60}")
    print("INTEGRATION SUMMARY")
    print(f"{'='*60}")
    print(f"Total probes mapped: {len(all_mappings)}")
    assigned = sum(1 for m in all_mappings if "none" not in m.get("assigned_themes", ["none"]))
    print(f"Probes with themes: {assigned}")
    print(f"Probes with no theme: {len(all_mappings) - assigned}")

    # Quick stage x alignment summary
    if THEMES_FILE.exists():
        theme_alignment = {}
        for tr in theme_results:
            if tr is None: continue
            for th in tr.get("themes", []):
                theme_alignment[th["label"]] = th.get("alignment", "unknown")

        print(f"\nAlignment by stage:")
        for stage in STAGES_ORDER:
            stage_maps = [m for m in all_mappings if m.get("tourangeau_stage") == stage]
            if not stage_maps: continue
            aligns = Counter()
            for m in stage_maps:
                for t in m.get("assigned_themes", []):
                    if t != "none":
                        aligns[theme_alignment.get(t, "unknown")] += 1
            total = sum(aligns.values())
            if total:
                aligned_pct = aligns.get("aligned", 0) / total * 100
                print(f"  {stage}: {total} theme assignments, {aligned_pct:.0f}% aligned")

    print(f"\nDone! Review: {excel_path}")


if __name__ == "__main__":
    main()
