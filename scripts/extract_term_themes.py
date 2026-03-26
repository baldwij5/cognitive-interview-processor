"""
extract_term_themes.py

Uses the Claude API to extract themes from respondent answers about key terms.
For each term, sends all probe responses to Claude and asks it to identify
how respondents understood/conceptualized the term.

Usage (from project root):
    python scripts/extract_term_themes.py

Outputs:
    output/analysis/term_themes.json       - Raw Claude theme extraction
    output/analysis/term_themes_review.xlsx - Excel for human review
"""

import json
import os
import sys
from datetime import datetime
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_FILE = PROJECT_ROOT / "output" / "analysis" / "term_understanding_data.json"
OUTPUT_DIR = PROJECT_ROOT / "output" / "analysis"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

try:
    import anthropic
except ImportError:
    print("ERROR: anthropic not installed. Run: pip install anthropic")
    sys.exit(1)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl not installed. Run: pip install openpyxl")
    sys.exit(1)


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


def build_prompt(term_name, probes):
    """Build the theme extraction prompt for one term."""
    probe_text = ""
    for i, p in enumerate(probes, 1):
        probe_text += f"\n--- Probe {i} (Interview: {p['transcript_id']}, Stage: {p['tourangeau_stage']}) ---\n"
        probe_text += f"Interviewer: {p['interviewer_question']}\n"
        probe_text += f"Respondent: {p['respondent_answer']}\n"

    prompt = f"""You are analyzing cognitive interview data from a study about people's willingness to use AI tools to apply for government assistance programs. Specifically, you are examining how respondents understood the term/concept: "{term_name}"

Below are {len(probes)} probe exchanges from {len(set(p['transcript_id'] for p in probes))} different interviews where this term came up. For each exchange, you have the interviewer's question and the respondent's answer.

YOUR TASK:
Analyze ALL of the respondent answers and identify the distinct THEMES in how respondents understood, conceptualized, or reacted to "{term_name}". 

For each theme:
1. Give it a short descriptive label
2. Provide a 1-2 sentence definition of what this understanding entails
3. List which interviews (transcript_ids) expressed this theme
4. Note whether this understanding ALIGNS with the survey's intended meaning or represents a potential MEASUREMENT ERROR
5. Provide a representative quote (keep under 15 words, paraphrase if needed)

Also provide:
- An overall summary of how well respondents understood this term
- A measurement error risk assessment (low/medium/high) with explanation
- Any recommendations for survey question wording

Return ONLY valid JSON with this structure:
{{
  "term": "{term_name}",
  "n_probes": {len(probes)},
  "n_interviews": {len(set(p['transcript_id'] for p in probes))},
  "themes": [
    {{
      "label": "short theme label",
      "definition": "1-2 sentence definition",
      "interviews": ["transcript_id1", "transcript_id2"],
      "n_respondents": 2,
      "alignment": "aligned" or "partial" or "misaligned",
      "representative_quote": "short paraphrased quote under 15 words"
    }}
  ],
  "overall_understanding": "1-3 sentence summary",
  "measurement_error_risk": "low" or "medium" or "high",
  "risk_explanation": "why this risk level",
  "wording_recommendations": ["recommendation 1", "recommendation 2"]
}}

PROBE DATA:
{probe_text}
"""
    return prompt


def extract_themes_for_term(client, term_name, probes):
    """Call Claude API to extract themes for one term."""
    prompt = build_prompt(term_name, probes)

    print(f"  Sending {len(probes)} probes to Claude API...")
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
        return json.loads(text)
    except json.JSONDecodeError as e:
        print(f"  WARNING: Initial parse failed for {term_name}: {e}")
        print(f"  Attempting JSON repair...")

        # Common fixes for Claude JSON issues
        repaired = text

        # Fix unescaped quotes inside strings (e.g., "she said "hello"")
        # Replace interior double quotes with single quotes
        import re
        # Fix lines where there's a quote inside a JSON string value
        repaired = re.sub(r'(?<=\w)"(?=\w)', "'", repaired)

        # Fix trailing commas before closing brackets
        repaired = re.sub(r',\s*}', '}', repaired)
        repaired = re.sub(r',\s*]', ']', repaired)

        # Fix missing commas between array elements
        repaired = re.sub(r'"\s*\n\s*"', '",\n"', repaired)

        # Try again
        try:
            result = json.loads(repaired)
            print(f"  JSON repair successful!")
            return result
        except json.JSONDecodeError as e2:
            print(f"  WARNING: Repair also failed for {term_name}: {e2}")

            # Last resort: try to extract valid JSON by finding outermost braces
            try:
                start = repaired.index('{')
                # Find matching closing brace
                depth = 0
                for i, ch in enumerate(repaired[start:], start):
                    if ch == '{': depth += 1
                    elif ch == '}': depth -= 1
                    if depth == 0:
                        candidate = repaired[start:i+1]
                        result = json.loads(candidate)
                        print(f"  Extracted valid JSON subset!")
                        return result
            except (ValueError, json.JSONDecodeError):
                pass

            # Save raw response for manual inspection
            raw_path = OUTPUT_DIR / f"raw_theme_{term_name.replace('/', '_')}.txt"
            with open(raw_path, "w") as f:
                f.write(response_text)
            print(f"  Raw response saved to: {raw_path}")
            print(f"  You can manually fix the JSON and re-run, or retry this term.")
            return None


def build_review_excel(all_themes, term_data):
    """Build an Excel file for reviewing the theme extractions."""
    wb = Workbook()
    hf = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    hfill = PatternFill("solid", fgColor="2F5496")
    wrap = Alignment(wrap_text=True, vertical="top")
    tb = Border(left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))
    review_fill = PatternFill("solid", fgColor="FFF2CC")

    risk_fills = {
        "low": PatternFill("solid", fgColor="C6EFCE"),
        "medium": PatternFill("solid", fgColor="FFF2CC"),
        "high": PatternFill("solid", fgColor="FFC7CE"),
    }

    # Sheet 1: Summary by term
    ws = wb.active
    ws.title = "Term Summary"
    headers = ["Key Term", "# Probes", "# Interviews", "# Themes Found",
               "Measurement Error Risk", "Overall Understanding",
               "Risk Explanation", "Correct? (Y/N)", "Reviewer Notes"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb

    for ri, theme_result in enumerate(all_themes, 2):
        if theme_result is None:
            continue
        risk = theme_result.get("measurement_error_risk", "")
        vals = [
            theme_result.get("term", ""),
            theme_result.get("n_probes", 0),
            theme_result.get("n_interviews", 0),
            len(theme_result.get("themes", [])),
            risk,
            theme_result.get("overall_understanding", ""),
            theme_result.get("risk_explanation", ""),
            "",  # Correct?
            "",  # Notes
        ]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.border = tb; c.alignment = wrap
            if ci == 5:
                c.fill = risk_fills.get(str(risk).lower(), PatternFill())
            if ci in (8, 9):
                c.fill = review_fill

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 20
    ws.column_dimensions["F"].width = 50
    ws.column_dimensions["G"].width = 40
    ws.column_dimensions["H"].width = 12
    ws.column_dimensions["I"].width = 30
    ws.freeze_panes = "A2"

    # Sheet 2: All themes detail
    ws2 = wb.create_sheet("Theme Details")
    th = ["Key Term", "Theme Label", "Definition", "# Respondents", "Interviews",
          "Alignment", "Representative Quote", "Correct? (Y/N)", "Reviewer Notes"]
    for ci, h in enumerate(th, 1):
        c = ws2.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb

    align_fills = {
        "aligned": PatternFill("solid", fgColor="C6EFCE"),
        "partial": PatternFill("solid", fgColor="FFF2CC"),
        "misaligned": PatternFill("solid", fgColor="FFC7CE"),
    }

    ri = 2
    for theme_result in all_themes:
        if theme_result is None:
            continue
        term = theme_result.get("term", "")
        for theme in theme_result.get("themes", []):
            alignment = theme.get("alignment", "")
            vals = [
                term,
                theme.get("label", ""),
                theme.get("definition", ""),
                theme.get("n_respondents", 0),
                ", ".join(theme.get("interviews", [])),
                alignment,
                theme.get("representative_quote", ""),
                "",
                "",
            ]
            for ci, val in enumerate(vals, 1):
                c = ws2.cell(row=ri, column=ci, value=val)
                c.border = tb; c.alignment = wrap
                if ci == 6:
                    c.fill = align_fills.get(str(alignment).lower(), PatternFill())
                if ci in (8, 9):
                    c.fill = review_fill
            ri += 1

    for i, w in enumerate([25, 20, 45, 12, 40, 12, 40, 12, 30], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"

    # Sheet 3: Wording recommendations
    ws3 = wb.create_sheet("Wording Recommendations")
    wr_headers = ["Key Term", "Risk Level", "Recommendation", "Adopt? (Y/N)", "Notes"]
    for ci, h in enumerate(wr_headers, 1):
        c = ws3.cell(row=1, column=ci, value=h)
        c.font = hf; c.fill = hfill; c.alignment = wrap; c.border = tb

    ri = 2
    for theme_result in all_themes:
        if theme_result is None:
            continue
        term = theme_result.get("term", "")
        risk = theme_result.get("measurement_error_risk", "")
        for rec in theme_result.get("wording_recommendations", []):
            vals = [term, risk, rec, "", ""]
            for ci, val in enumerate(vals, 1):
                c = ws3.cell(row=ri, column=ci, value=val)
                c.border = tb; c.alignment = wrap
                if ci == 2:
                    c.fill = risk_fills.get(str(risk).lower(), PatternFill())
                if ci in (4, 5):
                    c.fill = review_fill
            ri += 1

    for i, w in enumerate([25, 12, 60, 12, 30], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    path = OUTPUT_DIR / "term_themes_review.xlsx"
    try:
        wb.save(str(path))
    except PermissionError:
        # File is likely open in Excel — save with a suffix
        alt_path = OUTPUT_DIR / "term_themes_review_new.xlsx"
        print(f"  WARNING: Cannot write to {path.name} (file may be open in Excel).")
        print(f"  Saving to: {alt_path}")
        wb.save(str(alt_path))
        path = alt_path
    return path


def main():
    if not DATA_FILE.exists():
        print(f"ERROR: Data file not found: {DATA_FILE}")
        print("Run the Tourangeau analysis first to generate this file.")
        print("Or place term_understanding_data.json in output/analysis/")
        sys.exit(1)

    with open(DATA_FILE) as f:
        term_data = json.load(f)

    api_key = load_api_key()
    client = anthropic.Anthropic(api_key=api_key)

    all_themes = []
    for term_name in sorted(term_data.keys()):
        probes = term_data[term_name]
        print(f"\n{'='*60}")
        print(f"Processing: {term_name} ({len(probes)} probes, {len(set(p['transcript_id'] for p in probes))} interviews)")
        print(f"{'='*60}")

        result = extract_themes_for_term(client, term_name, probes)
        all_themes.append(result)

        if result:
            risk = result.get("measurement_error_risk", "?")
            n_themes = len(result.get("themes", []))
            print(f"  Found {n_themes} themes, risk: {risk}")
            for theme in result.get("themes", []):
                align = theme.get("alignment", "?")
                print(f"    [{align}] {theme.get('label', '?')} ({theme.get('n_respondents', 0)} respondents)")

    # Save raw JSON
    json_path = OUTPUT_DIR / "term_themes.json"
    with open(json_path, "w") as f:
        json.dump(all_themes, f, indent=2)
    print(f"\nRaw themes saved: {json_path}")

    # Build review Excel
    excel_path = build_review_excel(all_themes, term_data)
    print(f"Review Excel saved: {excel_path}")

    # Print summary
    print(f"\n{'='*60}")
    print("SUMMARY")
    print(f"{'='*60}")
    for result in all_themes:
        if result is None:
            continue
        term = result.get("term", "?")
        risk = result.get("measurement_error_risk", "?")
        n_themes = len(result.get("themes", []))
        aligned = sum(1 for t in result.get("themes", []) if t.get("alignment") == "aligned")
        partial = sum(1 for t in result.get("themes", []) if t.get("alignment") == "partial")
        misaligned = sum(1 for t in result.get("themes", []) if t.get("alignment") == "misaligned")
        print(f"  {term}: {n_themes} themes (aligned:{aligned} partial:{partial} misaligned:{misaligned}) risk:{risk}")

    print(f"\nDone! Review the Excel file at: {excel_path}")


if __name__ == "__main__":
    main()
