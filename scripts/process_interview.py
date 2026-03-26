"""
process_interview.py

Reads a .docx interview transcript, sends it to the Claude API along with the
interview guide schema, and produces an Excel file for human review.

Usage (from project root):
    python scripts/process_interview.py data/transcripts/interview_001.docx
    python scripts/process_interview.py data/transcripts/interview_001.docx --dry-run
"""

import argparse
import json
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path

# Resolve project root (one level up from scripts/)
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_SCHEMA = PROJECT_ROOT / "config" / "schema.json"
DEFAULT_OUTPUT = PROJECT_ROOT / "output" / "reviews"
RAW_OUTPUT = PROJECT_ROOT / "output" / "raw"
SNAPSHOTS_DIR = PROJECT_ROOT / "config" / "snapshots"
TRACKING_FILE = PROJECT_ROOT / "output" / "tracking" / "agreement_tracking.json"

try:
    import anthropic
except ImportError:
    print("ERROR: anthropic package not installed. Run: pip install anthropic")
    sys.exit(1)

try:
    from docx import Document
except ImportError:
    print("ERROR: python-docx package not installed. Run: pip install python-docx")
    sys.exit(1)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: openpyxl package not installed. Run: pip install openpyxl")
    sys.exit(1)


# ---------------------------------------------------------------------------
# 1. Read transcript
# ---------------------------------------------------------------------------

def read_transcript(docx_path: str) -> str:
    doc = Document(docx_path)
    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
    return "\n".join(paragraphs)


# ---------------------------------------------------------------------------
# 2. Load schema
# ---------------------------------------------------------------------------

def load_schema(schema_path: str) -> dict:
    with open(schema_path, "r") as f:
        return json.load(f)


def get_run_number() -> int:
    """Determine the next run number from the tracking log."""
    if TRACKING_FILE.exists():
        with open(TRACKING_FILE, "r") as f:
            tracking = json.load(f)
        return len(tracking.get("runs", [])) + 1
    return 1


def snapshot_schema(schema_path: str, schema: dict, run_number: int) -> str:
    """Save a timestamped copy of the schema used for this run."""
    SNAPSHOTS_DIR.mkdir(parents=True, exist_ok=True)
    version = schema.get("schema_version", "unknown")
    snapshot_name = f"schema_v{version}_run{run_number}.json"
    snapshot_path = SNAPSHOTS_DIR / snapshot_name
    shutil.copy2(schema_path, str(snapshot_path))
    print(f"Schema snapshot saved: {snapshot_path}")
    return snapshot_name


def build_question_reference(schema: dict) -> str:
    lines = []
    for section in schema["sections"]:
        lines.append(f"\n=== {section['section_name']} (applies to: {section['applies_to']}) ===")
        for q in section["questions"]:
            qid = q["question_id"]
            lines.append(f"\n[{qid}] {q['question_text']}")
            if q.get("condition"):
                lines.append(f"  Condition: {q['condition']}")
            if q.get("routing"):
                lines.append(f"  Routing: {q['routing']}")
            if q.get("additional_instructions"):
                lines.append(f"  Instructions: {q['additional_instructions']}")
            for probe in q.get("cognitive_probes", []):
                lines.append(f"  Probe [{probe['probe_id']}] ({probe['probe_type']}): {probe['probe_text']}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# 3. Build prompt and call Claude API
# ---------------------------------------------------------------------------

def build_prompt(transcript: str, schema: dict) -> str:
    question_ref = build_question_reference(schema)
    global_instructions = schema.get("global_instructions", "")
    routing_rules = "\n".join(schema.get("routing_logic", {}).get("rules", []))

    prompt = f"""{global_instructions}

INTERVIEW GUIDE REFERENCE
==========================
{question_ref}

ROUTING LOGIC
==========================
{routing_rules}

IMPORTANT NOTES:
- The interviewer may not read questions word-for-word. Match questions by meaning, not exact text.
- Some transcripts were collected with an older version of this guide. Questions may not match perfectly.
- A cognitive probe is a follow-up question about HOW or WHY the respondent answered, not a new topic.
- If a question from the guide was NOT asked, do not include it in your output.
- If a probe was NOT asked, do not include it.
- Only report what actually appears in the transcript.

YOUR TASK:
Analyze the following transcript and return a JSON array. Each element represents one item identified in the transcript (either a main question or a cognitive probe).

Return ONLY valid JSON with no other text. Use this exact structure:

[
  {{
    "item_type": "question" or "probe",
    "item_id": "Q1" or "Q1_P1" (use IDs from the guide above),
    "parent_question_id": null for questions, or the parent question ID for probes (e.g. "Q1"),
    "guide_text": "the question/probe text from the interview guide",
    "transcript_text": "what the interviewer actually said (quote or close paraphrase from transcript)",
    "respondent_answer": "summary of what the respondent said in response",
    "track": "all", "AC", or "NC" (which track this belongs to),
    "section": "section name from the guide",
    "confidence": "high", "medium", or "low" (how confident you are in this match),
    "notes": "any relevant notes, e.g. why confidence is low, or if wording differed significantly"
  }}
]

TRANSCRIPT
==========================
{transcript}
"""
    return prompt


def call_claude_api(prompt: str) -> str:
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        env_path = PROJECT_ROOT / ".env"
        if env_path.exists():
            with open(env_path) as f:
                for line in f:
                    line = line.strip()
                    if line.startswith("ANTHROPIC_API_KEY="):
                        api_key = line.split("=", 1)[1].strip().strip('"').strip("'")
                        os.environ["ANTHROPIC_API_KEY"] = api_key
                        break

    if not api_key:
        print("ERROR: ANTHROPIC_API_KEY not found.")
        print(f"Set it in {PROJECT_ROOT / '.env'} as:")
        print('  ANTHROPIC_API_KEY=sk-ant-...')
        sys.exit(1)

    client = anthropic.Anthropic(api_key=api_key)

    print("Sending transcript to Claude API...")
    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=8000,
        messages=[{"role": "user", "content": prompt}],
    )

    response_text = ""
    for block in message.content:
        if hasattr(block, "text"):
            response_text += block.text

    return response_text


def parse_claude_response(response_text: str) -> list:
    text = response_text.strip()
    if text.startswith("```"):
        text = text.split("\n", 1)[1] if "\n" in text else text[3:]
    if text.endswith("```"):
        text = text[:-3]
    text = text.strip()
    if text.startswith("json"):
        text = text[4:].strip()

    try:
        results = json.loads(text)
        if isinstance(results, list):
            return results
        else:
            print("WARNING: Claude returned JSON but not a list. Wrapping in list.")
            return [results]
    except json.JSONDecodeError as e:
        print(f"ERROR: Could not parse Claude's response as JSON: {e}")
        print(f"Raw response saved to {RAW_OUTPUT / 'raw_response.txt'}")
        RAW_OUTPUT.mkdir(parents=True, exist_ok=True)
        with open(RAW_OUTPUT / "raw_response.txt", "w") as f:
            f.write(response_text)
        sys.exit(1)


# ---------------------------------------------------------------------------
# 4. Generate Excel output
# ---------------------------------------------------------------------------

def generate_excel(results: list, schema: dict, transcript_name: str, output_dir: Path,
                   run_number: int = 0, snapshot_name: str = ""):
    wb = Workbook()

    # Styles
    header_font = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="2F5496")
    review_fill = PatternFill("solid", fgColor="FFF2CC")
    wrap = Alignment(wrap_text=True, vertical="top")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    # ---- Sheet 1: Review ----
    ws = wb.active
    ws.title = "Review"

    headers = [
        "Row #", "Item Type", "Item ID", "Parent Question", "Track",
        "Section", "Guide Text", "Transcript Text (Claude)",
        "Respondent Answer (Claude)", "Confidence", "Claude Notes",
        "Correct? (Y/N)", "Reviewer Notes",
    ]

    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = wrap
        cell.border = thin_border

    for row_idx, item in enumerate(results, 2):
        ws.cell(row=row_idx, column=1, value=row_idx - 1).border = thin_border
        ws.cell(row=row_idx, column=2, value=item.get("item_type", "")).border = thin_border
        ws.cell(row=row_idx, column=3, value=item.get("item_id", "")).border = thin_border
        ws.cell(row=row_idx, column=4, value=item.get("parent_question_id", "")).border = thin_border
        ws.cell(row=row_idx, column=5, value=item.get("track", "")).border = thin_border
        ws.cell(row=row_idx, column=6, value=item.get("section", "")).border = thin_border
        ws.cell(row=row_idx, column=7, value=item.get("guide_text", "")).border = thin_border
        ws.cell(row=row_idx, column=8, value=item.get("transcript_text", "")).border = thin_border
        ws.cell(row=row_idx, column=9, value=item.get("respondent_answer", "")).border = thin_border
        ws.cell(row=row_idx, column=10, value=item.get("confidence", "")).border = thin_border
        ws.cell(row=row_idx, column=11, value=item.get("notes", "")).border = thin_border

        correct_cell = ws.cell(row=row_idx, column=12, value="")
        correct_cell.fill = review_fill
        correct_cell.border = thin_border
        notes_cell = ws.cell(row=row_idx, column=13, value="")
        notes_cell.fill = review_fill
        notes_cell.border = thin_border

        for col_idx in range(1, len(headers) + 1):
            ws.cell(row=row_idx, column=col_idx).alignment = wrap

    col_widths = [6, 10, 12, 14, 8, 22, 40, 40, 40, 10, 30, 12, 30]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    # ---- Sheet 2: Summary ----
    ws2 = wb.create_sheet("Summary")
    ws2.cell(row=1, column=1, value="Interview Summary").font = Font(name="Arial", bold=True, size=14)
    ws2.cell(row=2, column=1, value=f"Transcript: {transcript_name}")
    ws2.cell(row=3, column=1, value=f"Processed: {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    ws2.cell(row=4, column=1, value=f"Schema version: {schema.get('schema_version', 'unknown')}")
    ws2.cell(row=5, column=1, value=f"Run number: {run_number}")
    ws2.cell(row=6, column=1, value=f"Schema snapshot: {snapshot_name}")

    questions_found = [r for r in results if r.get("item_type") == "question"]
    probes_found = [r for r in results if r.get("item_type") == "probe"]
    high_conf = [r for r in results if r.get("confidence") == "high"]
    med_conf = [r for r in results if r.get("confidence") == "medium"]
    low_conf = [r for r in results if r.get("confidence") == "low"]

    summary_data = [
        ("", ""),
        ("Total items identified", len(results)),
        ("Questions identified", len(questions_found)),
        ("Probes identified", len(probes_found)),
        ("", ""),
        ("Confidence breakdown:", ""),
        ("  High confidence", len(high_conf)),
        ("  Medium confidence", len(med_conf)),
        ("  Low confidence", len(low_conf)),
        ("", ""),
        ("Questions found:", ""),
    ]
    for q in questions_found:
        summary_data.append((f"  {q.get('item_id', '?')}", q.get("guide_text", "")[:80]))

    for row_idx, (label, value) in enumerate(summary_data, 8):
        ws2.cell(row=row_idx, column=1, value=label)
        ws2.cell(row=row_idx, column=2, value=value)
    ws2.column_dimensions["A"].width = 30
    ws2.column_dimensions["B"].width = 80

    # ---- Sheet 3: Missed Items ----
    ws_missed = wb.create_sheet("Missed Items")

    missed_headers = [
        "Row #", "Item Type (question/probe)", "Item ID (from guide, or NEW)",
        "Parent Question ID", "What Interviewer Said", "What Respondent Said",
        "Why Claude Missed It", "Schema Action Taken",
    ]
    missed_header_fill = PatternFill("solid", fgColor="C00000")
    missed_header_font = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    missed_data_fill = PatternFill("solid", fgColor="FCE4EC")

    for col_idx, header in enumerate(missed_headers, 1):
        cell = ws_missed.cell(row=1, column=col_idx, value=header)
        cell.font = missed_header_font
        cell.fill = missed_header_fill
        cell.alignment = wrap
        cell.border = thin_border

    for row_idx in range(2, 32):
        ws_missed.cell(row=row_idx, column=1, value=row_idx - 1).border = thin_border
        for col_idx in range(2, len(missed_headers) + 1):
            cell = ws_missed.cell(row=row_idx, column=col_idx, value="")
            cell.fill = missed_data_fill
            cell.border = thin_border
            cell.alignment = wrap

    missed_col_widths = [6, 22, 22, 18, 40, 40, 35, 35]
    for i, w in enumerate(missed_col_widths, 1):
        ws_missed.column_dimensions[get_column_letter(i)].width = w
    ws_missed.freeze_panes = "A2"

    ws_missed.cell(row=33, column=1, value="INSTRUCTIONS:").font = Font(name="Arial", bold=True, italic=True)
    ws_missed.cell(row=34, column=1, value="Add any questions or probes Claude failed to identify from the transcript.")
    ws_missed.cell(row=35, column=1, value="Item ID: Use the ID from config/schema.json (e.g. Q2c, Q3_P1). Use 'NEW' for ad-hoc probes not in the guide.")
    ws_missed.cell(row=36, column=1, value="Schema Action Taken: Note what you changed in config/schema.json to fix this (e.g. 'added phrasing variant to Q2c additional_instructions').")
    for r in range(33, 37):
        ws_missed.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(missed_headers))

    # ---- Sheet 4: Agreement ----
    ws3 = wb.create_sheet("Agreement")
    ws3.cell(row=1, column=1, value="Agreement Score").font = Font(name="Arial", bold=True, size=14)
    ws3.cell(row=2, column=1, value="Fill in 'Correct? (Y/N)' on Review sheet AND add missed items on Missed Items sheet,")
    ws3.cell(row=3, column=1, value="then run: python scripts/score_agreement.py output/reviews/<this_file>.xlsx")
    ws3.cell(row=4, column=1, value="Formula: correct / (correct + incorrect + missed)").font = Font(name="Arial", italic=True, size=10)
    ws3.cell(row=6, column=1, value="Total items reviewed:").font = Font(name="Arial", bold=True)
    ws3.cell(row=6, column=2, value="(auto-filled by score_agreement.py)")
    ws3.cell(row=7, column=1, value="Correct:").font = Font(name="Arial", bold=True)
    ws3.cell(row=8, column=1, value="Incorrect:").font = Font(name="Arial", bold=True)
    ws3.cell(row=9, column=1, value="Missed (from Missed Items):").font = Font(name="Arial", bold=True)
    ws3.cell(row=10, column=1, value="Agreement %:").font = Font(name="Arial", bold=True, size=13)
    ws3.column_dimensions["A"].width = 35
    ws3.column_dimensions["B"].width = 40

    # Save
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M")
    filename = f"review_{Path(transcript_name).stem}_{timestamp}.xlsx"
    filepath = output_dir / filename
    wb.save(str(filepath))
    print(f"Excel review file saved: {filepath}")
    return str(filepath)


# ---------------------------------------------------------------------------
# 5. Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Process a cognitive interview transcript using the Claude API."
    )
    parser.add_argument("transcript", help="Path to the .docx transcript file")
    parser.add_argument("--schema", default=str(DEFAULT_SCHEMA), help=f"Path to schema JSON (default: {DEFAULT_SCHEMA})")
    parser.add_argument("--output", default=str(DEFAULT_OUTPUT), help=f"Output directory (default: {DEFAULT_OUTPUT})")
    parser.add_argument("--dry-run", action="store_true", help="Build prompt and print it without calling the API")
    args = parser.parse_args()

    if not Path(args.transcript).exists():
        print(f"ERROR: Transcript not found: {args.transcript}")
        sys.exit(1)
    if not Path(args.schema).exists():
        print(f"ERROR: Schema not found: {args.schema}")
        sys.exit(1)

    print(f"Reading transcript: {args.transcript}")
    transcript = read_transcript(args.transcript)
    print(f"  {len(transcript)} characters read")

    print(f"Loading schema: {args.schema}")
    schema = load_schema(args.schema)

    run_number = get_run_number()
    schema_version = schema.get("schema_version", "unknown")
    print(f"  Schema version: {schema_version}")
    print(f"  Run number: {run_number}")

    prompt = build_prompt(transcript, schema)
    print(f"  Prompt length: {len(prompt)} characters")

    if args.dry_run:
        print("\n--- DRY RUN: Prompt below ---\n")
        print(prompt)
        return

    # Snapshot the schema before processing
    snapshot_name = snapshot_schema(args.schema, schema, run_number)

    response_text = call_claude_api(prompt)

    RAW_OUTPUT.mkdir(parents=True, exist_ok=True)
    raw_path = RAW_OUTPUT / f"raw_response_run{run_number}.json"
    with open(raw_path, "w") as f:
        f.write(response_text)
    print(f"Raw API response saved: {raw_path}")

    results = parse_claude_response(response_text)
    print(f"Parsed {len(results)} items from Claude's response")

    output_dir = Path(args.output)
    excel_path = generate_excel(
        results, schema, args.transcript, output_dir,
        run_number=run_number, snapshot_name=snapshot_name,
    )
    print(f"\nDone! Review the Excel file and fill in the 'Correct?' column.")
    print(f"Then run: python scripts/score_agreement.py {excel_path}")


if __name__ == "__main__":
    main()
