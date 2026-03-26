# Cognitive Interview Processor

A simple, iterative tool for processing cognitive interview transcripts using the Claude API. The system identifies interview guide questions and cognitive probes from transcripts, outputs results to Excel for human review, and tracks inter-coder reliability over time.

## The Workflow

```
┌──────────────────────┐     ┌──────────────────┐     ┌──────────────────────┐
│ 1. Place .docx in    │────>│ 2. Run processor │────>│ 3. Review Excel      │
│ data/transcripts/    │     │                  │     │ (Y/N + missed items) │
└──────────────────────┘     └──────────────────┘     └──────────┬───────────┘
                                                                  │
┌──────────────────────┐     ┌──────────────────┐                │
│ 5. Edit schema,      │<────│ 4. Score         │<───────────────┘
│ repeat               │     │ agreement        │
└──────────────────────┘     └──────────────────┘
```

**Goal:** Reach 90-95% agreement between Claude's coding and your coding.

## Folder Structure

```
cognitive-interview-processor/
├── config/
│   └── schema.json             # Interview guide + instructions (edit this!)
├── data/
│   └── transcripts/            # Put .docx transcript files here
├── output/
│   ├── reviews/                # Excel review files
│   ├── tracking/               # agreement_tracking.json + graph
│   └── raw/                    # Raw API responses for debugging
├── scripts/
│   ├── process_interview.py    # Main script: transcript → Claude API → Excel
│   ├── score_agreement.py      # Scores reviewed Excel, tracks over time
│   └── plot_agreement.py       # Generates reliability graph
├── .env                        # Your API key (do not commit)
├── requirements.txt
├── README.md
└── .gitignore
```

## Setup

```bash
pip install -r requirements.txt
```

Edit `.env` and paste your Anthropic API key:
```
ANTHROPIC_API_KEY=sk-ant-your-actual-key-here
```

## Usage

All commands are run from the project root folder.

### Step 1: Process an interview
```bash
python scripts/process_interview.py data/transcripts/plPW1Zf1_processedTranscription.docx
```

This sends the transcript + schema to Claude and produces an Excel file in `output/reviews/`.

Options:
- `--schema path/to/schema.json` — use a different schema (default: `config/schema.json`)
- `--output path/to/dir/` — change output directory (default: `output/reviews/`)
- `--dry-run` — print the prompt without calling the API (useful for checking)

### Step 2: Review the Excel file

Open the Excel file in `output/reviews/`. It has 4 sheets:

1. **Review** — Claude's output. For each row, put `Y` or `N` in the yellow **Correct?** column. Add notes explaining any errors.
2. **Summary** — Auto-generated counts of questions and probes found.
3. **Missed Items** — Add any questions or probes Claude failed to identify. Fill in the pink rows with the Item Type, Item ID (from schema, or `NEW` for ad-hoc probes), and what was actually said.
4. **Agreement** — Auto-filled by `score_agreement.py`.

### Step 3: Score agreement
```bash
python scripts/score_agreement.py output/reviews/review_plPW1Zf1_processedTranscription_20260308_1430.xlsx
```

Formula: `correct / (correct + incorrect + missed)`

This updates the Agreement sheet in the Excel file and appends to the tracking log.

### Step 4: Refine the schema

Open `config/schema.json` and find the question that was misclassified or missed. Add instructions in the `additional_instructions` field:

```json
{
  "question_id": "Q2c",
  "question_text": "Please explain any barriers...",
  "additional_instructions": "The interviewer often asks this as 'tell me about any difficulties you had' rather than using the word 'barriers'. Match on meaning."
}
```

You can also update `global_instructions` at the top of the schema for broader guidance.

### Step 5: Plot progress
```bash
python scripts/plot_agreement.py
```

Generates `output/tracking/agreement_graph.png` showing your reliability trend.

## Editing the Schema

The `config/schema.json` file has two main areas you'll edit:

1. **`global_instructions`** — General guidance for Claude about how to analyze transcripts. Good for things like "the interviewer's name is Jack" or "responses are often conversational."

2. **`additional_instructions`** per question — Specific guidance for tricky questions. Copy text from your Excel reviewer notes and paste here to fix recurring errors.

## Tips

- Start with `--dry-run` to see what prompt Claude will receive
- Low-confidence items are good candidates for schema refinement
- The tracking log keeps a history of all runs at `output/tracking/agreement_tracking.json`
- Old transcripts from a previous guide version may not match new routing — that's expected
- The "Schema Action Taken" column on the Missed Items sheet is for your own notes about what you changed
