#!/bin/bash
# ===========================================================================
# run_all.sh
#
# Master script to run the full cognitive interview analysis pipeline.
# Run from the project root:
#   bash run_all.sh
#
# Prerequisites:
#   - Python 3 virtual environment activated (source venv/bin/activate)
#   - All packages installed (pip install -r requirements.txt)
#   - .env file with ANTHROPIC_API_KEY set
#   - Review files in output/reviews/
# ===========================================================================

set -e  # Exit on any error

echo "============================================================"
echo "COGNITIVE INTERVIEW PROCESSOR — FULL PIPELINE"
echo "============================================================"
echo ""

# Check we're in the right directory
if [ ! -f "config/schema.json" ]; then
    echo "ERROR: Run this from the project root (cognitive-interview-processor/)"
    exit 1
fi

# Check virtual environment
if [ -z "$VIRTUAL_ENV" ]; then
    echo "WARNING: No virtual environment detected."
    echo "  Consider running: source venv/bin/activate"
    echo ""
fi

# Check for review files
REVIEW_COUNT=$(ls output/reviews/review_*.xlsx 2>/dev/null | wc -l | tr -d ' ')
if [ "$REVIEW_COUNT" -eq "0" ]; then
    echo "ERROR: No review files found in output/reviews/"
    echo "  Run process_interview.py on your transcripts first."
    exit 1
fi
echo "Found $REVIEW_COUNT review files in output/reviews/"
echo ""

# ===========================================================================
# PHASE 1: Process individual interviews (skip if already done)
# ===========================================================================
# NOTE: This phase is run manually during the iterative coding process.
# Uncomment below to re-process a transcript:
#
# python3 scripts/process_interview.py data/transcripts/YOUR_TRANSCRIPT.docx
# python3 scripts/score_agreement.py output/reviews/YOUR_REVIEW.xlsx
# ===========================================================================

# ===========================================================================
# PHASE 2: Build pooled dataset
# ===========================================================================
echo "============================================================"
echo "PHASE 2: Building pooled dataset from all reviews"
echo "============================================================"
python3 scripts/build_pooled_dataset.py
echo ""

# ===========================================================================
# PHASE 3: Tourangeau cognitive stage classification
# ===========================================================================
echo "============================================================"
echo "PHASE 3: Classifying probes into Tourangeau stages"
echo "============================================================"
python3 scripts/classify_tourangeau.py
echo ""

# ===========================================================================
# PHASE 4: Generate all visualizations
# ===========================================================================
echo "============================================================"
echo "PHASE 4: Generating visualizations"
echo "============================================================"
python3 scripts/analyze_pooled_data.py
echo ""

# ===========================================================================
# PHASE 5: Administrative burden analysis
# ===========================================================================
echo "============================================================"
echo "PHASE 5: Classifying administrative burdens (Herd & Moynihan)"
echo "============================================================"
python3 scripts/classify_burdens.py
echo ""

# ===========================================================================
# PHASE 6: Error analysis (Type 1 / Type 2)
# ===========================================================================
echo "============================================================"
echo "PHASE 6: Analyzing Type 1 and Type 2 errors"
echo "============================================================"
python3 scripts/analyze_errors.py
echo ""

# ===========================================================================
# PHASE 7: Theme extraction (requires Claude API)
# ===========================================================================
echo "============================================================"
echo "PHASE 7: Extracting term comprehension themes (Claude API)"
echo "============================================================"

# Check for API key
if grep -q "sk-ant-your-key-here" .env 2>/dev/null; then
    echo "SKIPPING: API key not set in .env (still placeholder)."
    echo "  Set your key in .env, then run manually:"
    echo "    python3 scripts/extract_term_themes.py"
    echo "    python3 scripts/integrate_themes_stages.py"
else
    python3 scripts/extract_term_themes.py
    echo ""

    # ===========================================================================
    # PHASE 8: Theme × Stage integration (requires Claude API)
    # ===========================================================================
    echo "============================================================"
    echo "PHASE 8: Integrating themes with Tourangeau stages (Claude API)"
    echo "============================================================"
    python3 scripts/integrate_themes_stages.py
fi

echo ""
echo "============================================================"
echo "PIPELINE COMPLETE"
echo "============================================================"
echo ""
echo "Outputs:"
echo "  Excel files:    output/*.xlsx"
echo "  Visualizations: output/analysis/*.png"
echo "  Data files:     output/analysis/*.json"
echo "  Tracking:       output/tracking/agreement_tracking.json"
echo "  Schema history: config/snapshots/"
echo "  Changelog:      config/CHANGELOG.md"
echo ""
echo "Next steps:"
echo "  1. Review output/tourangeau_analysis.xlsx (Manual Review sheet)"
echo "  2. Review output/burden_analysis.xlsx (Correct? column)"
echo "  3. Review output/error_analysis.xlsx"
echo "  4. If API phases were skipped, run them manually"
echo ""
