"""
plot_agreement.py

Reads the cumulative agreement tracking log and generates a reliability graph.

Usage (from project root):
    python scripts/plot_agreement.py
    python scripts/plot_agreement.py --output output/tracking/agreement_graph.png
"""

import argparse
import json
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
TRACKING_FILE = PROJECT_ROOT / "output" / "tracking" / "agreement_tracking.json"

try:
    import matplotlib.pyplot as plt
    import matplotlib.ticker as mticker
except ImportError:
    print("ERROR: matplotlib not installed. Run: pip install matplotlib")
    sys.exit(1)


def plot_agreement(output_path: str = None):
    if output_path is None:
        output_path = str(PROJECT_ROOT / "output" / "tracking" / "agreement_graph.png")

    if not TRACKING_FILE.exists():
        print(f"ERROR: Tracking file not found: {TRACKING_FILE}")
        print("Run score_agreement.py on at least one reviewed file first.")
        sys.exit(1)

    with open(TRACKING_FILE, "r") as f:
        tracking = json.load(f)

    runs = tracking["runs"]
    if len(runs) < 1:
        print("ERROR: No runs recorded yet.")
        sys.exit(1)

    run_numbers = list(range(1, len(runs) + 1))
    agreements = [r["agreement_pct"] for r in runs]

    fig, ax = plt.subplots(figsize=(10, 6))
    ax.plot(run_numbers, agreements, "o-", color="#2F5496", linewidth=2, markersize=8, label="Agreement %")
    ax.axhspan(90, 100, alpha=0.15, color="green", label="Target zone (90-95%)")
    ax.axhline(y=90, color="green", linestyle="--", alpha=0.5)

    ax.set_xlabel("Review Iteration", fontsize=12)
    ax.set_ylabel("Agreement %", fontsize=12)
    ax.set_title("Inter-Coder Reliability: Claude vs. Human Coding", fontsize=14, fontweight="bold")
    ax.set_ylim(0, 105)
    ax.yaxis.set_major_formatter(mticker.PercentFormatter(100))
    ax.set_xticks(run_numbers)
    ax.set_xticklabels([f"Run {n}" for n in run_numbers], rotation=45, ha="right")
    ax.legend(loc="lower right")
    ax.grid(axis="y", alpha=0.3)

    for x, y in zip(run_numbers, agreements):
        ax.annotate(f"{y:.0f}%", (x, y), textcoords="offset points", xytext=(0, 12),
                     ha="center", fontsize=10, fontweight="bold")

    plt.tight_layout()
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    plt.savefig(output_path, dpi=150)
    print(f"Graph saved: {output_path}")
    plt.close()


def main():
    parser = argparse.ArgumentParser(description="Plot agreement over time.")
    parser.add_argument("--output", default=None, help="Output image path")
    args = parser.parse_args()
    plot_agreement(args.output)


if __name__ == "__main__":
    main()
