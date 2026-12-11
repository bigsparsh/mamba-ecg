"""Figures for the progress report. Run from the project root:  .venv/Scripts/python.exe report/make_figures.py
All numbers are read from the recorded result files in outputs/ (or typed from them where noted)."""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "report" / "figures"
OUT.mkdir(parents=True, exist_ok=True)
plt.rcParams.update({"font.family": "serif", "font.serif": ["Times New Roman", "DejaVu Serif"], "font.size": 11})
BLUE, GREY, INK = "#1f5fbf", "#8c8c8c", "#222222"


def architecture():
    fig, ax = plt.subplots(figsize=(8.2, 5.6))
    ax.set_xlim(0, 100); ax.set_ylim(0, 72); ax.axis("off")

    def box(x, y, w, h, title, lines, accent=False):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.4,rounding_size=1.2",
                                    fc="#e8f0fb" if accent else "white", ec=BLUE if accent else INK, lw=1.6 if accent else 1.0))
        ax.text(x + w / 2, y + h - 2.6, title, ha="center", va="top", fontsize=11, weight="bold", color=INK)
        for i, l in enumerate(lines):
            ax.text(x + w / 2, y + h - 6.6 - 3.4 * i, l, ha="center", va="top", fontsize=9, color="#444444")

    def arrow(x0, y0, x1, y1):
        ax.annotate("", xy=(x1, y1), xytext=(x0, y0), arrowprops=dict(arrowstyle="-|>", color=INK, lw=1.0))

    cols = [17, 50, 83]; w = 30
    ins = [("Raw beat", ["256 samples at 360 Hz", "+ patient-relative channel"]),
           ("Superlet scalogram", ["32 frequencies x 64 time bins", "+ patient-relative channel"]),
           ("RR features", ["previous, next, local RR, ratio", "scaled by the record mean RR"])]
    enc = [("Mamba (1D)", ["64 patch tokens", "2 Mamba blocks"]),
           ("Vision Mamba (2D)", ["64 patch tokens (8 x 4)", "2 bidirectional Mamba blocks"]),
           ("RR token", ["linear projection", "1 token"])]
    for c, (t, l) in zip(cols, ins):
        box(c - w / 2, 56, w, 13, t, l)
    for c, (t, l) in zip(cols, enc):
        box(c - w / 2, 36, w, 13, t, l)
        arrow(c, 55.6, c, 49.4)
        arrow(c, 35.6, c, 28.4)
    box(2, 18, 96, 10, "Cross-modal fusion", ["129 concatenated tokens, 2 bidirectional Mamba blocks (Mamba-2 SSD)"])
    arrow(50, 17.6, 50, 12.4)
    box(25, 2, 50, 10, "Per-modality pooling, linear, softmax", ["5 AAMI classes, trained with focal loss"], accent=True)
    fig.savefig(OUT / "fig_architecture.png", dpi=220, bbox_inches="tight"); plt.close(fig)


def efficiency():
    r = json.load(open(ROOT / "outputs/kaggle_seq/outputs/results.json"))["efficiency"]
    df = pd.DataFrame(r)
    fig, axs = plt.subplots(1, 2, figsize=(8, 3.3))
    for name, c in (("bi-Mamba (ssd)", BLUE), ("Transformer layer", GREY)):
        d = df[df.mixer == name]
        lab = "Bidirectional Mamba (SSD)" if "Mamba" in name else "Transformer encoder layer"
        axs[0].plot(d.L, d["ms/batch8"], "o-", color=c, label=lab)
        axs[1].plot(d.L, d["peak MiB"], "o-", color=c, label=lab)
    for a, t in zip(axs, ("Time per batch of 8 (ms)", "Peak GPU memory (MiB)")):
        a.set_xscale("log", base=2); a.set_xlabel("Sequence length L (tokens)"); a.set_title(t, fontsize=11)
        a.set_xticks([128, 512, 2048, 8192]); a.set_xticklabels(["128", "512", "2048", "8192"]); a.grid(color="#dddddd")
        for s in ("top", "right"): a.spines[s].set_visible(False)
    axs[0].set_yscale("log"); axs[1].set_ylim(0, 800)
    axs[0].legend(frameon=False, fontsize=9)
    fig.tight_layout(); fig.savefig(OUT / "fig_efficiency.png", dpi=220, bbox_inches="tight"); plt.close(fig)


def confusion():
    """DS2 confusion matrix of the final model, seed 0 (computed from the saved test predictions)."""
    import numpy as np
    cm = np.array(json.load(open(ROOT / "outputs" / "kaggle_plain" / "outputs" / "plain_none_ds2_metrics.json", encoding="utf-8"))["seeds"]["0"]["cm"])
    frac = cm / cm.sum(1, keepdims=True)
    fig, ax = plt.subplots(figsize=(4.6, 4.0))
    ax.imshow(frac, cmap="Blues", vmin=0, vmax=1)
    C = list("NSVFQ")
    for i in range(5):
        for j in range(5):
            ax.text(j, i, f"{cm[i, j]:,}\n{frac[i, j]:.2f}", ha="center", va="center", fontsize=9,
                    color="white" if frac[i, j] > 0.6 else INK)
    ax.set_xticks(range(5)); ax.set_xticklabels(C); ax.set_yticks(range(5)); ax.set_yticklabels(C)
    ax.set_xlabel("Predicted class"); ax.set_ylabel("True class")
    fig.savefig(OUT / "fig_confusion.png", dpi=220, bbox_inches="tight"); plt.close(fig)


if __name__ == "__main__":
    architecture(); efficiency(); confusion()
    print("figures written to", OUT)
