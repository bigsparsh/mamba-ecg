"""Single-column (3.4 in) figures for the IEEE paper. Run from the project root:
    .venv/Scripts/python.exe paper/make_paper_figures.py"""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "paper" / "figures"
OUT.mkdir(parents=True, exist_ok=True)
plt.rcParams.update({"font.family": "serif", "font.serif": ["Times New Roman", "DejaVu Serif"], "font.size": 8})
BLUE, GREY, INK = "#1f5fbf", "#8c8c8c", "#222222"


def architecture():
    fig, ax = plt.subplots(figsize=(3.4, 3.3))
    ax.set_xlim(0, 100); ax.set_ylim(0, 100); ax.axis("off")

    def box(x, y, w, h, title, sub, accent=False):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.3,rounding_size=1.5",
                                    fc="#e8f0fb" if accent else "white", ec=BLUE if accent else INK, lw=1.1 if accent else 0.7))
        ax.text(x + w / 2, y + h * 0.66, title, ha="center", va="center", fontsize=7.5, weight="bold", color=INK)
        ax.text(x + w / 2, y + h * 0.28, sub, ha="center", va="center", fontsize=6.3, color="#444444")

    def arrow(x0, y0, x1, y1):
        ax.annotate("", xy=(x1, y1), xytext=(x0, y0), arrowprops=dict(arrowstyle="-|>", color=INK, lw=0.7, mutation_scale=7))

    cols, w = [17, 50, 83], 31
    for c, t, s in zip(cols, ["Raw beat", "Superlet map", "RR features"],
                       ["256 samples + rel.", "32 x 64 + rel.", "4 values"]):
        box(c - w / 2, 83, w, 14, t, s)
    for c, t, s in zip(cols, ["Mamba", "Vision Mamba", "RR token"],
                       ["64 tokens, 2 blocks", "64 tokens, 2 bi-blocks", "1 token"]):
        box(c - w / 2, 58, w, 14, t, s)
        arrow(c, 82.5, c, 72.5); arrow(c, 57.5, c, 47.5)
    box(1.5, 33, 97, 14, "Cross-modal fusion", "129 tokens, 2 bidirectional Mamba-2 (SSD) blocks")
    arrow(50, 32.5, 50, 22.5)
    box(15, 8, 70, 14, "Per-modality pooling, linear, softmax", "5 AAMI classes, focal loss", accent=True)
    fig.savefig(OUT / "fig_architecture.png", dpi=300, bbox_inches="tight", pad_inches=0.02); plt.close(fig)


def efficiency():
    df = pd.DataFrame(json.load(open(ROOT / "outputs/kaggle_seq/outputs/results.json"))["efficiency"])
    fig, ax = plt.subplots(figsize=(3.4, 1.95))
    for name, c, m, lab in (("bi-Mamba (ssd)", BLUE, "o", "Bidirectional Mamba (SSD)"), ("Transformer layer", GREY, "s", "Transformer encoder layer")):
        d = df[df.mixer == name]
        ax.plot(d.L, d["ms/batch8"], marker=m, ms=3.5, color=c, lw=1, label=lab)
    ax.set_xscale("log", base=2); ax.set_yscale("log")
    ax.set_xticks([128, 512, 2048, 8192]); ax.set_xticklabels(["128", "512", "2048", "8192"])
    ax.set_xlabel("Sequence length (tokens)"); ax.set_ylabel("Time per batch of 8 (ms)")
    ax.grid(color="#dddddd", lw=0.5)
    for s in ("top", "right"): ax.spines[s].set_visible(False)
    ax.legend(frameon=False, fontsize=7)
    fig.savefig(OUT / "fig_efficiency.png", dpi=300, bbox_inches="tight", pad_inches=0.02); plt.close(fig)


def confusion():
    import numpy as np
    cm = np.array(json.load(open(ROOT / "outputs" / "kaggle_plain" / "outputs" / "plain_none_ds2_metrics.json", encoding="utf-8"))["seeds"]["0"]["cm"])  # final model, seed 0, DS2
    frac = cm / cm.sum(1, keepdims=True)
    fig, ax = plt.subplots(figsize=(2.6, 2.3))
    ax.imshow(frac, cmap="Blues", vmin=0, vmax=1)
    C = list("NSVFQ")
    for i in range(5):
        for j in range(5):
            ax.text(j, i, f"{cm[i, j]}\n{frac[i, j]:.2f}", ha="center", va="center", fontsize=5.8,
                    color="white" if frac[i, j] > 0.6 else INK)
    ax.set_xticks(range(5)); ax.set_xticklabels(C); ax.set_yticks(range(5)); ax.set_yticklabels(C)
    ax.set_xlabel("Predicted"); ax.set_ylabel("True")
    fig.savefig(OUT / "fig_confusion.png", dpi=300, bbox_inches="tight", pad_inches=0.02); plt.close(fig)


if __name__ == "__main__":
    architecture(); efficiency(); confusion()
    print("figures written to", OUT)
