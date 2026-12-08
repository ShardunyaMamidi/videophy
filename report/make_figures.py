"""Generate all report figures from results.csv and fidelity.csv."""
import csv, collections
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

OUT = "report/figures/"
MS = ["baseline", "teacache", "easycache"]
LAB = {"baseline": "No cache", "teacache": "TeaCache", "easycache": "EasyCache"}
COL = {"baseline": "#2a78d6", "teacache": "#eb6834", "easycache": "#1baf7a"}
INK, INK2, GRID = "#0b0b0b", "#52514e", "#e4e3df"

plt.rcParams.update({
    "font.family": "Calibri", "font.size": 11, "axes.edgecolor": INK2, "axes.labelcolor": INK,
    "xtick.color": INK2, "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True,
    "savefig.dpi": 220, "savefig.bbox": "tight", "figure.facecolor": "white",
})

r = list(csv.DictReader(open("gen_videos_baseline/results.csv", newline="", encoding="utf-8")))
T = {m: np.array([float(x["gen_time_" + m]) for x in r]) for m in MS}
SA = {m: np.array([float(x["sa_" + m]) for x in r]) for m in MS}

def bar(ax, x, h, w, color):
    ax.bar(x, h, w, color=color, edgecolor="white", linewidth=1.2)

# Fig 2: median generation time
fig, ax = plt.subplots(figsize=(6.2, 3.4))
med = [np.median(T[m]) for m in MS]
q1 = [np.percentile(T[m], 25) for m in MS]; q3 = [np.percentile(T[m], 75) for m in MS]
for i, m in enumerate(MS):
    bar(ax, i, med[i], 0.55, COL[m])
    ax.vlines(i, q1[i], q3[i], color=INK2, linewidth=1.4)
    ax.hlines([q1[i], q3[i]], i - 0.06, i + 0.06, color=INK2, linewidth=1.4)
    ax.text(i + 0.31, med[i], f"{med[i]:.0f} s", va="center", ha="left", color=INK, fontsize=11, fontweight="bold")
ax.set_xticks(range(3), [LAB[m] for m in MS]); ax.set_ylabel("Median generation time (s)")
ax.set_xlim(-0.5, 2.9); ax.grid(axis="x", visible=False)
ax.set_title("Median time per video, whiskers show the interquartile range", fontsize=11, color=INK2, loc="left")
fig.savefig(OUT + "fig_median_time.png"); plt.close(fig)

# Fig 3: per-prompt grouped bars
fig, ax = plt.subplots(figsize=(6.5, 3.4))
x = np.arange(30); w = 0.28
for k, m in enumerate(MS):
    ax.bar(x + (k - 1) * w, T[m], w, color=COL[m], label=LAB[m], edgecolor="white", linewidth=0.4)
ax.set_xticks(x, [f"{i}" for i in range(30)], fontsize=8)
ax.set_xlabel("Prompt index"); ax.set_ylabel("Generation time (s)")
ax.set_xlim(-0.6, 29.6); ax.grid(axis="x", visible=False)
ax.legend(frameon=False, ncol=3, loc="lower left", bbox_to_anchor=(0, 1.0), fontsize=10)
fig.savefig(OUT + "fig_per_prompt_time.png"); plt.close(fig)

# Fig 4: distribution (strip + median)
fig, ax = plt.subplots(figsize=(6.2, 3.4))
rng = np.random.default_rng(0)
for i, m in enumerate(MS):
    jit = rng.uniform(-0.13, 0.13, 30)
    ax.scatter(np.full(30, i) + jit, T[m], s=34, color=COL[m], edgecolor="white", linewidth=0.8, zorder=3)
    ax.hlines(np.median(T[m]), i - 0.25, i + 0.25, color=INK, linewidth=2, zorder=4)
    ax.text(i + 0.28, np.median(T[m]), f"median {np.median(T[m]):.0f} s", va="center", fontsize=9.5, color=INK)
ax.set_yscale("log"); ax.set_yticks([400, 600, 1000, 2000, 4000, 8000], ["400", "600", "1000", "2000", "4000", "8000"])
ax.minorticks_off()
ax.set_xticks(range(3), [LAB[m] for m in MS]); ax.set_ylabel("Generation time (s, log scale)")
ax.set_xlim(-0.5, 2.95); ax.grid(axis="x", visible=False)
fig.savefig(OUT + "fig_time_distribution.png"); plt.close(fig)

# Fig 5: per-prompt speed-up vs baseline
fig, ax = plt.subplots(figsize=(6.5, 3.2))
for m, off in [("teacache", -0.15), ("easycache", 0.15)]:
    sp = T["baseline"] / T[m]
    ax.scatter(np.arange(30) + off, sp, s=30, color=COL[m], edgecolor="white", linewidth=0.8, label=LAB[m], zorder=3)
ax.axhline(1, color=INK2, linewidth=1.2, linestyle="--")
ax.text(29.8, 1.05, "same speed as no cache", ha="right", va="bottom", fontsize=9, color=INK2)
ax.set_yscale("log", base=2); ax.set_yticks([0.125, 0.25, 0.5, 1, 2, 4, 8, 16], ["0.125×", "0.25×", "0.5×", "1×", "2×", "4×", "8×", "16×"])
ax.minorticks_off()
ax.set_xticks(range(30), [str(i) for i in range(30)], fontsize=8); ax.set_xlim(-0.8, 29.8)
ax.set_xlabel("Prompt index"); ax.set_ylabel("Speed-up vs no cache")
ax.grid(axis="x", visible=False); ax.legend(frameon=False, loc="upper left", ncol=2, fontsize=10)
fig.savefig(OUT + "fig_speedup.png"); plt.close(fig)

# Fig 6: SA score distribution
fig, ax = plt.subplots(figsize=(6.2, 3.0))
levels = [1, 2, 3, 4, 5]; w = 0.26
for k, m in enumerate(MS):
    cnt = [int((SA[m] == l).sum()) for l in levels]
    ax.bar(np.arange(5) + (k - 1) * w, cnt, w, color=COL[m], label=LAB[m], edgecolor="white", linewidth=1)
    for j, c in enumerate(cnt):
        if c: ax.text(j + (k - 1) * w, c + 0.4, str(c), ha="center", fontsize=9, color=INK)
ax.set_xticks(range(5), [str(l) for l in levels]); ax.set_xlabel("Semantic adherence score (AutoEval)")
ax.set_ylabel("Number of videos"); ax.set_ylim(0, 27); ax.grid(axis="x", visible=False)
ax.legend(frameon=False, loc="upper right", fontsize=10)
fig.savefig(OUT + "fig_sa_distribution.png"); plt.close(fig)

# Fig 7: fidelity vs baseline (PSNR)
fd = list(csv.DictReader(open("report/fidelity.csv")))
fig, ax = plt.subplots(figsize=(6.5, 2.9))
for m, off in [("teacache", -0.15), ("easycache", 0.15)]:
    ax.scatter(np.arange(30) + off, [float(d["psnr_" + m]) for d in fd], s=28, color=COL[m], edgecolor="white", linewidth=0.8, label=LAB[m], zorder=3)
ax.axhspan(20, 35, color="#f1f0ec", zorder=0)
ax.text(29.6, 27.5, "above 20 dB: the range caching papers report for same-seed outputs", ha="right", va="center", fontsize=9, color=INK2)
ax.set_ylim(0, 36); ax.set_xticks(range(30), [str(i) for i in range(30)], fontsize=8); ax.set_xlim(-0.8, 29.8)
ax.set_xlabel("Prompt index"); ax.set_ylabel("PSNR vs no cache (dB)"); ax.grid(axis="x", visible=False)
ax.legend(frameon=False, loc="upper left", ncol=2, fontsize=10)
fig.savefig(OUT + "fig_psnr.png"); plt.close(fig)

# Fig 1: pipeline diagram
fig, ax = plt.subplots(figsize=(6.5, 3.7)); ax.set_xlim(0, 130); ax.set_ylim(0, 60); ax.axis("off")
def box(x, y, w, h, text, ec):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.3,rounding_size=1.5", fc="white", ec=ec, lw=1.6))
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=9, color=INK)
def arrow(x1, y1, x2, y2):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>", mutation_scale=11, color=INK2, lw=1.2, shrinkA=0, shrinkB=0))
box(1, 41, 27, 13, "VideoPhy-2 prompts\n(first 30, upsampled)", INK2)
box(35, 41, 27, 13, "Wan2.1 T2V-1.3B\n832×480, 81 frames", INK2)
arrow(28.5, 47.5, 34.5, 47.5)
ys = [49, 36, 23]
for k, m in enumerate(MS):
    box(70, ys[k], 22, 9, LAB[m], COL[m])
    arrow(62.5, 47.5, 69.5, ys[k] + 4.5)
    arrow(92.5, ys[k] + 4.5, 101.5, 37)
box(102, 30, 27, 14, "90 videos +\ngeneration time", INK2)
box(70, 2, 30, 13, "VideoPhy-2-AutoEval\n(8-bit) → SA and PC", INK2)
box(35, 2, 27, 13, "Compare time\nwith SA and PC", INK2)
arrow(115.5, 29.5, 100.5, 10)
arrow(69.5, 8.5, 62.5, 8.5)
fig.savefig(OUT + "fig_pipeline.png"); plt.close(fig)
print("done")
