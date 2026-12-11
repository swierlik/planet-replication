"""Poster figures for Claims 2 and 3, for the all-claims poster (build_poster_all_claims.py).

    python report/scripts/poster_figures_claims.py

Writes report/poster/fig_planner.png (Claim 3, redrawn at poster scale from runs/study) and
report/poster/fig_claim2.png (Claim 2: the report's figures/claim2_memory.pdf rasterised at 300 dpi, since its raw
paired returns are not in the repository).
"""
import subprocess

import numpy as np

import planner  # noqa: E402  (sets the report's rcParams; poster_figures below overrides them)
import poster_figures as pf
from matplotlib import pyplot as plt
from matplotlib.lines import Line2D

from common import FIGURES, INK2, REPORT, TASKS

OUT = REPORT / "poster"
PLANNER_SLOT = (703, 400)  # points: one poster column wide


def planner_figure():
    root = REPORT.parent / "runs" / "study"
    rng = np.random.default_rng(0)
    results, raw = {}, {}
    for task in TASKS:
        sim, learned, screen, seconds = planner.load(root, task)
        raw[task] = learned
        results[task] = planner.analyse(task, sim, learned, screen, seconds, rng)

    fig, axes = plt.subplots(1, 2, figsize=pf.inches(PLANNER_SLOT), sharey=True)
    for ax, (task, title) in zip(axes, TASKS.items()):
        r = results[task]
        for condition, color in (("sim", planner.SIM_COLOR), ("learned", planner.LEARNED_COLOR)):
            for j in planner.CANDIDATES:
                ys = [r[f"{condition}_mean"][planner.SETTINGS.index((h, j))] for h in planner.HORIZONS]
                ax.plot(planner.HORIZONS, ys, planner.STYLE[j], color=color, linewidth=4.5 if j == 1000 else 2.8,
                        alpha=1 if j == 1000 else 0.75, marker="o" if j == 1000 else None, markersize=10,
                        markeredgecolor="white", markeredgewidth=1.5, zorder=3)
        seeds = np.array([[raw[task][seed][(h, 1000)].mean() for h in planner.HORIZONS] for seed in planner.SEEDS])
        ax.fill_between(planner.HORIZONS, seeds.min(0), seeds.max(0), color=planner.LEARNED_COLOR, alpha=0.14,
                        linewidth=0)
        for condition, color in (("sim", planner.SIM_COLOR), ("learned", planner.LEARNED_COLOR)):
            h, j = r[f"{condition}_best"]
            y = r[f"{condition}_mean"][planner.SETTINGS.index((h, j))]
            ax.plot([h], [y], marker="*", markersize=30, color=color, markeredgecolor="white",
                    markeredgewidth=1.5, zorder=5)
        ax.axvline(planner.PAPER[0], color=INK2, linestyle=(0, (1, 2)), linewidth=2.5, zorder=1)
        ax.set(title=title, xlabel="Planning horizon H", xticks=planner.HORIZONS, ylim=(250, 950))
    axes[0].set_ylabel("Return")
    axes[1].text(planner.PAPER[0] - 0.2, 935, "paper", color=INK2, fontsize=20, va="top", ha="right")
    handles = [Line2D([], [], color=planner.SIM_COLOR, linewidth=4.5, label="True simulator"),
               Line2D([], [], color=planner.LEARNED_COLOR, linewidth=4.5, label="Learned model"),
               Line2D([], [], marker="*", linestyle="", color=INK2, markersize=24, label="Best"),
               Line2D([], [], color=INK2, linestyle="-", linewidth=4, label="J = 1000"),
               Line2D([], [], color=INK2, linestyle="--", linewidth=2.8, label="J = 300"),
               Line2D([], [], color=INK2, linestyle=":", linewidth=2.8, label="J = 100")]
    fig.legend(handles=handles, loc="upper center", ncol=3, frameon=False, bbox_to_anchor=(0.5, 1.0),
               columnspacing=1.4, handlelength=2.0, fontsize=21)
    fig.subplots_adjust(left=0.13, right=0.985, bottom=0.17, top=0.71, wspace=0.10)
    pf.save(fig, "fig_planner")


def claim2_figure():
    out = OUT / "fig_claim2"
    subprocess.run(["pdftoppm", "-png", "-r", "300", "-singlefile", str(FIGURES / "claim2_memory.pdf"), str(out)],
                   check=True)
    print("wrote", out.with_suffix(".png"))


if __name__ == "__main__":
    planner_figure()
    claim2_figure()
