"""Ábrák és mini-benchmark a riporthoz / prezentációhoz.

Futtatás a projekt gyökeréből:
    .venv\\Scripts\\python riport\\make_figures.py            # ábrák + benchmark
    .venv\\Scripts\\python riport\\make_figures.py --no-bench # csak a 40x40-es ábrák
Kimenet: riport/figures/*.png, riport/figures/bench.csv
"""
from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import matplotlib  # noqa: E402

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

from manet.render import _draw, _figsize, render  # noqa: E402
from manet.sim import run  # noqa: E402
from manet.summary import history_frame, make_algorithm, summary_dict  # noqa: E402
from manet.visibility import FovCache  # noqa: E402
from manet.world import generate_world  # noqa: E402

OUT = Path(__file__).resolve().parent / "figures"
OUT.mkdir(exist_ok=True)

ALGOS = ["CADENCE", "DADENCE", "ISDA"]
COL = {"CADENCE": "#257de0", "DADENCE": "#f47230", "ISDA": "#00b894"}
TEXT, MUTED, GRID = "#191919", "#666666", "#e6e6e6"
DPI = 200

plt.rcParams.update({
    "font.size": 10, "axes.edgecolor": MUTED, "axes.labelcolor": TEXT, "xtick.color": MUTED,
    "ytick.color": MUTED, "axes.spines.top": False, "axes.spines.right": False,
    "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True,
    "legend.frameon": False,
})


def save(fig, name):
    fig.savefig(OUT / name, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("  ->", name)


# --------------------------------------------------------------------------- world / corners

def fig_world(world, name):
    """Térkép a 270°-os sarkokkal: valid (piros) és lyukankénti 'bal-felső' invalid (zöld) - cikk Fig. 2a."""
    g = world.grid
    fig, ax = plt.subplots(figsize=(5.2, 5.2))
    ax.imshow(np.where(g, 1.0, 0.0), cmap="gray", vmin=0, vmax=1, interpolation="nearest")
    valid = {c.vertex for c in world.valid_corners}
    inval = [c.vertex for c in world.reflex_corners if c.vertex not in valid]
    v = np.array([(j - 0.5, i - 0.5) for i, j in valid])
    ax.scatter(v[:, 0], v[:, 1], s=22, c="#ec4647", edgecolors="k", linewidths=0.4, zorder=3,
               label=f"valid 270°-os sarok ({len(valid)})")
    if inval:
        iv = np.array([(j - 0.5, i - 0.5) for i, j in inval])
        ax.scatter(iv[:, 0], iv[:, 1], s=40, c="#0aac23", marker="D", edgecolors="k", linewidths=0.4,
                   zorder=3, label=f"lyuk bal-felső sarka - invalid ({len(inval)})")
    ax.scatter([world.xd[1]], [world.xd[0]], s=60, marker="s", c="#1a9e3f", edgecolors="k", zorder=4,
               label="telepítési pont $x_d$")
    ax.set_xticks([]); ax.set_yticks([]); ax.grid(False)
    ax.set_title(f"n = {world.n_corners}, h = {world.n_holes}  →  "
                 f"$M_{{valid}}$ = (n+2h−4)/2 = {world.n_max}", fontsize=10)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.02), ncol=1, fontsize=8)
    save(fig, name)


# --------------------------------------------------------------------------- runs

def run_collect(name, world, seed, cache, dealloc=True):
    algo = make_algorithm(name, world, seed=seed, dealloc=dealloc, cache=cache)
    snaps = list(run(algo))
    return algo, snaps


def snap_at(snaps, frac):
    """Az első snapshot, ahol a lefedettség eléri a frac-ot (0..1); frac=1 -> az utolsó."""
    if frac >= 1:
        return snaps[-1]
    for s in snaps:
        if s.coverage_pct >= 100 * frac:
            return s
    return snaps[-1]


def fig_progress(world, runs, name):
    """3x3 rács: soronként algoritmus, oszloponként 30% / 70% / vég."""
    fracs = [(0.30, "≈30% lefedés"), (0.70, "≈70% lefedés"), (1.0, "végállapot")]
    w, h = _figsize(world)
    fig = plt.figure(figsize=(3 * 3.4, 3 * 3.75))
    subs = fig.subfigures(3, 3, wspace=0.02, hspace=0.02)
    for r, a in enumerate(ALGOS):
        for c, (f, lab) in enumerate(fracs):
            s = snap_at(runs[a][1], f)
            _draw(subs[r, c], world, s, True, a == "CADENCE", f"{a} - {lab}")
            subs[r, c].legends.clear()
            ax = subs[r, c].axes[0]
            ax.set_title(f"{a} · {lab}\nlépés {s.step} · ágens {s.n_active} · {s.coverage_pct:.0f}%",
                         fontsize=9)
            subs[r, c].subplots_adjust(left=0.02, right=0.98, top=0.88, bottom=0.02)
    save(fig, name)


def fig_final_single(world, algo_name, snap, name):
    fig = render(world, snap, show_edges=True, show_corners=algo_name == "CADENCE", title=algo_name)
    save(fig, name)


def fig_history(runs, name):
    fig, axes = plt.subplots(1, 2, figsize=(10, 3.6))
    for a in ALGOS:
        hist = history_frame(runs[a][0].metrics)
        axes[0].plot(hist.index, hist.coverage_pct, color=COL[a], lw=2, label=a)
        axes[1].plot(hist.index, hist.agents, color=COL[a], lw=2, label=a)
    axes[0].set_ylabel("lefedettség (%)"); axes[0].set_ylim(0, 102)
    axes[1].set_ylabel("aktív ágensek száma")
    for ax in axes:
        ax.set_xlabel("szimulációs lépés")
        ax.legend(loc="lower right" if ax is axes[0] else "upper right")
    axes[0].set_title("Lefedettség időben", loc="left", fontsize=11)
    axes[1].set_title("Ágensszám időben (deallokációval)", loc="left", fontsize=11)
    fig.tight_layout()
    save(fig, name)


# --------------------------------------------------------------------------- benchmark

def bench(sizes, seeds):
    rows = []
    for n in sizes:
        for seed in seeds:
            world = generate_world(n, n, seed)
            cache = FovCache(world.grid)
            for a in ALGOS:
                t = time.perf_counter()
                algo, _ = run_collect(a, world, seed, cache)
                d = summary_dict(a, world, seed, algo); d["dealloc"] = True; d["N"] = n
                rows.append(d)
                print(f"  {n}x{n} s{seed} {a:8s} steps={d['steps']:5d} peak={d['peak_agents']:3d} "
                      f"final={d['final_agents']:3d} cov={d['coverage_pct']:.1f} "
                      f"({time.perf_counter() - t:.1f}s)")
            algo, _ = run_collect("CADENCE", world, seed, cache, dealloc=False)
            d = summary_dict("CADENCE", world, seed, algo); d["dealloc"] = False; d["N"] = n
            rows.append(d)
    df = pd.DataFrame(rows)
    df.to_csv(OUT / "bench.csv", index=False)
    return df


def fig_bench(df, name):
    d = df[df.dealloc]
    metrics = [("steps", "lépésszám (lefedésig)"), ("final_agents", "végső ágensszám"),
               ("peak_agents", "csúcs ágensszám")]
    sizes = sorted(d.N.unique())
    fig, axes = plt.subplots(1, 3, figsize=(11, 3.5))
    x = np.arange(len(sizes)); bw = 0.26
    for ax, (m, lab) in zip(axes, metrics):
        for k, a in enumerate(ALGOS):
            g = d[d.algorithm == a].groupby("N")[m]
            mu, sd = g.mean().reindex(sizes), g.std().reindex(sizes)
            ax.bar(x + (k - 1) * bw, mu, bw * 0.92, yerr=sd, color=COL[a], label=a,
                   error_kw=dict(ecolor=MUTED, lw=1, capsize=2))
        if m == "peak_agents":
            nm = d[d.algorithm == "CADENCE"].groupby("N")["n_max"].mean().reindex(sizes)
            ln, = ax.plot(x, nm, "k_", ms=28, mew=2)
            ax.legend([ln], ["$N_{max}$ = $M_{valid}$ (Eq. 3)"], loc="upper left", fontsize=8)
        ax.set_xticks(x, [f"{s}×{s}" for s in sizes]); ax.set_title(lab, loc="left", fontsize=11)
        ax.grid(axis="x", visible=False)
    axes[0].legend(loc="upper left", fontsize=8)
    fig.tight_layout()
    save(fig, name)


def fig_dealloc(df, name):
    sizes = sorted(df.N.unique())
    c = df[df.algorithm == "CADENCE"]
    on = c[c.dealloc].groupby("N")
    off = c[~c.dealloc].groupby("N")
    fig, ax = plt.subplots(figsize=(5.5, 3.4))
    x = np.arange(len(sizes)); bw = 0.27
    ax.bar(x - bw, off.final_agents.mean().reindex(sizes), bw * 0.92, color="#9aa3ad",
           label="végső, deallokáció nélkül")
    ax.bar(x, on.peak_agents.mean().reindex(sizes), bw * 0.92, color="#8fbcf0",
           label="csúcs, deallokációval")
    ax.bar(x + bw, on.final_agents.mean().reindex(sizes), bw * 0.92, color=COL["CADENCE"],
           label="végső, deallokációval")
    ax.set_xticks(x, [f"{s}×{s}" for s in sizes]); ax.grid(axis="x", visible=False)
    ax.set_ylabel("ágensek száma (átlag)")
    ax.set_title("CADENCE - a deallokáció hatása", loc="left", fontsize=11)
    ax.legend(fontsize=8, loc="upper left")
    fig.tight_layout()
    save(fig, name)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--no-bench", action="store_true")
    ap.add_argument("--sizes", nargs="+", type=int, default=[25, 40, 60])
    ap.add_argument("--seeds", nargs="+", type=int, default=[1, 2, 3, 4, 5])
    args = ap.parse_args()

    print("40x40, seed 42 - demonstrációs futások")
    world = generate_world(40, 40, 42)
    cache = FovCache(world.grid)
    fig_world(world, "world_corners.png")
    runs = {a: run_collect(a, world, 42, cache) for a in ALGOS}
    for a in ALGOS:
        print(f"  {a}: {summary_dict(a, world, 42, runs[a][0])}")
        fig_final_single(world, a, runs[a][1][-1], f"final_{a.lower()}.png")
    fig_progress(world, runs, "progress_grid.png")
    fig_history(runs, "history.png")
    fig_paper_coverage()


    if args.no_bench and (OUT / "bench.csv").exists():
        df = pd.read_csv(OUT / "bench.csv")
        fig_bench(df, "bench.png")
        fig_dealloc(df, "dealloc.png")
    if not args.no_bench:
        print("benchmark", args.sizes, args.seeds)
        df = bench(args.sizes, args.seeds)
        fig_bench(df, "bench.png")
        fig_dealloc(df, "dealloc.png")
        agg = (df[df.dealloc].groupby(["N", "algorithm"])
               [["steps", "spawned_total", "peak_agents", "final_agents", "coverage_pct", "n_max"]]
               .agg(["mean", "std"]).round(1))
        print(agg.to_string())
        agg.to_csv(OUT / "bench_agg.csv")



# --------------------------------------------------------------------------- a cikk számai (Fig. 15)

def fig_paper_coverage(name="paper_coverage.png"):
    """A cikk Fig. 15-ben közölt átlagos lefedettségek (μ), 1500 teszteset; újrarajzolva."""
    algos = ["CADENCE", "DADENCE", "ISDA", "Square lattice", "Triangle lattice", "APF", "IDQL", "VDN"]
    mu = [100.0, 100.0, 100.0, 97.9, 98.6, 67.0, 10.6, 10.7]
    ok = "#257de0"; bad = "#9aa3ad"
    cols = [ok if m == 100 else bad for m in mu]
    fig, ax = plt.subplots(figsize=(8, 3.3))
    y = np.arange(len(algos))[::-1]
    ax.barh(y, mu, color=cols, height=0.7)
    for yi, m in zip(y, mu):
        ax.text(m + 1, yi, f"{m:.1f}%", va="center", fontsize=9, color=TEXT)
    ax.set_yticks(y, algos); ax.set_xlim(0, 112); ax.set_xlabel("átlagos lefedettség (%)")
    ax.grid(axis="y", visible=False)
    ax.set_title("Átlagos lefedettség 1500 tesztvilágon (a cikk Fig. 15 adatai)", loc="left", fontsize=11)
    fig.tight_layout()
    save(fig, name)


if __name__ == "__main__":
    main()
