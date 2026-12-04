"""Chart images (PNG) in the house style for the report and deck."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

NAVY, BLUE, GRAY, LINE, INK, SLATE = "#1B2A47", "#2E6DB4", "#A6A6A6", "#D9D9D9", "#1A1A1A", "#5B6B82"
GOLD = "#C9A227"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 11, "axes.edgecolor": LINE, "axes.labelcolor": SLATE,
                     "xtick.color": SLATE, "ytick.color": SLATE, "axes.spines.top": False, "axes.spines.right": False})
for f in ("Garamond", "EB Garamond", "Calibri", "Arial"):  # Garamond matches the pitch deck (WBI style)
    try:
        from matplotlib import font_manager
        font_manager.findfont(f, fallback_to_default=False)
        plt.rcParams["font.family"] = f
        break
    except Exception:
        pass


def price_chart(history, bench, ticker, path, w=7.0, h=2.9):
    """history / bench: lists of (date, close) ascending. Indexed to 100 at start."""
    fig, ax = plt.subplots(figsize=(w, h), dpi=200)
    if history:
        d0 = history[0][1]
        ax.plot([d for d, _ in history], [c / d0 * 100 for _, c in history], color=NAVY, lw=1.8, label=ticker)
    if bench:
        b0 = bench[0][1]
        ax.plot([d for d, _ in bench], [c / b0 * 100 for _, c in bench], color=GRAY, lw=1.4, label="S&P 500 (SPY)")
    ax.axhline(100, color=LINE, lw=0.8, zorder=0)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b %y"))
    ax.set_ylabel("Indexed (start = 100)")
    ax.grid(axis="y", color=LINE, lw=0.5)
    ax.legend(frameon=False, loc="upper left", ncol=2)
    fig.tight_layout(); fig.savefig(path, transparent=False, facecolor="white"); plt.close(fig)
    return path


PALETTES = {"wbi": (NAVY, BLUE), "firm": ("#0F2F23", "#7C9A86")}  # (DCF bars, comps bars)


def football_field(m, path, w=7.0, h=3.6, style="wbi"):
    """Horizontal range bars; price and target as dashed lines named in a legend above the plot (no overlapping labels)."""
    c_dcf, c_comps = PALETTES.get(style, PALETTES["wbi"])
    from matplotlib.lines import Line2D
    from matplotlib.patches import Patch
    rows = [r for r in m["football"] if isinstance(r["low"], (int, float)) and isinstance(r["high"], (int, float))
            and (r["low"] > 0 or r["high"] > 0)]
    fs = 1.45 if w >= 9 else 1.0  # wide deck version: larger type so it reads like the slide text
    fig, ax = plt.subplots(figsize=(w, h), dpi=200)
    labels = [r["method"] for r in rows][::-1]
    price, pt = m["rec"]["price"], m["rec"]["pt"]
    lo = min([r["low"] for r in rows] + [v for v in (price, pt) if isinstance(v, (int, float))])
    hi = max([r["high"] for r in rows] + [v for v in (price, pt) if isinstance(v, (int, float))])
    pad = (hi - lo) * 0.14
    gap = (hi - lo) * 0.012  # space between a bar end and its label
    for i, r in enumerate(rows[::-1]):
        color = c_dcf if r["method"].startswith("DCF") else (c_comps if r["method"].startswith("Comps") else GRAY)
        ax.barh(i, max(r["high"] - r["low"], (hi - lo) * 0.004), left=r["low"], color=color, height=0.56, zorder=3)
        box = dict(facecolor="white", edgecolor="none", pad=0.6, alpha=0.9)
        ax.text(r["low"] - gap, i, f"${r['low']:,.0f}", va="center", ha="right", fontsize=7.5 * fs, color=INK, zorder=6, bbox=box)
        ax.text(r["high"] + gap, i, f"${r['high']:,.0f}", va="center", ha="left", fontsize=7.5 * fs, color=INK, zorder=6, bbox=box)
    ax.set_yticks(range(len(rows))); ax.set_yticklabels(labels, fontsize=8.5 * fs, color=INK)
    handles = []
    for v, lab, col in ((price, "Current price", "#6B7280"), (pt, "12-month target", GOLD)):
        if isinstance(v, (int, float)):
            ax.axvline(v, color=col, ls="--", lw=1.4, zorder=5)
            handles.append(Line2D([0], [0], color=col, ls="--", lw=1.4, label=f"{lab} ${v:,.2f}"))
    handles += [Patch(color=c_dcf, label="DCF"), Patch(color=c_comps, label="Trading comps"), Patch(color=GRAY, label="Reference")]
    fig.legend(handles=handles, loc="upper center", ncol=len(handles), frameon=False, fontsize=7 if w < 9 else 11,
               handlelength=1.6, columnspacing=1.0)
    ax.set_xlim(max(0, lo - pad), hi + pad); ax.set_ylim(-0.6, len(rows) - 0.4)
    ax.xaxis.set_major_formatter(matplotlib.ticker.StrMethodFormatter("${x:,.0f}"))
    ax.tick_params(axis="x", labelsize=8 * fs)
    ax.set_axisbelow(True); ax.grid(axis="x", color=LINE, lw=0.5)
    for sp in ("left", "top", "right"):
        ax.spines[sp].set_visible(False)
    ax.tick_params(axis="y", length=0)
    fig.tight_layout(rect=(0, 0, 1, 0.93)); fig.savefig(path, facecolor="white"); plt.close(fig)
    return path
