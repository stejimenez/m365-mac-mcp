"""High-DPI (300 DPI) matplotlib renderer strictly for static_fallback_only charts (Sankey, Violin, Network, Marimekko)."""

from __future__ import annotations

import io
import math
from typing import Any, Dict, List, Optional, Sequence

from charts.design_system import ChartTheme, normalize_hex, pick_contrast_text, typography_scale
from charts.taxonomy import FALLBACK_ALTERNATIVES


def _import_matplotlib():
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from matplotlib.patches import FancyBboxPatch, PathPatch, Rectangle
        from matplotlib.path import Path as MplPath
        return plt, FancyBboxPatch, PathPatch, Rectangle, MplPath
    except ImportError as exc:
        raise RuntimeError(
            "Static fallback chart rendering requires 'matplotlib' (optional dependency). "
            "Install with: pip install matplotlib"
        ) from exc


def _h(hex_str: str) -> str:
    return f"#{normalize_hex(hex_str)}"


def render_static_fallback_png(
    *,
    chart_type: str,
    categories: Sequence[str],
    series: Sequence[Dict[str, Any]],
    theme: ChartTheme,
    host: str = "word",
    title: Optional[str] = None,
    subtitle: Optional[str] = None,
    source_footnote: Optional[str] = None,
    width_in: float = 6.5,
    height_in: float = 4.0,
    options: Optional[Dict[str, Any]] = None,
    dpi: int = 300,
) -> bytes:
    """Render Sankey, Violin, Network, or Marimekko to 300-DPI PNG styled in the active studio theme."""
    if chart_type not in FALLBACK_ALTERNATIVES:
        raise ValueError(f"'{chart_type}' is not a static_fallback_only chart type.")

    plt, FancyBboxPatch, PathPatch, Rectangle, MplPath = _import_matplotlib()
    typo = typography_scale(host)
    opt = dict(options or {})

    fig, ax = plt.subplots(figsize=(max(4.0, width_in), max(2.8, height_in)), dpi=dpi)
    try:
        fig.patch.set_facecolor("white")
        ax.set_facecolor("white")

        # Apply studio header hierarchy
        top_y = 0.96
        if title:
            fig.text(0.04, top_y, str(title), fontsize=typo["title"], fontweight="bold", color=_h(theme.ink), va="top", ha="left")
            top_y -= 0.085
        if subtitle:
            fig.text(0.04, top_y, str(subtitle), fontsize=typo["subtitle"], color=_h(theme.muted_ink), va="top", ha="left")
            top_y -= 0.065
        if source_footnote:
            fig.text(0.04, 0.02, str(source_footnote), fontsize=typo["footnote"], style="italic", color=_h(theme.muted_ink), va="bottom", ha="left")

        bottom_pad = 0.12 if source_footnote else 0.08
        top_pad = min(0.88, top_y - 0.03)
        fig.subplots_adjust(left=0.08, right=0.95, top=max(bottom_pad + 0.25, top_pad), bottom=bottom_pad)

        if chart_type == "violin":
            datasets = [[float(v) for v in (s.get("values") or []) if v is not None] for s in series]
            labels = [str(s.get("name") or f"Group {i + 1}") for i, s in enumerate(series)]
            if not datasets or any(len(d) < 2 for d in datasets):
                raise ValueError("violin chart requires at least 2 numeric observations per series.")
            parts = ax.violinplot(datasets, showmeans=False, showmedians=False, showextrema=False, widths=0.68)
            for i, body in enumerate(parts["bodies"]):
                clr = _h(theme.series[i % len(theme.series)])
                body.set_facecolor(clr)
                body.set_edgecolor(clr)
                body.set_alpha(0.72)
                body.set_linewidth(1.1)
            for i, vals in enumerate(datasets, start=1):
                sv = sorted(vals)
                n = len(sv)
                q1, med, q3 = sv[n // 4], sv[n // 2], sv[(3 * n) // 4]
                ax.vlines(i, q1, q3, color=_h(theme.ink), linewidth=4.2, zorder=3)
                ax.scatter([i], [med], color="white", edgecolor=_h(theme.ink), s=28, zorder=4, linewidth=1.2)
            ax.set_xticks(range(1, len(labels) + 1))
            ax.set_xticklabels(labels, fontsize=typo["axis"], color=_h(theme.muted_ink))
            ax.yaxis.grid(True, color=_h(theme.gridline), linewidth=0.6)
            ax.set_axisbelow(True)
            for sp in ("top", "right", "left"):
                ax.spines[sp].set_visible(False)
            ax.spines["bottom"].set_color(_h(theme.axis_line))
            ax.tick_params(axis="both", length=0, colors=_h(theme.muted_ink), labelsize=typo["axis"])

        elif chart_type == "marimekko":
            n_cols = len(categories) if categories else len(series[0].get("values") or [])
            if n_cols == 0:
                raise ValueError("marimekko chart requires at least 1 category column.")
            cats = [str(categories[i]) if i < len(categories) else f"Segment {i + 1}" for i in range(n_cols)]
            def _mval(ser_dict: Dict[str, Any], idx: int) -> float:
                vals = ser_dict.get("values") or []
                return max(0.0, float(vals[idx] or 0.0)) if idx < len(vals) else 0.0

            col_totals = [sum(_mval(s, c) for s in series) for c in range(n_cols)]
            raw_widths = opt.get("widths") or col_totals
            w_vals = [float(w) for w in raw_widths]
            if any((not math.isfinite(w)) or w < 0 for w in w_vals):
                raise ValueError("marimekko widths must be finite non-negative numbers.")
            w_sum = sum(w_vals) or 1.0
            widths = [w / w_sum * 100.0 for w in w_vals]
            x_pos = 0.0
            gap = 0.8
            for c_i in range(n_cols):
                w = max(1.0, widths[c_i] - gap)
                y_pos = 0.0
                c_tot = col_totals[c_i] or 1.0
                for s_i, s in enumerate(series):
                    val = _mval(s, c_i)
                    h = (val / c_tot) * 100.0
                    clr_hex = theme.series[s_i % len(theme.series)]
                    ax.add_patch(Rectangle((x_pos, y_pos), w, h, facecolor=_h(clr_hex), edgecolor="white", linewidth=1.2))
                    if h >= 12 and w >= 9:
                        ax.text(
                            x_pos + w / 2,
                            y_pos + h / 2,
                            f"{h:.0f}%",
                            ha="center",
                            va="center",
                            fontsize=typo["label"] - 0.5,
                            fontweight="bold",
                            color=_h(pick_contrast_text(clr_hex)),
                        )
                    y_pos += h
                ax.text(x_pos + w / 2, -4.5, f"{cats[c_i]}\n({widths[c_i]:.0f}%)", ha="center", va="top", fontsize=typo["axis"] - 0.5, color=_h(theme.ink))
                x_pos += widths[c_i]
            ax.set_xlim(-1, x_pos + 1)
            ax.set_ylim(-14, 105)
            ax.set_yticks([0, 25, 50, 75, 100])
            ax.set_yticklabels(["0%", "25%", "50%", "75%", "100%"], fontsize=typo["axis"], color=_h(theme.muted_ink))
            ax.set_xticks([])
            for sp in ("top", "right", "bottom"):
                ax.spines[sp].set_visible(False)
            ax.spines["left"].set_color(_h(theme.axis_line))
            handles = [Rectangle((0, 0), 1, 1, facecolor=_h(theme.series[i % len(theme.series)])) for i in range(len(series))]
            ax.legend(handles, [str(s.get("name") or f"S{i+1}") for i, s in enumerate(series)], frameon=False, ncol=min(4, len(series)), loc="upper left", bbox_to_anchor=(0, 1.08), fontsize=typo["legend"] - 0.5)

        elif chart_type == "sankey":
            flows = list(opt.get("flows") or (series[0].get("flows") if series else []) or [])
            if not flows:
                raise ValueError("sankey requires options.flows=[{'source': 'A', 'target': 'B', 'value': 10}, ...].")
            for f in flows:
                raw_v = f.get("value")
                if isinstance(raw_v, str) and raw_v.strip().startswith("="):
                    raise ValueError(f"Formula string '{raw_v}' is not allowed in sankey options.flows.")
                fv = float(raw_v)
                if (not math.isfinite(fv)) or fv < 0:
                    raise ValueError(f"sankey flow value must be finite and non-negative (got '{raw_v}').")
            sources = list(dict.fromkeys(str(f["source"]) for f in flows))
            targets = list(dict.fromkeys(str(f["target"]) for f in flows))
            depth: Dict[str, int] = {}
            nodes = list(dict.fromkeys(sources + targets))
            for n in nodes:
                depth[n] = 0
            for _ in range(len(nodes)):
                for f in flows:
                    s_n, t_n = str(f["source"]), str(f["target"])
                    depth[t_n] = max(depth[t_n], depth[s_n] + 1)
            max_d = max(depth.values()) or 1
            cols: Dict[int, List[str]] = {}
            for n, d in depth.items():
                cols.setdefault(d, []).append(n)
            in_tot = {n: sum(float(f["value"]) for f in flows if str(f["target"]) == n) for n in nodes}
            out_tot = {n: sum(float(f["value"]) for f in flows if str(f["source"]) == n) for n in nodes}
            node_val = {n: max(in_tot[n], out_tot[n], 0.001) for n in nodes}

            node_box: Dict[str, tuple[float, float, float]] = {}
            col_gap = 0.04
            for d, n_list in cols.items():
                x = d / max_d
                tot = sum(node_val[n] for n in n_list) or 1.0
                avail = 1.0 - col_gap * max(0, len(n_list) - 1)
                y_cur = 1.0
                for n in n_list:
                    h = (node_val[n] / tot) * avail
                    node_box[n] = (x, y_cur - h, h)
                    y_cur -= h + col_gap

            src_offset = {n: node_box[n][1] + node_box[n][2] for n in nodes}
            tgt_offset = {n: node_box[n][1] + node_box[n][2] for n in nodes}
            bar_w = 0.035

            for f in flows:
                s_n, t_n, val = str(f["source"]), str(f["target"]), float(f["value"])
                sx, _, sh = node_box[s_n]
                tx, _, th = node_box[t_n]
                fh_s = (val / node_val[s_n]) * sh
                fh_t = (val / node_val[t_n]) * th
                y0_top = src_offset[s_n]
                y0_bot = y0_top - fh_s
                src_offset[s_n] = y0_bot
                y1_top = tgt_offset[t_n]
                y1_bot = y1_top - fh_t
                tgt_offset[t_n] = y1_bot

                x0, x1 = sx + bar_w, tx
                xm = (x0 + x1) / 2.0
                verts = [
                    (x0, y0_top), (xm, y0_top), (xm, y1_top), (x1, y1_top),
                    (x1, y1_bot), (xm, y1_bot), (xm, y0_bot), (x0, y0_bot), (x0, y0_top),
                ]
                codes = [MplPath.MOVETO, MplPath.CURVE4, MplPath.CURVE4, MplPath.CURVE4, MplPath.LINETO, MplPath.CURVE4, MplPath.CURVE4, MplPath.CURVE4, MplPath.CLOSEPOLY]
                clr = _h(theme.series[nodes.index(s_n) % len(theme.series)])
                ax.add_patch(PathPatch(MplPath(verts, codes), facecolor=clr, edgecolor="none", alpha=0.35))

            for i, n in enumerate(nodes):
                x, y, h = node_box[n]
                clr = _h(theme.series[i % len(theme.series)])
                ax.add_patch(FancyBboxPatch((x, y), bar_w, h, boxstyle="round,pad=0.002,rounding_size=0.008", facecolor=clr, edgecolor="none"))
                is_right = depth[n] == max_d
                lx = x - 0.015 if is_right else x + bar_w + 0.015
                ha = "right" if is_right else "left"
                ax.text(lx, y + h / 2, f"{n} ({node_val[n]:,.0f})", ha=ha, va="center", fontsize=typo["label"] - 0.5, fontweight="bold", color=_h(theme.ink))

            ax.set_xlim(-0.04, 1.08)
            ax.set_ylim(-0.04, 1.04)
            ax.axis("off")

        elif chart_type == "network":
            edges = list(opt.get("edges") or (series[0].get("edges") if series else []) or [])
            nodes = list(opt.get("nodes") or [])
            if not nodes and edges:
                nodes = list(dict.fromkeys([str(e["source"]) for e in edges] + [str(e["target"]) for e in edges]))
            if not nodes:
                raise ValueError("network requires options.edges=[{'source': 'A', 'target': 'B', 'weight': 1}, ...].")
            n_cnt = len(nodes)
            pos = {
                str(n): (math.cos(2 * math.pi * i / n_cnt), math.sin(2 * math.pi * i / n_cnt))
                for i, n in enumerate(nodes)
            }
            deg = {str(n): 1 for n in nodes}
            for e in edges:
                s_n, t_n = str(e["source"]), str(e["target"])
                deg[s_n] = deg.get(s_n, 0) + 1
                deg[t_n] = deg.get(t_n, 0) + 1
                raw_w = e.get("weight", 1.0)
                if isinstance(raw_w, str) and raw_w.strip().startswith("="):
                    raise ValueError(f"Formula string '{raw_w}' is not allowed in network edge weights.")
                fw = float(raw_w)
                if not math.isfinite(fw):
                    raise ValueError(f"Non-finite network edge weight '{raw_w}'.")
                w = max(0.8, min(4.0, fw))
                x0, y0 = pos[s_n]
                x1, y1 = pos[t_n]
                ax.plot([x0, x1], [y0, y1], color=_h(theme.axis_line), linewidth=w, alpha=0.8, zorder=1)
            for i, n in enumerate(nodes):
                x, y = pos[str(n)]
                clr = _h(theme.series[i % len(theme.series)])
                sz = 260 + deg[str(n)] * 85
                ax.scatter([x], [y], s=sz, color=clr, edgecolor="white", linewidth=1.8, zorder=3)
                ax.text(x, y - 0.18, str(n), ha="center", va="top", fontsize=typo["label"] - 0.5, fontweight="bold", color=_h(theme.ink))
            ax.set_xlim(-1.4, 1.4)
            ax.set_ylim(-1.4, 1.35)
            ax.axis("off")

        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=dpi, facecolor="white")
        return buf.getvalue()
    finally:
        plt.close(fig)
