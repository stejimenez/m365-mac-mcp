"""Canonical chart taxonomy, aliases, support tiers, and finance bridge presets."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, Optional, Tuple


@dataclass(frozen=True)
class ChartSpecMeta:
    key: str
    family: str
    tier: str  # native_classic_ooxml | native_chartex_office | native_office_shape_table | static_fallback_only
    label: str
    supports_swap: bool = True
    supports_axes: bool = True
    supports_filters: bool = True
    allow_negative: bool = True
    bridge_preset: Optional[str] = None


CHART_TAXONOMY: Dict[str, ChartSpecMeta] = {
    # 1. Bar charts and their relatives
    "column_clustered": ChartSpecMeta("column_clustered", "bar", "native_classic_ooxml", "Clustered Column"),
    "column_stacked": ChartSpecMeta("column_stacked", "bar", "native_classic_ooxml", "Stacked Column"),
    "column_stacked_100": ChartSpecMeta("column_stacked_100", "bar", "native_classic_ooxml", "100% Stacked Column", allow_negative=False),
    "bar_clustered": ChartSpecMeta("bar_clustered", "bar", "native_classic_ooxml", "Clustered Horizontal Bar"),
    "bar_stacked": ChartSpecMeta("bar_stacked", "bar", "native_classic_ooxml", "Stacked Horizontal Bar"),
    "bar_stacked_100": ChartSpecMeta("bar_stacked_100", "bar", "native_classic_ooxml", "100% Stacked Horizontal Bar", allow_negative=False),
    "variance_bar": ChartSpecMeta("variance_bar", "bar", "native_classic_ooxml", "Variance / Deviation Bar"),
    "tornado": ChartSpecMeta("tornado", "bar", "native_classic_ooxml", "Tornado Sensitivity"),
    "lollipop": ChartSpecMeta("lollipop", "bar", "native_classic_ooxml", "Lollipop Chart"),
    "bullet_chart": ChartSpecMeta("bullet_chart", "bar", "native_classic_ooxml", "Bullet Comparison"),
    "pareto": ChartSpecMeta("pareto", "bar", "native_chartex_office", "Pareto Chart", allow_negative=False),
    "marimekko": ChartSpecMeta("marimekko", "bar", "static_fallback_only", "Marimekko / Mekko", supports_swap=False, allow_negative=False),
    # 2. Line charts and time series
    "line": ChartSpecMeta("line", "line", "native_classic_ooxml", "Line Chart"),
    "line_markers": ChartSpecMeta("line_markers", "line", "native_classic_ooxml", "Line with Markers"),
    "line_smooth": ChartSpecMeta("line_smooth", "line", "native_classic_ooxml", "Smooth Line"),
    "line_stacked": ChartSpecMeta("line_stacked", "line", "native_classic_ooxml", "Stacked Line"),
    "line_stacked_100": ChartSpecMeta("line_stacked_100", "line", "native_classic_ooxml", "100% Stacked Line", allow_negative=False),
    "step_line": ChartSpecMeta("step_line", "line", "native_classic_ooxml", "Step Line"),
    "slope": ChartSpecMeta("slope", "line", "native_classic_ooxml", "Slope Chart"),
    "area": ChartSpecMeta("area", "line", "native_classic_ooxml", "Area Chart"),
    "area_stacked": ChartSpecMeta("area_stacked", "line", "native_classic_ooxml", "Stacked Area"),
    "area_stacked_100": ChartSpecMeta("area_stacked_100", "line", "native_classic_ooxml", "100% Stacked Area", allow_negative=False),
    # 3. Parts of a whole
    "pie": ChartSpecMeta("pie", "part_of_whole", "native_classic_ooxml", "Pie Chart", supports_axes=False, allow_negative=False),
    "doughnut": ChartSpecMeta("doughnut", "part_of_whole", "native_classic_ooxml", "Doughnut Chart", supports_axes=False, allow_negative=False),
    "pie_of_pie": ChartSpecMeta("pie_of_pie", "part_of_whole", "native_classic_ooxml", "Pie of Pie", supports_axes=False, allow_negative=False),
    "bar_of_pie": ChartSpecMeta("bar_of_pie", "part_of_whole", "native_classic_ooxml", "Bar of Pie", supports_axes=False, allow_negative=False),
    "treemap": ChartSpecMeta("treemap", "part_of_whole", "native_chartex_office", "Treemap", supports_swap=False, supports_axes=False, allow_negative=False),
    "sunburst": ChartSpecMeta("sunburst", "part_of_whole", "native_chartex_office", "Sunburst", supports_swap=False, supports_axes=False, allow_negative=False),
    # 4. Distributions
    "histogram": ChartSpecMeta("histogram", "distribution", "native_chartex_office", "Histogram", supports_swap=False),
    "box_whisker": ChartSpecMeta("box_whisker", "distribution", "native_chartex_office", "Box and Whisker"),
    "strip_dot": ChartSpecMeta("strip_dot", "distribution", "native_classic_ooxml", "Strip / Dot Plot", supports_swap=False),
    "violin": ChartSpecMeta("violin", "distribution", "static_fallback_only", "Violin / Density Plot", supports_swap=False),
    # 5. Relationships between numbers
    "scatter": ChartSpecMeta("scatter", "relationship", "native_classic_ooxml", "Scatter (XY)", supports_swap=False),
    "scatter_lines": ChartSpecMeta("scatter_lines", "relationship", "native_classic_ooxml", "Scatter with Straight Lines", supports_swap=False),
    "scatter_smooth": ChartSpecMeta("scatter_smooth", "relationship", "native_classic_ooxml", "Scatter with Smooth Lines", supports_swap=False),
    "bubble": ChartSpecMeta("bubble", "relationship", "native_classic_ooxml", "Bubble Chart", supports_swap=False),
    "heatmap": ChartSpecMeta("heatmap", "relationship", "native_office_shape_table", "Heatmap / Matrix Table", supports_axes=False),
    # 6. Flows, stages, and networks
    "waterfall": ChartSpecMeta("waterfall", "flow", "native_chartex_office", "Waterfall Bridge", supports_swap=False),
    "funnel": ChartSpecMeta("funnel", "flow", "native_chartex_office", "Funnel Chart", supports_swap=False, supports_axes=False, allow_negative=False),
    "sankey": ChartSpecMeta("sankey", "flow", "static_fallback_only", "Sankey Diagram", supports_swap=False, supports_axes=False, allow_negative=False),
    "network": ChartSpecMeta("network", "flow", "static_fallback_only", "Network Graph", supports_swap=False, supports_axes=False),
    # 7. Single numbers (Executive KPIs)
    "kpi_card": ChartSpecMeta("kpi_card", "kpi", "native_office_shape_table", "Executive KPI Callout Card", supports_swap=False, supports_axes=False),
    "delta_badge": ChartSpecMeta("delta_badge", "kpi", "native_office_shape_table", "Delta KPI Badge", supports_swap=False, supports_axes=False),
    "bullet_gauge": ChartSpecMeta("bullet_gauge", "kpi", "native_office_shape_table", "Bullet KPI Gauge", supports_swap=False, supports_axes=False),
    "sparkline_card": ChartSpecMeta("sparkline_card", "kpi", "native_office_shape_table", "KPI Sparkline Card", supports_swap=False, supports_axes=False),
    # 8. Finance charts
    "combo": ChartSpecMeta("combo", "finance", "native_classic_ooxml", "Combo (Column + Line Dual Axis)"),
    "stock_hlc": ChartSpecMeta("stock_hlc", "finance", "native_classic_ooxml", "Stock High-Low-Close", supports_swap=False),
    "stock_ohlc": ChartSpecMeta("stock_ohlc", "finance", "native_classic_ooxml", "Stock OHLC / Candlestick", supports_swap=False),
    "stock_vhlc": ChartSpecMeta("stock_vhlc", "finance", "native_classic_ooxml", "Stock Volume-HLC", supports_swap=False),
    "stock_vohlc": ChartSpecMeta("stock_vohlc", "finance", "native_classic_ooxml", "Stock Volume-OHLC Candlestick", supports_swap=False),
    "revenue_bridge": ChartSpecMeta("revenue_bridge", "finance", "native_chartex_office", "Revenue Bridge Waterfall", supports_swap=False, bridge_preset="revenue_bridge"),
    "ebitda_bridge": ChartSpecMeta("ebitda_bridge", "finance", "native_chartex_office", "EBITDA Bridge Waterfall", supports_swap=False, bridge_preset="ebitda_bridge"),
    "cashflow_waterfall": ChartSpecMeta("cashflow_waterfall", "finance", "native_chartex_office", "Cash Flow Waterfall", supports_swap=False, bridge_preset="cashflow_waterfall"),
    "capex_breakdown": ChartSpecMeta("capex_breakdown", "finance", "native_chartex_office", "CapEx Breakdown Waterfall", supports_swap=False, bridge_preset="capex_breakdown"),
}

CHART_ALIASES: Dict[str, str] = {
    "column": "column_clustered",
    "clustered_column": "column_clustered",
    "stacked_column": "column_stacked",
    "percent_stacked_column": "column_stacked_100",
    "100_stacked_column": "column_stacked_100",
    "bar": "bar_clustered",
    "clustered_bar": "bar_clustered",
    "horizontal_bar": "bar_clustered",
    "stacked_bar": "bar_stacked",
    "percent_stacked_bar": "bar_stacked_100",
    "100_stacked_bar": "bar_stacked_100",
    "deviation": "variance_bar",
    "deviation_bar": "variance_bar",
    "variance": "variance_bar",
    "sensitivity": "tornado",
    "bullet": "bullet_chart",
    "mekko": "marimekko",
    "stacked_line": "line_stacked",
    "100_stacked_line": "line_stacked_100",
    "step": "step_line",
    "slope_chart": "slope",
    "stacked_area": "area_stacked",
    "100_stacked_area": "area_stacked_100",
    "donut": "doughnut",
    "box": "box_whisker",
    "boxplot": "box_whisker",
    "box_and_whisker": "box_whisker",
    "strip": "strip_dot",
    "dot": "strip_dot",
    "dot_plot": "strip_dot",
    "density": "violin",
    "xy": "scatter",
    "xy_scatter": "scatter",
    "matrix": "heatmap",
    "bridge": "waterfall",
    "kpi": "kpi_card",
    "single_number": "kpi_card",
    "gauge": "bullet_gauge",
    "sparkline": "sparkline_card",
    "candlestick": "stock_ohlc",
    "ohlc": "stock_ohlc",
    "hlc": "stock_hlc",
    "volume_hlc": "stock_vhlc",
    "volume_ohlc": "stock_vohlc",
    "column_line": "combo",
    "dual_axis": "combo",
}

BRIDGE_PRESETS: Dict[str, Dict[str, object]] = {
    "revenue_bridge": {"default_format": "$#,##0.0;($#,##0.0);\"-\"", "first_total": True, "last_total": True},
    "ebitda_bridge": {"default_format": "$#,##0.0;($#,##0.0);\"-\"", "first_total": True, "last_total": True},
    "cashflow_waterfall": {"default_format": "$#,##0;($#,##0);\"-\"", "first_total": True, "last_total": True},
    "capex_breakdown": {"default_format": "$#,##0;($#,##0);\"-\"", "first_total": False, "last_total": True},
}

FALLBACK_ALTERNATIVES: Dict[str, str] = {
    "sankey": "waterfall or funnel (native editable chartEx)",
    "violin": "box_whisker or histogram (native editable chartEx)",
    "network": "scatter or heatmap (native editable)",
    "marimekko": "bar_stacked_100 or treemap (native editable)",
}


def resolve_chart_type(raw: str) -> Tuple[str, ChartSpecMeta]:
    """Normalize chart_type string and return (canonical_key, ChartSpecMeta)."""
    norm = str(raw or "column_clustered").strip().lower().replace("-", "_").replace(" ", "_").replace("%", "100")
    canonical = CHART_ALIASES.get(norm, norm)
    meta = CHART_TAXONOMY.get(canonical)
    if meta is None:
        sample = ", ".join(sorted(CHART_TAXONOMY.keys())[:18])
        raise ValueError(
            f"Unsupported chart_type '{raw}'. Use one of: {sample}, ... (total {len(CHART_TAXONOMY)} types)."
        )
    return canonical, meta
