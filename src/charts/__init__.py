"""Modular native editable Word and PowerPoint chart suites."""

from charts.design_system import EXECUTIVE_THEMES
from charts.ppt_charts import PowerPointChartManager
from charts.taxonomy import CHART_TAXONOMY, resolve_chart_type
from charts.word_charts import WordChartManager

__all__ = [
    "CHART_TAXONOMY",
    "EXECUTIVE_THEMES",
    "PowerPointChartManager",
    "WordChartManager",
    "resolve_chart_type",
]
