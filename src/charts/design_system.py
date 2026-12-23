"""Studio-grade executive chart design system, themes, typography, and tiered guardrails."""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Tuple

from charts.taxonomy import ChartSpecMeta


@dataclass(frozen=True)
class ChartTheme:
    name: str
    series: Tuple[str, ...]
    focal_accent: str
    muted_context: str
    positive: str
    negative: str
    total: str
    ink: str
    muted_ink: str
    gridline: str
    axis_line: str
    card_bg: str
    card_border: str
    font_family: str = "Calibri"


EXECUTIVE_THEMES: Dict[str, ChartTheme] = {
    # Default: 12-color Deep Ocean Teal, Champagne Bronze & Architectural Mineral harmony
    "executive_petrol": ChartTheme(
        name="executive_petrol",
        series=(
            "005F74",  # Deep Ocean Teal (primary anchor)
            "8A7F70",  # Champagne Bronze
            "0284A0",  # Bright Ocean Teal
            "B5653B",  # Burnished Clay
            "3E6B5C",  # Mineral Pine
            "5B6782",  # Slate Indigo
            "A37930",  # Antique Brass
            "3A8799",  # Sea Mist Teal
            "7A5463",  # Smoked Plum
            "685F52",  # Champagne Dark
            "5F806C",  # Eucalyptus Sage
            "2A4D59",  # Petrol Slate
        ),
        focal_accent="C67B30",
        muted_context="D2C7B4",
        positive="0E7C66",
        negative="B84A39",
        total="005F74",
        ink="0D222B",
        muted_ink="4A5D66",
        gridline="E5E7E2",
        axis_line="C7CEC8",
        card_bg="F9F9F7",
        card_border="E5E7E2",
    ),
    # Classic Big 4 Navy/Slate preset
    "executive_navy": ChartTheme(
        name="executive_navy",
        series=("16324F", "3D5A80", "7D98B3", "B8C9D9", "D96B27", "2A7B76"),
        focal_accent="D96B27",
        muted_context="CBD5E1",
        positive="1B7F5C",
        negative="C0392B",
        total="16324F",
        ink="1E242B",
        muted_ink="5C6672",
        gridline="E6EAEF",
        axis_line="CBD2D9",
        card_bg="F8FAFC",
        card_border="DCE3EC",
    ),
    "mckinsey_blue": ChartTheme(
        name="mckinsey_blue",
        series=("051C2C", "1F56D6", "4E92CC", "9CC3E2", "00A9F4", "6E7B8B"),
        focal_accent="1F56D6",
        muted_context="D0D7DE",
        positive="0F766E",
        negative="C62828",
        total="051C2C",
        ink="111827",
        muted_ink="5A6577",
        gridline="E5E9F0",
        axis_line="C5CDD8",
        card_bg="F7F9FC",
        card_border="D8E1EC",
    ),
    "bcg_teal": ChartTheme(
        name="bcg_teal",
        series=("004B3E", "0A8754", "57A78D", "A6CFC0", "D97706", "6B7A75"),
        focal_accent="D97706",
        muted_context="D2DCD8",
        positive="0A8754",
        negative="B91C1C",
        total="004B3E",
        ink="1A2421",
        muted_ink="566660",
        gridline="E4EBE8",
        axis_line="C4D1CC",
        card_bg="F6FAF8",
        card_border="D4E3DC",
    ),
    "bain_crimson": ChartTheme(
        name="bain_crimson",
        series=("26292E", "CC0000", "6B7580", "A9B2BC", "D1D7DE", "8C1D18"),
        focal_accent="CC0000",
        muted_context="D4D9DF",
        positive="1E7E5A",
        negative="CC0000",
        total="26292E",
        ink="1E2022",
        muted_ink="5C636A",
        gridline="E8EBEE",
        axis_line="C9CFD6",
        card_bg="FAFAFB",
        card_border="DFE3E8",
    ),
    "modern_editorial": ChartTheme(
        name="modern_editorial",
        series=("1D2B53", "E85D4A", "2A9D8F", "E9C46A", "5C6B73", "7B6D8D"),
        focal_accent="E85D4A",
        muted_context="D5DCE2",
        positive="2A9D8F",
        negative="D64545",
        total="1D2B53",
        ink="1F2430",
        muted_ink="5D6675",
        gridline="EAECEF",
        axis_line="CFD6DE",
        card_bg="FAFBFD",
        card_border="E2E6EC",
    ),
    "ibcs_monochrome": ChartTheme(
        name="ibcs_monochrome",
        series=("222222", "7A7A7A", "B8B8B8", "4D4D4D", "D6D6D6", "1E8E3E"),
        focal_accent="111111",
        muted_context="D9D9D9",
        positive="1E8E3E",
        negative="D93025",
        total="222222",
        ink="1A1A1A",
        muted_ink="595959",
        gridline="EAEAEA",
        axis_line="BFBFBF",
        card_bg="F9F9F9",
        card_border="DCDCDC",
    ),
    # Optional preset when explicitly requested
    "colorblind_safe": ChartTheme(
        name="colorblind_safe",
        series=("0072B2", "E69F00", "009E73", "56B4E9", "D55E00", "CC79A7"),
        focal_accent="D55E00",
        muted_context="CBD5E1",
        positive="009E73",
        negative="D55E00",
        total="0072B2",
        ink="1E242B",
        muted_ink="5C6672",
        gridline="E6EAEF",
        axis_line="CBD2D9",
        card_bg="F8FAFC",
        card_border="DCE3EC",
    ),
}


def get_theme(name: Optional[str] = None, font_family: Optional[str] = None) -> ChartTheme:
    key = str(name or "executive_petrol").strip().lower().replace("-", "_").replace(" ", "_")
    theme = EXECUTIVE_THEMES.get(key)
    if theme is None:
        raise ValueError(f"Unknown theme '{name}'. Valid themes: {', '.join(sorted(EXECUTIVE_THEMES))}.")
    if font_family and str(font_family).strip():
        return ChartTheme(
            **{**theme.__dict__, "font_family": str(font_family).strip()}
        )
    return theme


def normalize_hex(raw: Any, fallback: str = "16324F") -> str:
    s = str(raw or "").strip().lstrip("#").upper()
    if len(s) == 6 and all(ch in "0123456789ABCDEF" for ch in s):
        return s
    return fallback


def pick_contrast_text(hex_bg: str) -> str:
    h = normalize_hex(hex_bg, "16324F")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    return "FFFFFF" if luminance < 0.56 else "1E242B"


def interpolate_hex(hex_a: str, hex_b: str, t: float) -> str:
    t = max(0.0, min(1.0, float(t)))
    a = normalize_hex(hex_a, "F8FAFC")
    b = normalize_hex(hex_b, "16324F")
    r = round(int(a[0:2], 16) + (int(b[0:2], 16) - int(a[0:2], 16)) * t)
    g = round(int(a[2:4], 16) + (int(b[2:4], 16) - int(a[2:4], 16)) * t)
    bl = round(int(a[4:6], 16) + (int(b[4:6], 16) - int(a[4:6], 16)) * t)
    return f"{r:02X}{g:02X}{bl:02X}"


def resolve_series_colors(
    series: Sequence[Dict[str, Any]],
    theme: ChartTheme,
    custom_colors: Optional[Sequence[str]] = None,
    highlight_series: Optional[Sequence[Any]] = None,
) -> List[str]:
    """Resolve executive series palette with optional focal highlighting."""
    custom = [normalize_hex(c) for c in (custom_colors or []) if c]
    hl_names = {str(h).strip().lower() for h in (highlight_series or []) if isinstance(h, str)}
    hl_idx = {int(h) for h in (highlight_series or []) if isinstance(h, int) or (isinstance(h, str) and h.isdigit())}
    has_hl = bool(hl_names or hl_idx)

    out: List[str] = []
    for i, s in enumerate(series):
        explicit = s.get("color")
        if explicit:
            out.append(normalize_hex(explicit, theme.series[0]))
            continue
        if has_hl:
            sname = str(s.get("name") or "").strip().lower()
            if i in hl_idx or (sname and sname in hl_names):
                out.append(theme.focal_accent if len(series) > 1 else theme.series[0])
            else:
                out.append(theme.muted_context)
            continue
        if i < len(custom):
            out.append(custom[i])
        else:
            out.append(theme.series[i % len(theme.series)])
    return out


def typography_scale(host: str) -> Dict[str, float]:
    """Return studio typography sizes (points) tailored for Word vs PowerPoint."""
    if host == "ppt":
        return {"title": 16.0, "subtitle": 10.5, "axis": 9.5, "label": 9.5, "legend": 9.5, "footnote": 8.0}
    return {"title": 13.0, "subtitle": 9.5, "axis": 8.5, "label": 8.5, "legend": 8.5, "footnote": 7.5}


def assert_no_formula_strings(values: Sequence[Any], context: str = "values") -> None:
    """Reject Excel formula strings in chart arrays so models never compute inside Word/PPT."""
    for v in values:
        if isinstance(v, str) and v.strip().startswith("="):
            raise ValueError(
                f"Formula string '{v.strip()}' is not allowed in {context}. "
                "Compute financial math inside Excel and pass evaluated numbers or use data_mode='linked_excel'."
            )


def validate_chart_spec(
    meta: ChartSpecMeta,
    categories: Sequence[Any],
    series: Sequence[Dict[str, Any]],
    *,
    number_format: Optional[str] = None,
    source_footnote: Optional[str] = None,
    strict_design: bool = False,
) -> Tuple[List[str], Dict[str, Any]]:
    """Run tiered design guardrails: hard-reject invalid data/breaks; warn on soft smells."""
    warnings: List[str] = []
    auto_fixes: Dict[str, Any] = {}

    if not series and meta.family not in ("kpi", "flow"):
        raise ValueError("series must be a non-empty list of series dicts (e.g., [{'name': 'Revenue', 'values': [10, 20]}]).")

    # Validate numeric arrays and forbid formula strings
    all_nums: List[float] = []
    for idx, s in enumerate(series):
        for key in ("values", "x_values", "y_values", "sizes"):
            arr = s.get(key)
            if isinstance(arr, list):
                assert_no_formula_strings(arr, f"series[{idx}].{key}")
                for item in arr:
                    if item is not None:
                        try:
                            num_v = float(item)
                        except (TypeError, ValueError) as exc:
                            raise ValueError(f"Non-numeric value '{item}' in series[{idx}].{key}.") from exc
                        if not math.isfinite(num_v):
                            raise ValueError(f"Non-finite numeric value '{item}' (NaN/Inf) in series[{idx}].{key}.")
                        all_nums.append(num_v)

    if not meta.allow_negative and any(v < 0 for v in all_nums):
        raise ValueError(
            f"Chart type '{meta.key}' does not support negative values. "
            "Use 'variance_bar', 'waterfall', or 'column_clustered' for signed data."
        )

    cat_count = len(categories) if categories else (len(series[0].get("values") or []) if series else 0)

    # Pie / Doughnut slice discipline
    if meta.key in ("pie", "doughnut"):
        if cat_count > 7:
            raise ValueError(
                f"'{meta.key}' has {cat_count} slices (hard max is 7 for executive legibility). "
                "Use 'bar_clustered', 'treemap', or group tail items into 'Other'."
            )
        if cat_count > 5:
            warnings.append(
                f"'{meta.key}' has {cat_count} slices (recommended <=5). Consider 'bar_clustered' or grouping minor slices into 'Other'."
            )

    # Stock series count checks
    if meta.key == "stock_hlc" and len(series) < 3:
        raise ValueError("stock_hlc requires 3 series in order: High, Low, Close.")
    if meta.key == "stock_ohlc" and len(series) < 4:
        raise ValueError("stock_ohlc requires 4 series in order: Open, High, Low, Close.")
    if meta.key == "stock_vhlc" and len(series) < 4:
        raise ValueError("stock_vhlc requires 4 series in order: Volume, High, Low, Close.")
    if meta.key == "stock_vohlc" and len(series) < 5:
        raise ValueError("stock_vohlc requires 5 series in order: Volume, Open, High, Low, Close.")

    # Vertical column long-label guardrail
    if meta.key in ("column_clustered", "column_stacked", "column_stacked_100") and categories:
        max_len = max(len(str(c)) for c in categories)
        if max_len > 14 or cat_count > 8:
            warnings.append(
                f"Vertical '{meta.key}' has {cat_count} categories (max label length {max_len}). "
                "Consider 'bar_clustered' (horizontal) to prevent diagonal or clipped labels."
            )

    # Missing units/source advisories
    if not number_format and meta.family not in ("kpi", "flow"):
        warnings.append("No number_format specified; supply explicit units (e.g., '$#,##0.0', '0.0%') for executive clarity.")
    if not source_footnote:
        warnings.append("No source footnote provided; add source='Source: ...' for institutional traceability.")

    # Auto-fix defaults
    auto_fixes["show_legend"] = len(series) > 1 or meta.key in ("pie", "doughnut", "pie_of_pie", "bar_of_pie", "sunburst")
    auto_fixes["show_gridlines"] = meta.supports_axes and meta.key not in ("slope",)

    if strict_design and warnings:
        raise ValueError("strict_design=True rejected chart due to design guardrails: " + " | ".join(warnings))

    return warnings, auto_fixes
