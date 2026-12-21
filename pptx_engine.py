"""
pptx_engine.py — Zero-Drift Auto-PPTX Generator for Audit Monthly Report
Updates Audit_Present_Soft_Corporate_V2_Prompt(2).pptx in-place:
  - Preserves 100% of Soft Corporate theme, Prompt font, spacing, icons, and layout
  - Updates text runs in-place without destroying formatting
  - Regenerates crisp vector SVGs (matching exact gradients, bevels, and donut arcs)
    and swaps them in-place via OOXML asvg:svgBlip relationships
"""
from __future__ import annotations

import copy
import io
import math
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

NS_SVG = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"

# Rose Quartz Warm Glass Gradient Palettes (matched 1-to-1 with Streamlit Theme 05): (light, mid, dark)
PAL_SKY = ("#FED7AA", "#EA580C", "#C2410C")
PAL_TEAL = ("#FECDD3", "#E11D48", "#BE123C")
PAL_CORAL = ("#FDE68A", "#D97706", "#B45309")
PAL_BLUE = ("#FFEDD5", "#F97316", "#EA580C")
PAL_MINT = ("#CCFBF1", "#0F766E", "#115E59")


# ---------------------------------------------------------------------------
# Low-level OOXML helpers
# ---------------------------------------------------------------------------
def fmt_int(val: Any) -> str:
    if val is None:
        return "—"
    try:
        return f"{int(round(float(val))):,}"
    except Exception:
        return str(val)


def fmt_pct(val: float, decimals: int = 1) -> str:
    return f"{val:.{decimals}f}%"


def set_text_preserve(shape, new_text: str) -> None:
    """Update text in-place while preserving exact Prompt font, size, color, and alignment."""
    if not shape.has_text_frame:
        return
    tf = shape.text_frame
    if not tf.paragraphs:
        tf.text = new_text
        return
    p0 = tf.paragraphs[0]
    if p0.runs:
        p0.runs[0].text = new_text
        for r in p0.runs[1:]:
            r.text = ""
    else:
        p0.text = new_text
    # Clear any extra paragraphs if present
    for p in tf.paragraphs[1:]:
        for r in p.runs:
            r.text = ""


def find_shape_recursive(container, target_name: str):
    """Find a shape by exact name, searching recursively inside GROUP shapes."""
    for sh in container.shapes:
        if sh.name == target_name:
            return sh
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            found = find_shape_recursive(sh, target_name)
            if found is not None:
                return found
    return None


def replace_svg_on_shape(slide, shape, svg_str: str) -> bool:
    """Swap the embedded SVG payload of a PICTURE shape in-place."""
    el = shape._element
    svg_blip = el.find(f".//{NS_SVG}")
    if svg_blip is None:
        return False
    rid = svg_blip.get(NS_REL)
    if not rid:
        return False
    part = slide.part.related_part(rid)
    part._blob = svg_str.encode("utf-8")
    return True


def nice_axis(max_val: float, intervals: int) -> Tuple[float, List[int]]:
    """Compute a clean round y_max divisible by `intervals`."""
    if max_val <= 0:
        step = 1
        return float(step * intervals), [i * step for i in range(intervals + 1)]
    raw_step = (max_val * 1.12) / intervals
    mag = 10 ** math.floor(math.log10(raw_step))
    norm = raw_step / mag
    for nice_n in (1, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10):
        if norm <= nice_n:
            step = nice_n * mag
            break
    else:
        step = 10 * mag
    step_int = max(1, int(math.ceil(step)))
    while step_int * intervals < max_val:
        step_int += 1
    y_max = float(step_int * intervals)
    ticks = [i * step_int for i in range(intervals + 1)]
    return y_max, ticks


# ---------------------------------------------------------------------------
# Crisp Vector SVG Generators (100% faithful to Soft Corporate V2 template)
# ---------------------------------------------------------------------------
def _rounded_bar_path(x: float, y: float, w: float, h: float, r_top: float, r_bot: float) -> str:
    if h <= 0.1 or w <= 0.1:
        return ""
    rt = min(r_top, w / 2.0, h / 2.0)
    rb = min(r_bot, w / 2.0, h / 2.0)
    y2 = y + h
    x2 = x + w
    return (
        f"M{x:.3f} {y+rt:.3f}"
        f"Q{x:.3f} {y:.3f} {x+rt:.3f} {y:.3f}"
        f"H{x2-rt:.3f}"
        f"Q{x2:.3f} {y:.3f} {x2:.3f} {y+rt:.3f}"
        f"V{y2-rb:.3f}"
        f"Q{x2:.3f} {y2:.3f} {x2-rb:.3f} {y2:.3f}"
        f"H{x+rb:.3f}"
        f"Q{x:.3f} {y2:.3f} {x:.3f} {y2-rb:.3f}Z"
    )


def make_donut_svg(values: Sequence[float], colors: Sequence[str]) -> str:
    """Generate exact Soft Corporate 100x100 donut SVG (outer R=44, inner R=25)."""
    cx, cy, ro, ri = 50.0, 50.0, 44.0, 25.0
    total = sum(max(0.0, float(v)) for v in values)
    if total <= 0:
        # Empty neutral ring
        return (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">'
            '<circle cx="50" cy="50" r="34.5" fill="none" stroke="#F3DDD2" stroke-width="19"/>'
            "</svg>"
        )

    non_zero = [(max(0.0, float(v)), c) for v, c in zip(values, colors) if float(v) > 0]
    if len(non_zero) == 1:
        c = non_zero[0][1]
        return (
            f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">'
            f'<circle cx="50" cy="50" r="34.5" fill="none" stroke="{c}" stroke-width="19"/>'
            f"</svg>"
        )

    parts = ['<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">']
    angle = -math.pi / 2.0  # 12 o'clock
    for v, color in non_zero:
        frac = v / total
        sweep = frac * 2.0 * math.pi
        if sweep >= 2.0 * math.pi - 1e-6:
            sweep = 2.0 * math.pi - 1e-4
        a1, a2 = angle, angle + sweep
        large = 1 if sweep > math.pi else 0
        x1o, y1o = cx + ro * math.cos(a1), cy + ro * math.sin(a1)
        x2o, y2o = cx + ro * math.cos(a2), cy + ro * math.sin(a2)
        x2i, y2i = cx + ri * math.cos(a2), cy + ri * math.sin(a2)
        x1i, y1i = cx + ri * math.cos(a1), cy + ri * math.sin(a1)
        d = (
            f"M{x1o:.6f} {y1o:.6f} "
            f"A{ro:g} {ro:g} 0 {large} 1 {x2o:.6f} {y2o:.6f} "
            f"L{x2i:.6f} {y2i:.6f} "
            f"A{ri:g} {ri:g} 0 {large} 0 {x1i:.6f} {y1i:.6f} Z"
        )
        parts.append(f'<path d="{d}" fill="{color}"/>')
        angle = a2
    parts.append("</svg>")
    return "".join(parts)


def make_bar_svg(
    groups: Sequence[Sequence[float]],
    y_max: float,
    grid_intervals: int,
    view_w: float,
    view_h: float,
    series_palettes: Sequence[Tuple[str, str, str]],
    group_palettes: Optional[Dict[int, Tuple[str, str, str]]] = None,
    bar_fill_ratio: float = 0.64,
    draw_shadow_ellipse: bool = False,
    draw_3d_side: bool = True,
) -> str:
    """Generate exact Soft Corporate 3D-bevel rounded bar chart SVG."""
    parts = [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {view_w:g} {view_h:.6f}">']

    # Horizontal gridlines (#D8E8ED, stroke-width 1.35)
    for k in range(grid_intervals + 1):
        gy = view_h - (k / grid_intervals) * view_h
        parts.append(f'<path d="M0 {gy:.6f}H{view_w:g}" stroke="#F3DDD2" stroke-width="1.35"/>')

    if draw_shadow_ellipse:
        parts.append(
            f'<ellipse cx="{view_w/2:g}" cy="{view_h-1:.6f}" rx="{view_w*0.46:g}" ry="8" fill="#EED2C5" opacity=".46"/>'
        )

    n_groups = max(1, len(groups))
    n_series = max(1, len(groups[0])) if groups else 1
    slot_w = view_w / n_groups

    # Collect defs & bar paths
    defs = ["<defs>"]
    bar_elems: List[str] = []

    for gi, grp in enumerate(groups):
        if n_series == 1:
            bw = slot_w * bar_fill_ratio
            gap = 0.0
            start_x = gi * slot_w + (slot_w - bw) / 2.0
        else:
            usable = slot_w * (0.76 if n_series == 2 else 0.80)
            gap = usable * (0.08 if n_series == 2 else 0.05)
            bw = (usable - gap * (n_series - 1)) / n_series
            start_x = gi * slot_w + (slot_w - usable) / 2.0

        for si, raw_v in enumerate(grp):
            val = max(0.0, float(raw_v or 0.0))
            if val <= 0 or y_max <= 0:
                continue
            bh = min(view_h, (val / y_max) * view_h)
            bx = start_x + si * (bw + gap)
            by = view_h - bh

            if group_palettes and gi in group_palettes:
                c_light, c_mid, c_dark = group_palettes[gi]
            else:
                c_light, c_mid, c_dark = series_palettes[si % len(series_palettes)]

            gid = f"b{gi}_{si}"
            defs.append(
                f'<linearGradient id="{gid}" x1="0%" y1="0%" x2="15%" y2="100%">'
                f'<stop offset="0" stop-color="{c_light}"/>'
                f'<stop offset=".30" stop-color="{c_light}"/>'
                f'<stop offset="1" stop-color="{c_mid}"/></linearGradient>'
                f'<linearGradient id="{gid}s" x1="0%" y1="0%" x2="100%" y2="85%">'
                f'<stop offset="0" stop-color="{c_light}"/>'
                f'<stop offset=".55" stop-color="{c_mid}"/>'
                f'<stop offset="1" stop-color="{c_dark}"/></linearGradient>'
                f'<linearGradient id="{gid}shine" x1="0%" y1="0%" x2="0%" y2="100%">'
                f'<stop stop-color="#FFFFFF" stop-opacity=".57"/>'
                f'<stop offset="1" stop-color="#FFFFFF" stop-opacity="0"/></linearGradient>'
            )

            r_top = min(22.0, bw * 0.24)
            r_bot = min(8.8, bw * 0.10)

            # 1) 3D side/back bevel layer
            if draw_3d_side and bw > 35:
                dx = bw * 0.072
                dy = min(6.7, bh * 0.12)
                d_side = _rounded_bar_path(bx + dx, max(0.0, by - dy), bw, bh + dy, r_top, r_bot)
                if d_side:
                    bar_elems.append(f'<path d="{d_side}" fill="url(#{gid}s)"/>')

            # 2) Main bar body
            d_main = _rounded_bar_path(bx, by, bw, bh, r_top, r_bot)
            if d_main:
                bar_elems.append(f'<path d="{d_main}" fill="url(#{gid})"/>')

            # 3) Top shine highlight
            pad = max(0.7, min(1.3, bw * 0.025))
            shine_h = min(max(4.0, bw * 0.18), bh * 0.45)
            if shine_h > 1.0 and bw > pad * 2 + 2:
                d_shine = _rounded_bar_path(
                    bx + pad, by + pad * 0.6, bw - pad * 2, shine_h, max(1.0, r_top - 2.0), 0.0
                )
                if d_shine:
                    bar_elems.append(f'<path d="{d_shine}" fill="url(#{gid}shine)"/>')

    defs.append("</defs>")
    parts.extend(defs)
    parts.extend(bar_elems)
    parts.append("</svg>")
    return "".join(parts)


# ---------------------------------------------------------------------------
# Slide Updaters (1, 4, 6, 8, 10, 12, 14, 16, 18, 20)
# ---------------------------------------------------------------------------
def _update_slide_01(slide, data: Dict[str, Any]) -> None:
    set_text_preserve(slide.shapes[8], data["month_full"])
    presenters = data.get("presenters") or ["", ""]
    if len(presenters) >= 1:
        set_text_preserve(slide.shapes[10], presenters[0])
    if len(presenters) >= 2:
        set_text_preserve(slide.shapes[11], presenters[1])


def _update_slide_04(slide, data: Dict[str, Any]) -> None:
    pd = data["product_day"]
    set_text_preserve(slide.shapes[2], f"Product/Day {data['month_full']}")
    set_text_preserve(slide.shapes[17], fmt_int(pd["total"]))
    set_text_preserve(slide.shapes[21], f"{data['prev1_compact']} = {fmt_int(pd['prev_work'])}")
    set_text_preserve(slide.shapes[24], f"{data['month_compact']} = {fmt_int(pd['curr_work'])}")

    # Group 155 (Class ไม่ตรง, HQ สูญหาย, รถยกเว้น)
    grp155 = slide.shapes[26]
    t27 = find_shape_recursive(grp155, "Text 27")
    t30 = find_shape_recursive(grp155, "Text 30")
    t33 = find_shape_recursive(grp155, "Text 33")
    if t27:
        set_text_preserve(t27, fmt_int(pd["class_err"]))
    if t30:
        set_text_preserve(t30, fmt_int(pd["hq"]))
    if t33:
        set_text_preserve(t33, fmt_int(pd["exempt"]))

    # Daily chart (30 days in template)
    daily = pd["daily"][:30]
    n_days = len(daily) if daily else 30
    day_vals = [int(x[1] if isinstance(x, (tuple, list)) else (x or 0)) for x in daily]
    while len(day_vals) < 30:
        day_vals.append(0)
    non_zero_days = [(i, v) for i, v in enumerate(day_vals) if v > 0]
    min_idx = min(non_zero_days, key=lambda x: x[1])[0] if non_zero_days else 0
    max_idx = max(non_zero_days, key=lambda x: x[1])[0] if non_zero_days else 0

    set_text_preserve(slide.shapes[28], f"จำนวนรายการรายวัน (1–{n_days} {data['month_full']})")

    # Y-axis (shapes[29..35], 6 intervals)
    y_max_d, ticks_d = nice_axis(max(day_vals) if day_vals else 300, 6)
    for k, tick in enumerate(ticks_d):
        set_text_preserve(slide.shapes[29 + k], fmt_int(tick))

    # Daily SVG (shapes[36], viewBox 1200 x 254.545)
    grp_pal = {min_idx: PAL_TEAL, max_idx: PAL_TEAL}
    svg_daily = make_bar_svg(
        groups=[[v] for v in day_vals],
        y_max=y_max_d,
        grid_intervals=6,
        view_w=1200.0,
        view_h=254.545455,
        series_palettes=[PAL_SKY],
        group_palettes=grp_pal,
        bar_fill_ratio=0.72,
        draw_shadow_ellipse=False,
        draw_3d_side=False,
    )
    replace_svg_on_shape(slide, slide.shapes[36], svg_daily)

    # Daily floating data labels (shapes[67..71] = days 1..5, [72..73] = Min pill, [74..96] = days 7..29, [97..98] = Max pill)
    # Build mapping of the 28 regular day label shapes + Min/Max pill shapes
    chart_sh = slide.shapes[36]
    chart_left = chart_sh.left
    chart_top = chart_sh.top
    chart_w = chart_sh.width
    chart_h = chart_sh.height
    slot_w_emu = chart_w / 30.0

    regular_label_indices = list(range(67, 72)) + list(range(74, 97))  # 28 shapes
    non_special_days = [i for i in range(30) if i not in (min_idx, max_idx)]

    for sh_idx, day_i in zip(regular_label_indices, non_special_days):
        sh = slide.shapes[sh_idx]
        val = day_vals[day_i]
        set_text_preserve(sh, str(val) if val > 0 else "")
        bar_h_emu = int((val / y_max_d) * chart_h) if y_max_d > 0 else 0
        sh.left = int(chart_left + day_i * slot_w_emu + (slot_w_emu - sh.width) / 2)
        sh.top = int(chart_top + chart_h - bar_h_emu - sh.height - Inches(0.02))

    # Position Min pill ([72] bg, [73] text) and Max pill ([97] bg, [98] text)
    def _place_pill(bg_sh, txt_sh, day_i: int, prefix: str, val: int) -> None:
        set_text_preserve(txt_sh, f"{prefix} {val}")
        bar_h_emu = int((val / y_max_d) * chart_h) if y_max_d > 0 else 0
        center_x = chart_left + (day_i + 0.5) * slot_w_emu
        # Clamp inside chart horizontal bounds
        left_x = int(max(chart_left - Inches(0.05), min(center_x - bg_sh.width / 2, chart_left + chart_w - bg_sh.width + Inches(0.05))))
        top_y = int(chart_top + chart_h - bar_h_emu - bg_sh.height - Inches(0.03))
        top_y = max(int(chart_top - Inches(0.18)), top_y)
        dx = txt_sh.left - bg_sh.left
        dy = txt_sh.top - bg_sh.top
        bg_sh.left = left_x
        bg_sh.top = top_y
        txt_sh.left = left_x + dx
        txt_sh.top = top_y + dy

    _place_pill(slide.shapes[72], slide.shapes[73], min_idx, "Min", day_vals[min_idx])
    _place_pill(slide.shapes[97], slide.shapes[98], max_idx, "Max", day_vals[max_idx])

    # 3-month chart (shapes[99..106] Y-axis, [107] SVG, [108..110] X-labels, [111..113] data labels)
    m3 = pd["three_months"]
    y_max_3, ticks_3 = nice_axis(max(m3) if m3 else 7000, 7)
    for k, tick in enumerate(ticks_3):
        set_text_preserve(slide.shapes[99 + k], fmt_int(tick))
    svg_3m = make_bar_svg(
        groups=[[v] for v in m3],
        y_max=y_max_3,
        grid_intervals=7,
        view_w=1200.0,
        view_h=1126.829268,
        series_palettes=[PAL_SKY],
        group_palettes={2: PAL_TEAL},
        bar_fill_ratio=0.64,
        draw_shadow_ellipse=True,
        draw_3d_side=True,
    )
    replace_svg_on_shape(slide, slide.shapes[107], svg_3m)

    c3 = slide.shapes[107]
    for i in range(3):
        set_text_preserve(slide.shapes[108 + i], data["three_months_short"][i])
        lbl = slide.shapes[111 + i]
        set_text_preserve(lbl, fmt_int(m3[i]))
        bh = int((m3[i] / y_max_3) * c3.height) if y_max_3 > 0 else 0
        lbl.top = int(c3.top + c3.height - bh - lbl.height - Inches(0.06))

    # Group 164 (MoM)
    grp164 = slide.shapes[114]
    t131 = find_shape_recursive(grp164, "Text 131")
    t132 = find_shape_recursive(grp164, "Text 132")
    if t131:
        set_text_preserve(t131, pd["mom"]["label"])
    if t132:
        set_text_preserve(t132, pd["mom"]["pct_text"])

    # Group 161 (Avg / Min / Max bottom pill)
    grp161 = slide.shapes[117]
    t37 = find_shape_recursive(grp161, "Text 37")
    t41 = find_shape_recursive(grp161, "Text 41")
    t44 = find_shape_recursive(grp161, "Text 44")
    if t37:
        set_text_preserve(t37, fmt_int(pd["avg_day"]))
    if t41:
        set_text_preserve(t41, fmt_int(pd["min_day"]))
    if t44:
        set_text_preserve(t44, fmt_int(pd["max_day"]))


def _update_slide_06(slide, data: Dict[str, Any]) -> None:
    ce = data["class_err"]
    set_text_preserve(slide.shapes[2], f"Class ไม่ตรง {data['month_full']}")
    set_text_preserve(slide.shapes[16], fmt_int(ce["total"]))

    # R2..R7 (shapes 21, 24, 27, 30, 33, 36)
    for idx, (_, val) in enumerate(ce["r2_r7"][:6]):
        set_text_preserve(slide.shapes[21 + idx * 3], fmt_int(val))

    # Others (shapes 41, 44, 47, 50, 53)
    for idx, (_, val) in enumerate(ce["others"][:5]):
        set_text_preserve(slide.shapes[41 + idx * 3], fmt_int(val))

    # Member / Non-Member
    set_text_preserve(slide.shapes[58], fmt_int(ce["non_member"]))
    set_text_preserve(slide.shapes[61], fmt_int(ce["member"]))
    nm_pct = ce["non_member_pct"]
    m_pct = ce["member_pct"]
    set_text_preserve(slide.shapes[65], f"Non-Member {fmt_pct(nm_pct, 1)}")
    set_text_preserve(slide.shapes[66], f"Member {fmt_pct(m_pct, 1)}")
    # Dynamic stacked bar fill width (shapes[63] = full bg, shapes[64] = teal fill)
    full_w = slide.shapes[63].width
    ratio = max(0.02, min(1.0, nm_pct / 100.0)) if (ce["non_member"] + ce["member"]) > 0 else 0.5
    slide.shapes[64].width = int(full_w * ratio)

    # 3-month chart
    m3 = ce["three_months"]
    y_max_3, ticks_3 = nice_axis(max(m3) if m3 else 6000, 6)
    for k, tick in enumerate(ticks_3):
        set_text_preserve(slide.shapes[67 + k], fmt_int(tick))
    svg_3m = make_bar_svg(
        groups=[[v] for v in m3],
        y_max=y_max_3,
        grid_intervals=6,
        view_w=1200.0,
        view_h=1126.829268,
        series_palettes=[PAL_SKY],
        group_palettes={2: PAL_TEAL},
        bar_fill_ratio=0.64,
        draw_shadow_ellipse=True,
        draw_3d_side=True,
    )
    replace_svg_on_shape(slide, slide.shapes[74], svg_3m)

    c3 = slide.shapes[74]
    for i in range(3):
        set_text_preserve(slide.shapes[75 + i], data["three_months_short"][i])
        lbl = slide.shapes[78 + i]
        set_text_preserve(lbl, fmt_int(m3[i]))
        bh = int((m3[i] / y_max_3) * c3.height) if y_max_3 > 0 else 0
        lbl.top = int(c3.top + c3.height - bh - lbl.height - Inches(0.06))

    set_text_preserve(slide.shapes[84], ce["mom"]["label"])
    set_text_preserve(slide.shapes[85], ce["mom"]["pct_text"])


def _update_slide_08(slide, data: Dict[str, Any]) -> None:
    hq = data["hq"]
    set_text_preserve(slide.shapes[2], f"HQ สูญหาย {data['month_full']}")
    set_text_preserve(slide.shapes[16], fmt_int(hq["total"]))
    set_text_preserve(slide.shapes[20], fmt_int(hq["total"]))

    f_curr = hq["found"][2]
    nf_curr = hq["not_found"][2]
    tot = max(1, f_curr + nf_curr)
    set_text_preserve(slide.shapes[24], fmt_int(f_curr))
    set_text_preserve(slide.shapes[25], fmt_pct(f_curr / tot * 100.0, 1))
    set_text_preserve(slide.shapes[29], fmt_int(nf_curr))
    set_text_preserve(slide.shapes[30], fmt_pct(nf_curr / tot * 100.0, 1))

    # Donut SVG (shapes[19])
    replace_svg_on_shape(slide, slide.shapes[19], make_donut_svg([f_curr, nf_curr], ["#E11D48", "#D97706"]))

    # 3m total cards ([32,33], [35,36], [38,39])
    for i in range(3):
        set_text_preserve(slide.shapes[32 + i * 3], data["three_months_short"][i])
        set_text_preserve(slide.shapes[33 + i * 3], fmt_int(hq["totals"][i]))

    # 3m 2-series chart ([44..47] Y-axis 3 intervals, [48] SVG, [49..51] X-labels, [52..57] data labels)
    pairs = [[hq["found"][i], hq["not_found"][i]] for i in range(3)]
    max_bar = max([v for p in pairs for v in p] or [600])
    y_max, ticks = nice_axis(max_bar, 3)
    for k, tick in enumerate(ticks):
        set_text_preserve(slide.shapes[44 + k], fmt_int(tick))

    svg_3m = make_bar_svg(
        groups=pairs,
        y_max=y_max,
        grid_intervals=3,
        view_w=1200.0,
        view_h=751.367781,
        series_palettes=[PAL_TEAL, PAL_CORAL],
        draw_shadow_ellipse=False,
        draw_3d_side=True,
    )
    replace_svg_on_shape(slide, slide.shapes[48], svg_3m)

    c3 = slide.shapes[48]
    for i in range(3):
        set_text_preserve(slide.shapes[49 + i], data["three_months_short"][i])
        for si in range(2):
            lbl = slide.shapes[52 + i * 2 + si]
            v = pairs[i][si]
            set_text_preserve(lbl, fmt_int(v))
            bh = int((v / y_max) * c3.height) if y_max > 0 else 0
            lbl.top = int(c3.top + c3.height - bh - lbl.height - Inches(0.04))

    set_text_preserve(slide.shapes[61], hq["mom"]["label"])
    set_text_preserve(slide.shapes[62], hq["mom"]["pct_text"])


def _update_slide_10(slide, data: Dict[str, Any]) -> None:
    ex = data["exempt"]
    set_text_preserve(slide.shapes[2], f"รถยกเว้น {data['month_full']}")
    set_text_preserve(slide.shapes[16], fmt_int(ex["total"]))

    # Dynamic exempt vehicle cards (show ONLY items with value > 0; auto-fit 1..12 items cleanly)
    active_items = [(str(n).strip(), int(v)) for n, v in ex["items"] if str(n).strip() and int(v) > 0]
    if len(active_items) > 12:
        other_sum = sum(v for _, v in active_items[11:])
        active_items = active_items[:11] + [(f"อื่น ๆ ({len(active_items) - 11} ประเภท)", other_sum)]

    # Existing 6 template card triplets: (bg, label, value)
    triplets = [
        (slide.shapes[17 + k * 3], slide.shapes[18 + k * 3], slide.shapes[19 + k * 3])
        for k in range(6)
    ]

    # Helper to clone a template card triplet with unique OOXML cNvPr IDs
    def _max_shape_id() -> int:
        mx = 100
        for el in slide.shapes._spTree.iter():
            sid = el.get("id")
            if sid and sid.isdigit():
                mx = max(mx, int(sid))
        return mx

    def _clone_triplet(next_id: int):
        spTree = slide.shapes._spTree
        clones = []
        for orig_sh in triplets[0]:
            el = copy.deepcopy(orig_sh._element)
            cNvPr = el.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
            if cNvPr is not None:
                next_id += 1
                cNvPr.set("id", str(next_id))
                cNvPr.set("name", f"ExemptDyn_{next_id}")
            spTree.append(el)
            clones.append(slide.shapes[-1])
        return tuple(clones), next_id

    def _set_font_size(sh, pt_val: float, align=None) -> None:
        if not sh.has_text_frame:
            return
        for p in sh.text_frame.paragraphs:
            if align is not None:
                p.alignment = align
            for r in p.runs:
                r.font.size = Pt(pt_val)

    n_items = len(active_items)

    # First handle 3-month chart BEFORE removing/adding card shapes so indices 35..53 stay intact!
    m3 = ex["three_months"]
    y_max, ticks = nice_axis(max(m3) if m3 else 18, 6)
    for k, tick in enumerate(ticks):
        set_text_preserve(slide.shapes[35 + k], fmt_int(tick))
    svg_3m = make_bar_svg(
        groups=[[v] for v in m3],
        y_max=y_max,
        grid_intervals=6,
        view_w=1200.0,
        view_h=1126.829268,
        series_palettes=[PAL_SKY],
        group_palettes={2: PAL_TEAL},
        bar_fill_ratio=0.64,
        draw_shadow_ellipse=True,
        draw_3d_side=True,
    )
    replace_svg_on_shape(slide, slide.shapes[42], svg_3m)

    c3 = slide.shapes[42]
    for i in range(3):
        set_text_preserve(slide.shapes[43 + i], data["three_months_short"][i])
        lbl = slide.shapes[46 + i]
        set_text_preserve(lbl, fmt_int(m3[i]))
        bh = int((m3[i] / y_max) * c3.height) if y_max > 0 else 0
        lbl.top = int(c3.top + c3.height - bh - lbl.height - Inches(0.06))

    set_text_preserve(slide.shapes[52], ex["mom"]["label"])
    set_text_preserve(slide.shapes[53], ex["mom"]["pct_text"])

    # Now arrange cards cleanly without affecting any downstream indices
    if n_items <= 6:
        # Keep exact original 2x3 template geometry for active items; remove unused cards
        for idx, (name, val) in enumerate(active_items):
            _, lbl_sh, val_sh = triplets[idx]
            set_text_preserve(lbl_sh, name)
            set_text_preserve(val_sh, fmt_int(val))
        for idx in range(n_items, 6):
            for sh in triplets[idx]:
                parent = sh._element.getparent()
                if parent is not None:
                    parent.remove(sh._element)
        return

    # Need 7..12 cards: clone extra triplets from Card 0
    next_id = _max_shape_id()
    all_triplets = list(triplets)
    while len(all_triplets) < n_items:
        new_trip, next_id = _clone_triplet(next_id)
        all_triplets.append(new_trip)

    x0, y0 = 0.68, 3.49
    zone_w, zone_h = 7.43, 3.02
    cols = 3
    rows = 3 if n_items <= 9 else 4
    gap_x = 0.14
    gap_y = 0.13 if rows == 3 else 0.10
    card_w = (zone_w - gap_x * (cols - 1)) / cols
    card_h = (zone_h - gap_y * (rows - 1)) / rows

    for idx, (name, val) in enumerate(active_items):
        r = idx // cols
        c = idx % cols
        cx = x0 + c * (card_w + gap_x)
        cy = y0 + r * (card_h + gap_y)
        bg_sh, lbl_sh, val_sh = all_triplets[idx]

        bg_sh.left = int(Inches(cx))
        bg_sh.top = int(Inches(cy))
        bg_sh.width = int(Inches(card_w))
        bg_sh.height = int(Inches(card_h))

        set_text_preserve(lbl_sh, name)
        set_text_preserve(val_sh, fmt_int(val))

        if rows == 3:
            # 3x3 vertical card (same 0.92" height as template)
            lbl_sh.left = int(Inches(cx + 0.14))
            lbl_sh.top = int(Inches(cy + 0.10))
            lbl_sh.width = int(Inches(card_w - 0.28))
            lbl_sh.height = int(Inches(0.30))
            _set_font_size(lbl_sh, 11.5)

            val_sh.left = int(Inches(cx + 0.14))
            val_sh.top = int(Inches(cy + 0.42))
            val_sh.width = int(Inches(card_w - 0.28))
            val_sh.height = int(Inches(0.42))
            _set_font_size(val_sh, 23.0)
        else:
            # 3x4 compact horizontal card (name left, bold value right — zero vertical clip)
            lbl_sh.left = int(Inches(cx + 0.13))
            lbl_sh.top = int(Inches(cy + 0.18))
            lbl_sh.width = int(Inches(card_w - 0.86))
            lbl_sh.height = int(Inches(0.32))
            _set_font_size(lbl_sh, 10.5)

            val_sh.left = int(Inches(cx + card_w - 0.72))
            val_sh.top = int(Inches(cy + 0.13))
            val_sh.width = int(Inches(0.59))
            val_sh.height = int(Inches(0.42))
            _set_font_size(val_sh, 19.0, align=PP_ALIGN.RIGHT)
    return


def _update_slide_12(slide, data: Dict[str, Any]) -> None:
    dp = data["dispute"]
    set_text_preserve(slide.shapes[2], f"Dispute {data['month_full']}")
    set_text_preserve(slide.shapes[16], fmt_int(dp["total"]))
    set_text_preserve(slide.shapes[20], fmt_int(dp["total"]))

    n_curr = dp["normal"][2]
    e_curr = dp["exempt"][2]
    tot = max(1, n_curr + e_curr)
    set_text_preserve(slide.shapes[24], fmt_int(n_curr))
    set_text_preserve(slide.shapes[25], fmt_pct(n_curr / tot * 100.0, 1))
    set_text_preserve(slide.shapes[29], fmt_int(e_curr))
    set_text_preserve(slide.shapes[30], fmt_pct(e_curr / tot * 100.0, 1))

    replace_svg_on_shape(slide, slide.shapes[19], make_donut_svg([n_curr, e_curr], ["#E11D48", "#D97706"]))

    for i in range(3):
        set_text_preserve(slide.shapes[32 + i * 3], data["three_months_short"][i])
        set_text_preserve(slide.shapes[33 + i * 3], fmt_int(dp["totals"][i]))

    pairs = [[dp["normal"][i], dp["exempt"][i]] for i in range(3)]
    max_bar = max([v for p in pairs for v in p] or [4000])
    y_max, ticks = nice_axis(max_bar, 4)
    for k, tick in enumerate(ticks):
        set_text_preserve(slide.shapes[44 + k], fmt_int(tick))

    svg_3m = make_bar_svg(
        groups=pairs,
        y_max=y_max,
        grid_intervals=4,
        view_w=1200.0,
        view_h=751.367781,
        series_palettes=[PAL_TEAL, PAL_CORAL],
        draw_shadow_ellipse=False,
        draw_3d_side=True,
    )
    replace_svg_on_shape(slide, slide.shapes[49], svg_3m)

    c3 = slide.shapes[49]
    for i in range(3):
        set_text_preserve(slide.shapes[50 + i], data["three_months_short"][i])
        for si in range(2):
            lbl = slide.shapes[53 + i * 2 + si]
            v = pairs[i][si]
            set_text_preserve(lbl, fmt_int(v))
            bh = int((v / y_max) * c3.height) if y_max > 0 else 0
            lbl.top = int(c3.top + c3.height - bh - lbl.height - Inches(0.04))

    set_text_preserve(slide.shapes[62], dp["mom"]["label"])
    set_text_preserve(slide.shapes[63], dp["mom"]["pct_text"])


def _update_slide_14(slide, data: Dict[str, Any]) -> None:
    tm = data["txn_manual"]
    set_text_preserve(slide.shapes[2], f"TXN Manual {data['month_full']}")
    set_text_preserve(slide.shapes[16], fmt_int(tm["total"]))
    set_text_preserve(slide.shapes[20], fmt_int(tm["total"]))

    l_c, w_c, t_c = tm["lost"][2], tm["wrong"][2], tm["tow"][2]
    tot = max(1, l_c + w_c + t_c)
    set_text_preserve(slide.shapes[24], fmt_int(l_c))
    set_text_preserve(slide.shapes[25], fmt_pct(l_c / tot * 100.0, 1))
    set_text_preserve(slide.shapes[29], fmt_int(w_c))
    set_text_preserve(slide.shapes[30], fmt_pct(w_c / tot * 100.0, 1))
    set_text_preserve(slide.shapes[34], fmt_int(t_c))
    set_text_preserve(slide.shapes[35], fmt_pct(t_c / tot * 100.0, 1))

    replace_svg_on_shape(
        slide, slide.shapes[19], make_donut_svg([l_c, w_c, t_c], ["#F97316", "#D97706", "#0F766E"])
    )

    for i in range(3):
        set_text_preserve(slide.shapes[37 + i * 3], data["three_months_short"][i])
        set_text_preserve(slide.shapes[38 + i * 3], fmt_int(tm["totals"][i]))

    triples = [[tm["lost"][i], tm["wrong"][i], tm["tow"][i]] for i in range(3)]
    max_bar = max([v for tr in triples for v in tr] or [400])
    y_max, ticks = nice_axis(max_bar, 4)
    for k, tick in enumerate(ticks):
        set_text_preserve(slide.shapes[51 + k], fmt_int(tick))

    svg_3m = make_bar_svg(
        groups=triples,
        y_max=y_max,
        grid_intervals=4,
        view_w=1200.0,
        view_h=751.367781,
        series_palettes=[PAL_BLUE, PAL_CORAL, PAL_MINT],
        draw_shadow_ellipse=False,
        draw_3d_side=True,
    )
    replace_svg_on_shape(slide, slide.shapes[56], svg_3m)

    c3 = slide.shapes[56]
    for i in range(3):
        set_text_preserve(slide.shapes[57 + i], data["three_months_short"][i])
        for si in range(3):
            lbl = slide.shapes[60 + i * 3 + si]
            v = triples[i][si]
            set_text_preserve(lbl, fmt_int(v))
            bh = int((v / y_max) * c3.height) if y_max > 0 else 0
            lbl.top = int(c3.top + c3.height - bh - lbl.height - Inches(0.04))

    set_text_preserve(slide.shapes[72], tm["mom"]["label"])
    set_text_preserve(slide.shapes[73], tm["mom"]["pct_text"])


def _update_slide_16(slide, data: Dict[str, Any]) -> None:
    comp = data["compensation"]
    set_text_preserve(slide.shapes[11], fmt_int(comp["avg67_curr"]))
    set_text_preserve(slide.shapes[14], fmt_int(comp["avg68_curr"]))
    set_text_preserve(slide.shapes[72], fmt_int(comp["avg67_back"]))
    set_text_preserve(slide.shapes[75], fmt_int(comp["avg68_back"]))

    # Update MoM summary box (Group 141)
    grp141 = slide.shapes[129]
    t133 = find_shape_recursive(grp141, "Text 133")
    t134 = find_shape_recursive(grp141, "Text 134")
    if t133:
        set_text_preserve(t133, f"ชดเชยส่วนต่าง {comp['mom']['label']}")
    if t134:
        set_text_preserve(t134, comp["mom"]["pct_text"])

    # Update 12-month labels AND hide dots/lines for any month without data (or after selected month)
    curr_lbls = [27, 31, 35, 39, 43, 47, 51, 55, 59, 63, 65, 67]
    curr_dots = [26, 30, 34, 38, 42, 46, 50, 54, 58, 62, None, None]
    curr_lines = [None, 29, 33, 37, 41, 45, 49, 53, 57, 61, None, None]

    back_lbls = [88, 92, 96, 100, 104, 108, 112, 116, 120, 124, 126, 128]
    back_dots = [87, 91, 95, 99, 103, 107, 111, 115, 119, 123, None, None]
    back_lines = [None, 90, 94, 98, 102, 106, 110, 114, 118, 122, None, None]

    to_remove = []

    def _apply_series(values, lbls, dots, lines, dash_y_in: float) -> None:
        for idx, sh_i in enumerate(lbls):
            val = values[idx] if idx < len(values) else None
            lbl_sh = slide.shapes[sh_i]
            if val is None:
                set_text_preserve(lbl_sh, "—")
                lbl_sh.top = int(Inches(dash_y_in))
                if dots[idx] is not None:
                    to_remove.append(slide.shapes[dots[idx]]._element)
                if lines[idx] is not None:
                    to_remove.append(slide.shapes[lines[idx]]._element)
                # Also remove outgoing line to next month if this month is missing
                if idx + 1 < len(lines) and lines[idx + 1] is not None:
                    to_remove.append(slide.shapes[lines[idx + 1]]._element)
            else:
                set_text_preserve(lbl_sh, fmt_int(val))

    _apply_series(comp["months_curr"], curr_lbls, curr_dots, curr_lines, 3.12)
    _apply_series(comp["months_back"], back_lbls, back_dots, back_lines, 5.31)

    for el in set(to_remove):
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


def _update_slide_18(slide, data: Dict[str, Any]) -> None:
    sla = data["sla"]
    rows = sla["rows"]
    n_rows = len(rows) if rows else 30

    set_text_preserve(slide.shapes[2], f"SLA ประจำเดือน {data['month_full']}")
    set_text_preserve(
        slide.shapes[7],
        f"สรุป SLA ชี้แจง/ตอบ Audit ภายใน 24 ชั่วโมง  •  1–{n_rows} {data['month_full']}",
    )
    set_text_preserve(slide.shapes[10], fmt_int(sla["pass"]))
    set_text_preserve(slide.shapes[13], fmt_int(sla["fail"]))
    fine_val = sla["fine"]
    set_text_preserve(slide.shapes[16], f"{fine_val:,.0f} บาท" if fine_val and fine_val > 0 else "—")

    # Find all 30 date cells + corresponding 'เกิน 24 ชม.' cells by coordinates
    date_cells = []
    fail_cells = []
    for sh in slide.shapes:
        if not sh.has_text_frame or not sh.text.strip():
            continue
        x_in = sh.left / 914400.0
        y_in = sh.top / 914400.0
        if y_in >= 3.30:
            if abs(x_in - 0.62) < 0.15 or abs(x_in - 6.95) < 0.15:
                date_cells.append((0 if x_in < 5.0 else 1, y_in, sh))
            elif abs(x_in - 4.84) < 0.15 or abs(x_in - 11.17) < 0.15:
                fail_cells.append((0 if x_in < 8.0 else 1, y_in, sh))

    date_cells.sort(key=lambda t: (t[0], t[1]))
    fail_cells.sort(key=lambda t: (t[0], t[1]))

    for idx in range(min(30, len(date_cells))):
        _, _, d_sh = date_cells[idx]
        if idx < len(rows):
            r = rows[idx]
            set_text_preserve(d_sh, f"{r['day']} {data['month_full']}")
            if idx < len(fail_cells):
                _, _, f_sh = fail_cells[idx]
                if r.get("pass", True):
                    set_text_preserve(f_sh, "—")
                else:
                    fine_txt = f"เกิน 24 ชม. ({r['fine']:,.0f}฿)" if r["fine"] > 0 else "เกิน 24 ชม."
                    set_text_preserve(f_sh, fine_txt)
        else:
            set_text_preserve(d_sh, "—")
            if idx < len(fail_cells):
                set_text_preserve(fail_cells[idx][2], "—")


def _update_slide_20(slide, data: Dict[str, Any]) -> None:
    team = data["team"]
    set_text_preserve(slide.shapes[2], f"Performance Team {data['month_full']}")
    set_text_preserve(slide.shapes[6], f"สรุปจำนวนรายการประจำเดือน {data['month_full']}")

    # Top KPI cards (up to 2 staff)
    card_slots = [(8, 12, 15), (17, 21, 24)]
    for idx, (sh_name, sh_tot, sh_avg) in enumerate(card_slots):
        if idx < len(team):
            m = team[idx]
            set_text_preserve(slide.shapes[sh_name], m["name"])
            set_text_preserve(slide.shapes[sh_tot], fmt_int(m["total"]))
            set_text_preserve(slide.shapes[sh_avg], fmt_int(m["avg_day"]))
        else:
            set_text_preserve(slide.shapes[sh_name], "—")
            set_text_preserve(slide.shapes[sh_tot], "0")
            set_text_preserve(slide.shapes[sh_avg], "0")

    # Table rows (2 rows x 10 cols: row0 indices [29,35,41,47,53,59,65,71,77,83,89] -> 11 cols!)
    row0_idx = [29, 35, 41, 47, 53, 59, 65, 71, 77, 83, 89]
    row1_idx = [31, 37, 43, 49, 55, 61, 67, 73, 79, 85, 91]
    for r_i, col_indices in enumerate((row0_idx, row1_idx)):
        if r_i < len(team):
            m = team[r_i]
            vals = [
                m["name"],
                fmt_int(m["class_err"]),
                fmt_int(m["hq"]),
                fmt_int(m["exempt"]),
                fmt_int(m["txn_manual"]),
                fmt_int(m["disp_price"]),
                fmt_int(m["disp_exempt"]),
                fmt_int(m["disp_fine"]),
                fmt_int(m["total"]),
                fmt_int(m["work_days"]),
                fmt_int(m["avg_day"]),
            ]
        else:
            vals = ["—"] * 11
        for sh_i, txt in zip(col_indices, vals):
            set_text_preserve(slide.shapes[sh_i], txt)


# ---------------------------------------------------------------------------
# Public Entrypoint
# ---------------------------------------------------------------------------
def generate_pptx_bytes(
    template_source: Union[str, Path, bytes, io.BytesIO],
    report_data: Dict[str, Any],
) -> bytes:
    """Load master template PPTX, inject all live data & SVGs, and return .pptx bytes."""
    if isinstance(template_source, (bytes, bytearray)):
        prs = Presentation(io.BytesIO(template_source))
    elif isinstance(template_source, io.BytesIO):
        template_source.seek(0)
        prs = Presentation(template_source)
    else:
        prs = Presentation(str(template_source))

    _update_slide_01(prs.slides[0], report_data)
    _update_slide_04(prs.slides[3], report_data)
    _update_slide_06(prs.slides[5], report_data)
    _update_slide_08(prs.slides[7], report_data)
    _update_slide_10(prs.slides[9], report_data)
    _update_slide_12(prs.slides[11], report_data)
    _update_slide_14(prs.slides[13], report_data)
    _update_slide_16(prs.slides[15], report_data)
    _update_slide_18(prs.slides[17], report_data)
    _update_slide_20(prs.slides[19], report_data)

    out = io.BytesIO()
    prs.save(out)
    return out.getvalue()
