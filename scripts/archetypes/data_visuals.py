# -*- coding: utf-8 -*-
"""Data KPI, publication chart & clean 3-line table archetypes (6 layouts) for PPT — No AI v2.0.

Anti-Box First Principles:
- `kpi_dashboard`: zero number card boxes! 2-4 giant 62-84pt bare numerals (Bahnschrift KPI font) on open canvas.
- `fan_overview`: legacy-compatible 4-card !!fan1..4 Morph opener + restored giant translucent ghost_word watermark.
- `fan_chart_relay`: delegates curve chart to chart_renderer.py + !!fan1..4 relay + borderless left-bar takeaway.
- `bar_ranking_chart`: left horizontal ranking bars (chart_renderer or crisp native editable bars!) + right open hero stat.
- `donut_breakdown`: left ultra-thin donut (chart_renderer or supersampled PIL fallback) + native center KPI + open legend.
- `data_table_clean`: native publication-grade 3-line table via ctx.add_native_three_line_table().
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Pt

from slide_primitives import (
    PIL_OK,
    SafeBox,
    SlideContext,
    _set_run_fonts_and_spacing,
    hex_to_tuple,
    px,
    rgb,
    tuple_to_hex,
)

if PIL_OK:
  from PIL import Image, ImageDraw


# ======================================================================
# Shared internal helpers
# ======================================================================

_EASTERN_FAMILIES = {"eastern-epigraphy", "eastern-civic"}


def _mix_hex(hex_a: str, hex_b: str, ratio_b: float) -> str:
  ra, ga, ba = hex_to_tuple(hex_a)
  rb, gb, bb = hex_to_tuple(hex_b)
  t = max(0.0, min(1.0, float(ratio_b)))
  return tuple_to_hex((
      round(ra + (rb - ra) * t),
      round(ga + (gb - ga) * t),
      round(ba + (bb - ba) * t),
  ))


def _render_chrome(ctx: SlideContext, draw_bg: bool = True) -> SafeBox:
  try:
    import chrome_styles  # type: ignore
    try:
      sb = chrome_styles.render_chrome(ctx, draw_bg=draw_bg)
    except TypeError:
      sb = chrome_styles.render_chrome(ctx)
    if sb is not None:
      ctx.safe_box = sb
      return sb
  except Exception:
    pass
  if draw_bg:
    ctx.add_rect(0, 0, 1920, 1080, fill=ctx.c.bg, anim_role="bg")
  return ctx.safe_box


def _render_art_or_title(
    ctx: SlideContext,
    text: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    pt: float = 36.0,
    anim_role: str = "header",
) -> None:
  txt = str(text or "").strip()
  if not txt:
    return
  fam = str(ctx.sdata.get("style_family") or ctx.template.get("family") or "").strip().lower()
  if not ctx.editable_titles and fam in _EASTERN_FAMILIES:
    try:
      import visual_assets  # type: ignore
      png = visual_assets.render_art_title_png(
          txt,
          ctx.asset_dir / f"art_{ctx.slide_num:02d}.png",
          ctx.c.ink_hx,
          ctx.c.sec_hx,
          ctx.typography.get("cjk_display", "STXingkai"),
      )
      if png and Path(png).exists() and PIL_OK:
        with Image.open(png) as im:
          aspect = im.width / max(1, im.height)
        tw = min(w, h * aspect)
        th = tw / max(0.1, aspect)
        pic = ctx.slide.shapes.add_picture(str(png), px(x), px(y), px(tw), px(th))
        ctx.anim.record(pic, anim_role, group=0, effect_hint="fade")
        return
    except Exception:
      pass
  ctx.add_art_heading(
      x, y, w, h, txt,
      pt=(pt + 6.0 if ctx.is_rich() and pt < 42 else pt),
      col_hex=ctx.c.ink_hx, role="title",
      style_variant=("hero" if pt >= 46 else "section"),
      ls=1.14, min_pt=22.0, anim_role=anim_role,
  )


def _draw_header(ctx: SlideContext, sb: SafeBox, eyebrow: str, title: str, subtitle: str = "") -> float:
  y = sb.y + 2.0
  if str(eyebrow or "").strip():
    ctx.add_stamp_tag(sb.x, y, sb.w * 0.85, 48, eyebrow, color=ctx.c.acc_hx, rot=-1.0, pt=12.0 if ctx.is_rich() else 11.5, anim_role="header")
    y += 48.0 if ctx.is_rich() else 40.0
  if str(title or "").strip():
    th = 76.0 if ctx.is_rich() else 64.0
    _render_art_or_title(ctx, title, sb.x, y, sb.w * 0.96, th, pt=40.0 if ctx.is_rich() else 32.0, anim_role="header")
    y += th + 4.0
  if str(subtitle or "").strip():
    ctx.add_tb(sb.x, y, sb.w * 0.92, 42, subtitle, pt=16.5 if ctx.is_rich() else 14.8, col=ctx.c.muted, role="body", ls=1.30, min_pt=12.0, anim_role="header")
    y += 46.0
  return y + (6.0 if ctx.is_rich() else 12.0)


def _add_kpi_value_unit(
    ctx: SlideContext,
    x: float,
    y: float,
    w: float,
    h: float,
    value: str,
    unit: str,
    *,
    pt_num: float = 80.0,
    pt_unit: float = 24.0,
    col: Any = None,
    unit_col: Any = None,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anim_role: str | None = None,
    anim_group: int = 0,
) -> Any:
  """Baseline-aligned dual-run KPI textbox: huge Bahnschrift numeral + smaller unit suffix."""
  tb = ctx.slide.shapes.add_textbox(px(x), px(y), px(w), px(h))
  tf = tb.text_frame
  tf.word_wrap = False
  tf.vertical_anchor = MSO_ANCHOR.BOTTOM
  tf.margin_left = px(2)
  tf.margin_right = px(2)
  tf.margin_top = px(0)
  tf.margin_bottom = px(2)

  # Gentle scale-down if numeral string is unusually wide or tall for its box
  v_str = str(value or "").strip()
  u_str = str(unit or "").strip()
  eff_units = sum(1.05 if ord(ch) > 127 else 0.56 for ch in v_str) + sum(0.45 if ord(ch) > 127 else 0.25 for ch in u_str)
  max_w_pt = (w - 16.0) / max(1.0, eff_units * 2.0)
  max_h_pt = (h - 6.0) / 3.02
  use_pt = min(float(pt_num), max(34.0, round(min(max_w_pt, max_h_pt), 1)))
  use_unit_pt = min(float(pt_unit), max(15.0, round(use_pt * 0.34, 1)))
  # Expand box height cleanly if giant numeral still slightly exceeds h
  needed_h = use_pt * 3.08 + 6.0
  if needed_h > h:
    tb.height = px(needed_h)

  cjk_f, lat_f = ctx.font_pair("kpi")
  cjk_u, lat_u = ctx.font_pair("body")
  p = tf.paragraphs[0]
  p.alignment = align
  p.line_spacing = 1.0

  r_val = p.add_run()
  r_val.text = v_str
  r_val.font.size = Pt(use_pt)
  r_val.font.bold = True
  r_val.font.color.rgb = col if col is not None else ctx.c.ink
  _set_run_fonts_and_spacing(r_val, cjk_f, lat_f, spc=-30)
  if ctx.use_wordart(is_hero_level=True):
    from slide_primitives import _apply_run_text_effects
    top_hx = tuple_to_hex((r_val.font.color.rgb[0], r_val.font.color.rgb[1], r_val.font.color.rgb[2])) if col is not None else ctx.c.ink_hx
    pals = ctx.pop_palette()
    bot_hx = ctx.mix_hex(top_hx, pals[2] if ctx.c.is_dark or ctx.c.is_hero else ctx.c.ink_hx, 0.36)
    _apply_run_text_effects(r_val, grad_top_hex=top_hx, grad_bot_hex=bot_hx, outline_hex=top_hx, outline_pt=0.45, shadow_alpha=52000, shadow_blur_pt=8.0, shadow_dist_pt=2.8)

  if u_str:
    r_u = p.add_run()
    r_u.text = f" {u_str}"
    r_u.font.size = Pt(use_unit_pt)
    r_u.font.bold = False
    r_u.font.color.rgb = unit_col if unit_col is not None else ctx.c.muted
    _set_run_fonts_and_spacing(r_u, cjk_u, lat_u, spc=0)

  ctx.anim.record(tb, anim_role, group=anim_group, effect_hint="fade")
  return tb


def _segment_palette(ctx: SlideContext, count: int) -> list[str]:
  """Build tasteful, non-rainbow segment palette derived from template tokens."""
  c = ctx.c
  base = [
      c.acc_hx,
      c.sec_hx if c.sec_hx.upper() != c.acc_hx.upper() else _mix_hex(c.acc_hx, c.ink_hx, 0.35),
      _mix_hex(c.bg_hx, c.ink_hx, 0.58),
      _mix_hex(c.bg_hx, c.ink_hx, 0.38),
      _mix_hex(c.bg_hx, c.ink_hx, 0.22),
  ]
  if count <= len(base):
    return base[:count]
  while len(base) < count:
    base.append(_mix_hex(c.bg_hx, c.acc_hx, 0.32))
  return base[:count]


def _call_chart_renderer(func_name: str, chart_data: dict[str, Any], out_path: Path, ctx: SlideContext) -> str:
  """Call chart_renderer.* using its exact v2 signature (colors, typography, optional dark)."""
  try:
    import chart_renderer  # type: ignore
    fn = getattr(chart_renderer, func_name, None)
    if fn is None:
      return ""
    if func_name == "render_dual_curve_chart":
      res = fn(chart_data, out_path, ctx.c, typography=ctx.typography, dark=ctx.c.is_dark)
    else:
      res = fn(chart_data, out_path, ctx.c, typography=ctx.typography)
    return str(res or "")
  except Exception:
    return ""


def _render_donut_fallback_png(segments: list[dict[str, Any]], palette: list[str], out_path: Path, bg_hex: str) -> str:
  """Crisp 2x supersampled thin donut ring PNG fallback with 2-degree breathing gaps."""
  if not PIL_OK or not segments:
    return ""
  sz = 1200
  pad = 80
  img = Image.new("RGBA", (sz, sz), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)
  vals = [max(0.0, float(s.get("value", 0) or 0)) for s in segments]
  total = sum(vals)
  if total <= 0:
    return ""
  gap_deg = 2.4 if len(segments) > 1 else 0.0
  cur_deg = -90.0
  outer = (pad, pad, sz - pad, sz - pad)
  for idx, v in enumerate(vals):
    sweep = 360.0 * (v / total)
    if sweep <= gap_deg + 0.3:
      continue
    col_rgb = hex_to_tuple(palette[idx % len(palette)])
    draw.pieslice(outer, start=cur_deg + gap_deg * 0.5, end=cur_deg + sweep - gap_deg * 0.5, fill=col_rgb + (255,))
    cur_deg += sweep
  # Cut crisp inner hole (thin ring ratio ~0.73)
  inner_r = int((sz - 2 * pad) * 0.5 * 0.72)
  cx = cy = sz // 2
  draw.ellipse((cx - inner_r, cy - inner_r, cx + inner_r, cy + inner_r), fill=(0, 0, 0, 0))
  out = img.resize((600, 600), Image.Resampling.LANCZOS)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out.save(out_path, "PNG")
  return str(out_path)


# ======================================================================
# 1. kpi_dashboard — Zero card boxes! Giant bare Bahnschrift numerals
# ======================================================================

def render_kpi_dashboard(ctx: SlideContext) -> None:
  """Frameless giant KPI showcase directly on open canvas + left-bar insight callout."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  kpis = list(ct.get("kpis", []))[:4]
  n = len(kpis)
  if n > 0:
    has_insight = bool(str(ct.get("insight_title", "")).strip() or str(ct.get("insight_body", "")).strip())
    band_top = y0 + (48.0 if has_insight else 84.0)
    band_bot = sb.bottom - (232.0 if has_insight else 72.0)
    gutter = 56.0 if n <= 3 else 36.0
    col_w = (sb.w - gutter * (n - 1)) / n

    pals = ctx.pop_palette()
    pt_num = 96.0 if (ctx.is_rich() and n <= 2) else (88.0 if (ctx.is_rich() and n == 3) else (76.0 if ctx.is_rich() else (86.0 if n <= 2 else (76.0 if n == 3 else 62.0))))
    stagger_y = [0.0, 30.0, -10.0, 22.0] if ctx.is_rich() else [0.0, 0.0, 0.0, 0.0]

    for i, kpi in enumerate(kpis):
      kx = sb.x + i * (col_w + gutter)
      k_top = band_top + stagger_y[i % len(stagger_y)]
      kcol_hx = c.ink_hx if c.is_hero else pals[i % len(pals)]

      if ctx.is_rich():
        ctx.add_organic_wash(kx - 14, k_top + 10, min(col_w * 0.72, 230), min(col_w * 0.72, 230), kcol_hx, alpha=14, anim_role="bg")
        ctx.add_highlight_strip(kx, k_top, col_w * 0.72, 9.0, color=kcol_hx, alpha=58, rot=(-1.6 if i % 2 == 0 else 1.4), anim_role=f"item_{i}", anim_group=i)
      else:
        if i > 0:
          ctx.add_line(kx - gutter * 0.5, band_top + 18, 0.75, min(280.0, band_bot - band_top - 24), color=c.line, alpha=58, anim_role="header")
        ctx.add_line(kx, band_top, col_w, (2.5 if i == 0 else 1.0), color=(c.acc if i == 0 else c.line), anim_role=f"item_{i}", anim_group=i)

      delta = str(kpi.get("delta") or "").strip()
      if delta:
        ctx.add_stamp_tag(kx, k_top + 18, col_w, 34, delta, color=kcol_hx, rot=(-2.2 if i % 2 == 0 else 1.8), pt=13.5 if ctx.is_rich() else 12.5, anim_role=f"item_{i}", anim_group=i)

      _add_kpi_value_unit(
          ctx, kx, k_top + 56, col_w, 152 if ctx.is_rich() else 134,
          str(kpi.get("value", "")),
          str(kpi.get("unit", "")),
          pt_num=pt_num, pt_unit=28.0 if n <= 3 else 22.0,
          col=rgb(kcol_hx),
          unit_col=c.muted,
          anim_role=f"item_{i}", anim_group=i,
      )

      lbl_y = k_top + (220 if ctx.is_rich() else 204)
      ctx.add_art_heading(kx, lbl_y, col_w, 48, kpi.get("label", ""), pt=21.0 if (ctx.is_rich() and n <= 3) else (18.5 if ctx.is_rich() else 15.5), col_hex=c.ink_hx, accent_hex=kcol_hx, style_variant="accent", ls=1.24, min_pt=13.5, anim_role=f"item_{i}", anim_group=i)
      if kpi.get("desc"):
        ctx.add_tb(kx, lbl_y + 52, col_w, max(68.0, band_bot - lbl_y - 44), kpi["desc"], pt=15.5 if ctx.is_rich() else 13.5, col=c.muted, role="body", ls=1.48, min_pt=11.5, anim_role=f"item_{i}", anim_group=i)

  # Borderless bottom insight strip
  ins_t = str(ct.get("insight_title") or "").strip()
  ins_b = str(ct.get("insight_body") or "").strip()
  if ins_t or ins_b:
    iy = sb.bottom - 178.0
    ctx.add_line(sb.x, iy, sb.w, 0.75, color=c.line, alpha=68, anim_role="callout")
    ctx.add_rect(sb.x, iy + 32, 4.5, 92, fill=c.acc, anim_role="callout")
    if ins_t and ins_b:
      ctx.add_tb(sb.x + 28, iy + 26, sb.w - 28, 34, ins_t, pt=15.0, col=(c.ink if c.is_hero else c.acc), role="title", bold=True, anim_role="callout")
      ctx.add_tb(sb.x + 28, iy + 62, sb.w - 28, 80, ins_b, pt=15.5, col=c.ink, role="body", ls=1.52, min_pt=12.0, anim_role="callout")
    else:
      ctx.add_tb(sb.x + 28, iy + 30, sb.w - 28, 96, ins_t or ins_b, pt=16.5, col=c.ink, role="body", ls=1.52, valign=MSO_ANCHOR.MIDDLE, anim_role="callout")


# ======================================================================
# 2. fan_overview — Legacy 4-card fan + restored ghost_word watermark
# ======================================================================

def render_fan_overview(ctx: SlideContext) -> None:
  """4-card fanned Morph opener with restored giant translucent ghost_word watermark."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  # Restored giant translucent background watermark word!
  ghost = str(ct.get("ghost_word") or "").strip()
  if ghost:
    ghost_col = _mix_hex(c.bg_hx, c.ink_hx, 0.08 if c.is_dark else 0.07)
    ctx.add_tb(
        sb.x + sb.w * 0.22, sb.y + 14, sb.w * 0.80, 420,
        ghost,
        pt=228.0, col=ghost_col, role="serif", bold=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.TOP,
        autofit=True, min_pt=96.0,
        name="!!ghost_word_wm", anim_role="bg",
    )

  if ct.get("eyebrow"):
    ctx.add_tb(sb.x, sb.y + 16, sb.w * 0.8, 30, ct["eyebrow"], pt=12.0, col=c.acc, role="eyebrow", bold=True, anim_role="header")
  if ct.get("art_title"):
    _render_art_or_title(ctx, ct["art_title"], sb.x, sb.y + 54, sb.w * 0.86, 102, pt=42.0, anim_role="header")
  if ct.get("lead"):
    ctx.add_tb(sb.x, sb.y + 166, sb.w * 0.72, 114, ct["lead"], pt=15.5, col=c.muted, role="body", ls=1.56, min_pt=12.0, anim_role="header")

  # 4 Morph-linked fan cards (never entrance-animated!)
  fans = list(ct.get("fans", []))[:4]
  card_w = min(408.0, sb.w * 0.235)
  card_h = min(352.0, sb.h * 0.39)
  cx_mid = sb.cx
  base_y = sb.bottom - card_h - 46.0
  offsets = [(-1.26, 36.0, -18.0), (-0.42, -8.0, -6.0), (0.42, -8.0, 6.0), (1.26, 36.0, 18.0)]
  step_x = card_w * 0.72

  for fi, fan in enumerate(fans):
    ox, oy, rot = offsets[fi]
    fx = cx_mid - card_w * 0.5 + ox * step_x
    fy = base_y + oy
    ctx.add_pic_or_placeholder(
        fan.get("image_path"), fx, fy, card_w, card_h,
        label=fan.get("label", ""), rot=rot,
        name=f"!!fan{fi + 1}", anim_role="morph_anchor",
    )


# ======================================================================
# 3. fan_chart_relay — Dual curve chart + !!fan1..4 relay + open takeaway
# ======================================================================

def render_fan_chart_relay(ctx: SlideContext) -> None:
  """Trend comparison chart paired with Morph-linked !!fan1..4 cards & borderless takeaway."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  chart_w = sb.w * 0.56
  chart_h = min(468.0, sb.h * 0.51)
  chart_out = ctx.asset_dir / f"chart_{ctx.slide_num:02d}.png"
  chart_png = _call_chart_renderer("render_dual_curve_chart", ct.get("chart", {}), chart_out, ctx)
  if not chart_png:
    # Graceful fallback: reuse legacy render_engine chart helper if available
    try:
      import render_engine  # type: ignore
      chart_png = render_engine.render_dual_curve_chart(ct.get("chart", {}), chart_out, ctx.template, c.is_dark)
    except Exception:
      chart_png = ""

  ctx.add_pic_or_placeholder(chart_png, sb.x, y0 + 10, chart_w, chart_h, label="趋势对比图表", is_chart=True, anim_role="visual")

  # Inactive tucked fans bottom-left
  active_i = int(ct.get("active_fan_index", 0))
  fans = list(ct.get("fans", []))[:4]
  tuck_y = sb.bottom - 168.0
  tucks = [(sb.x + 8, tuck_y, 200.0, 146.0, -15.0), (sb.x + 174, tuck_y + 10, 200.0, 146.0, -5.0), (sb.x + 340, tuck_y + 18, 200.0, 146.0, 6.0)]
  ti = 0
  for fi, fan in enumerate(fans):
    if fi != active_i and ti < len(tucks):
      tx, ty, tw, th, tr = tucks[ti]
      ctx.add_pic_or_placeholder(fan.get("image_path"), tx, ty, tw, th, label=fan.get("label", ""), rot=tr, name=f"!!fan{fi + 1}", anim_role="morph_anchor")
      ti += 1

  # Active expanded fan right-upper
  rx = sb.x + chart_w + 48.0
  rw = sb.right - rx
  if 0 <= active_i < len(fans):
    fh = min(480.0, chart_h + 12.0)
    ctx.add_pic_or_placeholder(fans[active_i].get("image_path"), rx + (rw - min(rw, 590.0)) * 0.5, y0, min(rw, 590.0), fh, label=fans[active_i].get("label", ""), rot=0.0, name=f"!!fan{active_i + 1}", anim_role="morph_anchor")

  # Borderless left-bar takeaway (no box!)
  tk = str(ct.get("takeaway") or "").strip()
  if tk:
    tky = sb.bottom - 176.0
    ctx.add_rect(rx, tky + 12, 4.5, 132, fill=c.acc, anim_role="callout")
    ctx.add_tb(rx + 28, tky, rw - 28, 156, tk, pt=14.2, col=c.muted, role="body", ls=1.58, valign=MSO_ANCHOR.MIDDLE, min_pt=11.5, anim_role="callout")


# ======================================================================
# 4. bar_ranking_chart — Horizontal ranking bars + open hero stat & insights
# ======================================================================

def _render_native_bar_ranking(ctx: SlideContext, chart: dict[str, Any], x: float, y: float, w: float, h: float) -> None:
  """Ultra-clean native editable horizontal bar ranking fallback when chart_renderer PNG is absent."""
  c = ctx.c
  items = list(chart.get("items", []))[:8]
  if not items:
    return
  unit = str(chart.get("unit") or "").strip()
  vals = [float(it.get("value", 0) or 0) for it in items]
  max_v = max(max(vals), 1e-6)
  hi_idx = next((i for i, it in enumerate(items) if it.get("highlight")), vals.index(max(vals)))

  label_w = min(280.0, w * 0.30)
  val_w = 132.0
  bar_x = x + label_w + 18.0
  bar_max_w = max(120.0, w - label_w - val_w - 30.0)
  row_h = h / len(items)
  bar_h = min(38.0, row_h * 0.50)

  if unit:
    ctx.add_tb(bar_x, y - 28, bar_max_w, 24, f"单位：{unit}", pt=10.5, col=c.muted, role="label", anim_role="visual")

  for i, it in enumerate(items):
    ry = y + i * row_h
    by = ry + (row_h - bar_h) * 0.5
    is_hi = (i == hi_idx) or bool(it.get("highlight"))
    v = vals[i]
    bw = max(6.0, bar_max_w * (max(0.0, v) / max_v))

    ctx.add_tb(x, ry, label_w, row_h, str(it.get("label", "")), pt=14.0 if len(items) <= 6 else 12.5, col=(c.ink if is_hi else c.muted), role="body", bold=is_hi, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, anim_role=f"item_{min(i, 5)}", anim_group=min(i, 5))
    # Faint track rail + crisp data bar
    ctx.add_rect(bar_x, by, bar_max_w, bar_h, fill=c.surf_alt, rounded=True, corner_radius=0.14, anim_role="visual")
    ctx.add_rect(bar_x, by, bw, bar_h, fill=(c.acc if is_hi else _mix_hex(c.bg_hx, c.ink_hx, 0.36)), rounded=True, corner_radius=0.14, anim_role=f"item_{min(i, 5)}", anim_group=min(i, 5))
    v_fmt = f"{v:g}" if v == int(v) else f"{v:.1f}"
    ctx.add_tb(bar_x + bw + 12, ry, val_w, row_h, f"{v_fmt}{(' ' + unit) if unit and len(unit) <= 3 else ''}", pt=14.5, col=(c.acc if is_hi else c.ink), role="kpi", bold=is_hi, valign=MSO_ANCHOR.MIDDLE, anim_role=f"item_{min(i, 5)}", anim_group=min(i, 5))


def render_bar_ranking_chart(ctx: SlideContext) -> None:
  """Left horizontal ranking comparison chart + right open hero stat & takeaways."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  chart = ct.get("chart") if isinstance(ct.get("chart"), dict) else {}
  left_w = sb.w * 0.61
  gap = sb.w * 0.04
  right_x = sb.x + left_w + gap
  right_w = sb.right - right_x
  ch = max(360.0, sb.bottom - y0 - 24.0)

  # Try chart_renderer PNG first, gracefully fall back to native editable PPTX bars
  chart_png = _call_chart_renderer("render_bar_ranking_chart", chart, ctx.asset_dir / f"bar_{ctx.slide_num:02d}.png", ctx)
  if chart_png and Path(chart_png).exists():
    ctx.add_pic_or_placeholder(chart_png, sb.x, y0 + 10, left_w, ch - 10, label="横向排行对比图", is_chart=True, anim_role="visual")
  else:
    _render_native_bar_ranking(ctx, chart, sb.x, y0 + 26, left_w, ch - 36)

  # Thin divider + open right analytics column (zero boxes!)
  ctx.add_line(right_x - gap * 0.5, y0 + 22, 0.75, ch - 44, color=c.line, alpha=68, anim_role="header")

  ry = y0 + 22.0
  hero = ct.get("hero_stat") if isinstance(ct.get("hero_stat"), dict) else None
  if hero and str(hero.get("value", "")).strip():
    ctx.add_art_heading(right_x, ry, right_w, 118 if ctx.is_rich() else 96, str(hero["value"]), pt=82.0 if ctx.is_rich() else 66.0, col_hex=(c.ink_hx if c.is_hero else c.acc_hx), style_variant="kpi_hero", ls=1.0, min_pt=40.0, anim_role="callout")
    ry += 120.0 if ctx.is_rich() else 100.0
    if hero.get("label"):
      ctx.add_tb(right_x, ry, right_w, 54, str(hero["label"]), pt=14.0, col=c.muted, role="body", ls=1.40, min_pt=11.0, anim_role="callout")
      ry += 66.0
    ctx.add_line(right_x, ry, right_w, 1.0, color=c.line, alpha=78, anim_role="callout")
    ry += 28.0

  takeaways = list(ct.get("takeaways", []))[:3]
  if not takeaways:
    return
  rem_h = max(140.0, sb.bottom - 26.0 - ry)
  step_h = rem_h / len(takeaways)
  for ti, tk in enumerate(takeaways):
    ty = ry + ti * step_h
    if ti > 0:
      ctx.add_line(right_x, ty, right_w, 0.65, color=c.line, alpha=60, anim_role=f"item_{ti}", anim_group=ti)
    ctx.add_tb(right_x, ty + 16, right_w, 34, tk.get("title", ""), pt=16.5, col=c.ink, role="title", bold=True, ls=1.26, min_pt=12.5, anim_role=f"item_{ti}", anim_group=ti)
    ctx.add_tb(right_x, ty + 54, right_w, max(44.0, step_h - 66), tk.get("body", ""), pt=13.5, col=c.muted, role="body", ls=1.50, min_pt=11.0, anim_role=f"item_{ti}", anim_group=ti)


# ======================================================================
# 5. donut_breakdown — Thin donut ring + native center KPI + open legend
# ======================================================================

def render_donut_breakdown(ctx: SlideContext) -> None:
  """Ultra-thin donut breakdown chart with editable center figure & borderless color-dot legend."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  segments = list(ct.get("segments", []))[:5]
  palette = _segment_palette(ctx, max(1, len(segments)))
  ch = max(380.0, sb.bottom - y0 - 24.0)
  left_w = sb.w * 0.46
  ring_sz = min(560.0, left_w * 0.90, ch * 0.92)
  rx_ring = sb.x + (left_w - ring_sz) * 0.5
  ry_ring = y0 + (ch - ring_sz) * 0.5

  donut_payload = {
      "segments": [
          {"name": s.get("name", ""), "value": float(s.get("value", 0) or 0), "color": palette[i]}
          for i, s in enumerate(segments)
      ],
      "colors": palette,
  }
  out_png = ctx.asset_dir / f"donut_{ctx.slide_num:02d}.png"
  chart_png = _call_chart_renderer("render_donut_chart", donut_payload, out_png, ctx)
  if not chart_png:
    chart_png = _render_donut_fallback_png(segments, palette, out_png, c.bg_hx)

  if chart_png and Path(chart_png).exists():
    ctx.add_pic_or_placeholder(chart_png, rx_ring, ry_ring, ring_sz, ring_sz, label="占比构成环图", is_chart=True, anim_role="visual")

  # Native editable center total figure & label overlaid inside the hole
  cx_hole = rx_ring + ring_sz * 0.5
  cy_hole = ry_ring + ring_sz * 0.5
  hole_w = ring_sz * 0.54
  if ct.get("center_value"):
    ctx.add_art_heading(cx_hole - hole_w * 0.5, cy_hole - 68, hole_w, 98, str(ct["center_value"]), pt=54.0 if ctx.is_rich() else 42.0, col_hex=c.ink_hx, style_variant="kpi_hero", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM, min_pt=26.0, anim_role="visual")
  if ct.get("center_label"):
    ctx.add_tb(cx_hole - hole_w * 0.5, cy_hole + 28, hole_w, 42, str(ct["center_label"]), pt=13.5, col=c.muted, role="body", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP, min_pt=10.5, anim_role="visual")

  # Right open color-dot legend rows (zero boxes!)
  lx = sb.x + left_w + sb.w * 0.04
  lw = sb.right - lx
  if not segments:
    return
  total_v = sum(max(0.0, float(s.get("value", 0) or 0)) for s in segments) or 1.0
  row_h = min(132.0, (ch - 20.0) / len(segments))
  list_top = y0 + (ch - row_h * len(segments)) * 0.5

  for si, seg in enumerate(segments):
    sy = list_top + si * row_h
    dot_hx = palette[si]
    if si > 0:
      ctx.add_line(lx, sy, lw, 0.65, color=c.line, alpha=68, anim_role=f"item_{si}", anim_group=si)
    ctx.add_oval(lx, sy + 26, 14, 14, fill=dot_hx, anim_role=f"item_{si}", anim_group=si)
    ctx.add_tb(lx + 28, sy + 14, lw - 180, 38, seg.get("name", ""), pt=17.5, col=c.ink, role="title", bold=True, valign=MSO_ANCHOR.MIDDLE, min_pt=13.0, anim_role=f"item_{si}", anim_group=si)
    pct_txt = str(seg.get("pct_text") or f"{(max(0.0, float(seg.get('value', 0) or 0)) / total_v) * 100:.1f}%")
    ctx.add_art_heading(lx + lw - 166, sy + 2, 166, 62, pct_txt, pt=34.0 if ctx.is_rich() else 25.0, col_hex=(dot_hx if (ctx.is_rich() or si == 0) else c.ink_hx), style_variant="kpi", align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, min_pt=18.0, anim_role=f"item_{si}", anim_group=si)
    if seg.get("desc"):
      ctx.add_tb(lx + 28, sy + 56, lw - 28, max(38.0, row_h - 68), seg["desc"], pt=13.0, col=c.muted, role="body", ls=1.45, min_pt=10.5, anim_role=f"item_{si}", anim_group=si)


# ======================================================================
# 6. data_table_clean — Native publication-grade 3-line table
# ======================================================================

def render_data_table_clean(ctx: SlideContext) -> None:
  """Native PowerPoint 3-line academic/consulting table (zero vertical lines or ugly blue fill)."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  headers = [str(h) for h in list(ct.get("headers", []))]
  rows = [[str(cell) for cell in list(r)] for r in list(ct.get("rows", []))]
  if not headers:
    return

  takeaway = str(ct.get("takeaway") or "").strip()
  max_tbl_h = sb.bottom - y0 - (142.0 if takeaway else 44.0)
  ideal_h = 84.0 + max(1, len(rows)) * 78.0
  tbl_h = min(max_tbl_h, max(240.0, ideal_h))
  tbl_y = y0 + max(16.0, (max_tbl_h - tbl_h) * 0.25)

  hi_col = ct.get("highlight_col")
  hi_idx = int(hi_col) if isinstance(hi_col, int) or (isinstance(hi_col, str) and hi_col.isdigit()) else None

  ctx.add_native_three_line_table(
      sb.x, tbl_y, sb.w, tbl_h,
      headers, rows,
      highlight_col=hi_idx,
      anim_role="visual",
  )

  if takeaway:
    ty = max(tbl_y + tbl_h + 36.0, sb.bottom - 104.0)
    ty = min(ty, sb.bottom - 94.0)
    ctx.add_rect(sb.x, ty + 8, 4.5, 60, fill=c.acc, anim_role="callout")
    ctx.add_tb(sb.x + 26, ty, sb.w - 26, 76, takeaway, pt=14.5, col=c.muted, role="body", ls=1.50, valign=MSO_ANCHOR.MIDDLE, min_pt=11.5, anim_role="callout")
