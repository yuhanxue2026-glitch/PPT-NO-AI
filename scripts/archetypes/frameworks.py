# -*- coding: utf-8 -*-
"""Timelines, process pipelines, 2x2 matrices, layered stacks & polar flywheels (6 layouts) for PPT — No AI v2.0.

Key Guarantees:
- `scroll_timeline`: family-adaptive (eastern scroll rods ONLY for eastern-epigraphy/civic; sleek minimal horizontal rail otherwise!).
- `timeline_sequence`: 100% preserves `p14_s0_*`..`p14_s5_*` shape naming for PowerPoint COM timeline sequencing + upgraded concentric dial.
- `process_chevron`: anti-box continuous thin rail + numbered circular nodes + bare columns with bottom delivery hairline.
- `quadrant_matrix`: crisp crosshair 2x2 matrix with single highlighted quadrant tint + open right strategic summary.
- `layered_architecture`: 3-5 clean horizontal layer rows + optional full-height right vertical guard pillar.
- `cycle_flywheel`: exact polar-coordinate native vector closed-loop flywheel + tangent clockwise arrows + open leverage insights.
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from slide_primitives import (
    PIL_OK,
    SafeBox,
    SlideContext,
    hex_to_tuple,
    px,
    tuple_to_hex,
)

if PIL_OK:
  from PIL import Image


# ======================================================================
# Shared internal helpers
# ======================================================================

_EASTERN_FAMILIES = {"eastern-epigraphy", "eastern-civic"}


def _is_eastern_family(ctx: SlideContext) -> bool:
  fam = str(ctx.sdata.get("style_family") or ctx.template.get("family") or "").strip().lower()
  return fam in _EASTERN_FAMILIES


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
    anim_role: str | None = "header",
) -> None:
  txt = str(text or "").strip()
  if not txt:
    return
  if not ctx.editable_titles and _is_eastern_family(ctx):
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
      valign=MSO_ANCHOR.MIDDLE, ls=1.14, min_pt=22.0, anim_role=anim_role,
  )


def _draw_header(ctx: SlideContext, sb: SafeBox, eyebrow: str, title: str, subtitle: str = "", *, split_legacy: bool = False) -> float:
  c = ctx.c
  eye = str(eyebrow or "").strip()
  ttl = str(title or "").strip()
  sub = str(subtitle or "").strip()

  if split_legacy and ttl and len(ttl) <= 10 and (eye or sub):
    left_w = min(480.0, sb.w * 0.28)
    _render_art_or_title(ctx, ttl, sb.x, sb.y + 4, left_w, 98, pt=42.0)
    ctx.add_highlight_strip(sb.x + left_w + 18, sb.y + 18, 6.0, 66, color=c.acc_hx, alpha=68, rot=2.0, anim_role="header")
    rx = sb.x + left_w + 46
    rw = sb.right - rx
    if eye:
      ctx.add_stamp_tag(rx, sb.y + 12, rw, 34, eye, color=c.acc_hx, rot=-1.2, pt=12.5 if ctx.is_rich() else 11.5, anim_role="header")
    if sub:
      ctx.add_tb(rx, sb.y + 48, rw, 52, sub, pt=17.5 if ctx.is_rich() else 16.0, col=c.muted, role="body", ls=1.32, min_pt=12.0, anim_role="header")
    return sb.y + 116.0

  y = sb.y + 2.0
  if eye:
    ctx.add_stamp_tag(sb.x, y, sb.w * 0.85, 48, eye, color=c.acc_hx, rot=-1.0, pt=12.0 if ctx.is_rich() else 11.5, anim_role="header")
    y += 48.0 if ctx.is_rich() else 36.0
  if ttl:
    th = 74.0 if ctx.is_rich() else 56.0
    _render_art_or_title(ctx, ttl, sb.x, y, sb.w * 0.96, th, pt=40.0 if ctx.is_rich() else 32.0)
    y += th + 4.0
  if sub:
    ctx.add_tb(sb.x, y, sb.w * 0.92, 40, sub, pt=16.5 if ctx.is_rich() else 14.8, col=c.muted, role="body", ls=1.30, min_pt=11.5, anim_role="header")
    y += 42.0
  return y + (6.0 if ctx.is_rich() else 14.0)


# ======================================================================
# 1. scroll_timeline — Eastern scroll OR modern minimal horizontal rail
# ======================================================================

def render_scroll_timeline(ctx: SlideContext) -> None:
  """3-stage evolution timeline adapting seamlessly between eastern scroll and modern minimal rail."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  title_txt = ct.get("art_title") or ct.get("title") or ""
  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), title_txt, ct.get("subtitle", ""), split_legacy=bool(ct.get("art_title")))

  items = list(ct.get("items", []))[:3]
  if not items:
    return
  n = len(items)

  if _is_eastern_family(ctx):
    # Classical refined eastern scroll frame (only for eastern families!)
    rod_w = 28.0
    scr_x = sb.x + rod_w
    scr_y = y0 + 48.0
    scr_w = sb.w - 2 * rod_w
    scr_h = min(610.0, sb.bottom - scr_y - 44.0)
    ctx.add_rect(scr_x, scr_y, scr_w, scr_h, fill=c.surf, border=c.acc, border_pt=1.8, anim_role="visual")
    ctx.add_rect(scr_x + 12, scr_y + 12, scr_w - 24, scr_h - 24, fill=None, border=c.line, border_pt=0.75, anim_role="visual")
    ctx.add_rect(sb.x, scr_y - 24, rod_w, scr_h + 48, fill=c.ink, rounded=True, corner_radius=0.35, anim_role="visual")
    ctx.add_rect(sb.right - rod_w, scr_y - 24, rod_w, scr_h + 48, fill=c.ink, rounded=True, corner_radius=0.35, anim_role="visual")

    pad_x = 58.0
    col_gap = 56.0
    col_w = (scr_w - 2 * pad_x - col_gap * (n - 1)) / n
    for k, it in enumerate(items):
      cx = scr_x + pad_x + k * (col_w + col_gap)
      if k > 0:
        ctx.add_line(cx - col_gap * 0.5, scr_y + 62, 0.9, scr_h - 124, color=c.line, alpha=80, anim_role=f"item_{k}", anim_group=k)
      ctx.add_tb(cx, scr_y + 52, col_w, 38, it.get("period", ""), pt=14.0, col=c.acc, role="mono", bold=True, anim_role=f"item_{k}", anim_group=k)
      ctx.add_tb(cx, scr_y + 98, col_w, 134, it.get("heading", ""), pt=20.0, col=c.ink, role="title", bold=True, ls=1.34, min_pt=14.0, anim_role=f"item_{k}", anim_group=k)
      ctx.add_line(cx, scr_y + 244, 62.0, 3.0, color=c.sec, anim_role=f"item_{k}", anim_group=k)
      ctx.add_tb(cx, scr_y + 268, col_w, max(140.0, scr_h - 320), it.get("body", ""), pt=14.5, col=c.muted, role="body", ls=1.60, min_pt=11.5, anim_role=f"item_{k}", anim_group=k)
    return

  # Modern / Swiss / Tech / Consulting / Editorial: bold colorful timeline rail + WordArt!
  pals = ctx.pop_palette()
  gutter = 46.0 if ctx.is_rich() else 64.0
  col_w = (sb.w - gutter * (n - 1)) / n
  rail_y = y0 + (120.0 if ctx.is_rich() else 138.0)
  ctx.add_highlight_strip(sb.x, rail_y - 3.0, sb.w, 6.0 if ctx.is_rich() else 1.5, color=pals[0], alpha=42 if ctx.is_rich() else 25, rot=0.0, anim_role="header")

  for k, it in enumerate(items):
    cx = sb.x + k * (col_w + gutter)
    kcol = pals[k % len(pals)]
    # Period above rail (WordArt!)
    ctx.add_art_heading(
        cx, rail_y - 84, col_w, 56, it.get("period", ""),
        pt=22.0 if ctx.is_rich() else 15.0, col_hex=kcol, style_variant="accent",
        valign=MSO_ANCHOR.BOTTOM, rot=(-1.5 if ctx.is_rich() else 0.0),
        anim_role=f"item_{k}", anim_group=k,
    )
    # Milestone circle node sitting directly on the rail
    node_sz = 30.0 if ctx.is_rich() else 20.0
    ctx.add_oval(cx, rail_y - node_sz * 0.5, node_sz, node_sz, fill=kcol, border=None, anim_role=f"item_{k}", anim_group=k)
    if ctx.is_rich():
      ctx.add_organic_wash(cx - 18, rail_y + 20, 180, 180, kcol, alpha=14, anim_role="bg")
    # Heading & fuller body below rail (ZERO boxes!)
    ctx.add_art_heading(cx, rail_y + 38, col_w, 134, it.get("heading", ""), pt=28.0 if ctx.is_rich() else 22.0, col_hex=c.ink_hx, accent_hex=kcol, style_variant="section", ls=1.24, min_pt=16.0, anim_role=f"item_{k}", anim_group=k)
    ctx.add_highlight_strip(cx, rail_y + 182, 74.0, 7.0, color=kcol, alpha=66, rot=-1.2, anim_role=f"item_{k}", anim_group=k)
    ctx.add_tb(cx, rail_y + 206, col_w, max(160.0, sb.bottom - 26.0 - (rail_y + 206)), it.get("body", ""), pt=16.5 if ctx.is_rich() else 14.8, col=c.ink if ctx.is_rich() else c.muted, role="body", ls=1.54, min_pt=12.0, anim_role=f"item_{k}", anim_group=k)


# ======================================================================
# 2. timeline_sequence — Preserves p14_s0_*..p14_s5_* for COM grouping!
# ======================================================================

def render_timeline_sequence(ctx: SlideContext) -> None:
  """Multi-stage interactive deck sequence preserving exact p14_s{i}_XX shape names for COM animation."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  title_txt = ct.get("art_title") or ct.get("title") or ""
  if title_txt:
    _render_art_or_title(ctx, title_txt, sb.x, sb.y + 8, min(420.0, sb.w * 0.28), 88, pt=36.0, anim_role="header")

  pill_txt = str(ct.get("pill_title") or "").strip()
  if pill_txt:
    pill_w = min(640.0, sb.w * 0.36)
    pill_x = sb.x + min(460.0, sb.w * 0.30)
    ctx.add_rect(pill_x, sb.y + 28, pill_w, 48, fill=c.acc, rounded=True, corner_radius=0.45, anim_role="header")
    ctx.add_tb(pill_x, sb.y + 28, pill_w, 48, pill_txt, pt=12.0, col=c.on_acc, role="label", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, anim_role="header")

  stages = list(ct.get("stages", []))[:6]
  if not stages:
    return
  labels = [str(st.get("chip_label", "")) for st in stages]

  panel_x = sb.x
  panel_y = sb.y + 124.0
  panel_w = sb.w * 0.64
  panel_h = max(540.0, sb.bottom - panel_y - 24.0)
  dial_area_x = panel_x + panel_w + sb.w * 0.04
  dial_area_w = sb.right - dial_area_x
  dial_sz = min(460.0, dial_area_w, panel_h * 0.80)
  dial_cx = dial_area_x + dial_area_w * 0.5
  dial_cy = panel_y + panel_h * 0.46

  # CRITICAL: keep anim_role="static" on every p14_s{i}_* shape so animation_engine skips them
  # and PowerPoint COM timeline grouping takes clean ownership without conflict.
  for si, st in enumerate(stages):
    pfx = f"p14_s{si}_"
    seq = [0]

    def nm() -> str:
      seq[0] += 1
      return f"{pfx}{seq[0]:02d}"

    # Left stage narrative — ZERO border box in rich mode!
    if ctx.is_rich():
      ctx.add_rect(panel_x, panel_y, panel_w, panel_h, fill=c.bg, border=None, name=nm(), anim_role="static")
      ctx.add_highlight_strip(panel_x, panel_y + 8, 9.0, panel_h - 16, color=c.acc_hx, alpha=72, rot=0.0, name=nm(), anim_role="static")
    else:
      ctx.add_rect(panel_x, panel_y, panel_w, panel_h, fill=c.surf, border=c.line, border_pt=0.9, name=nm(), anim_role="static")
    pad = 40.0
    iw = panel_w - 2 * pad
    ctx.add_tb(panel_x + pad, panel_y + 22, iw, 48, st.get("badge", ""), pt=15.5, col=c.acc, role="mono", bold=True, valign=MSO_ANCHOR.MIDDLE, name=nm(), anim_role="static")
    ctx.add_line(panel_x + pad, panel_y + 82, iw, 1.0, color=c.line, name=nm(), anim_role="static")

    ctx.add_tb(panel_x + pad, panel_y + 100, iw, 30, st.get("top_label", ""), pt=11.5, col=c.muted, role="eyebrow", bold=True, name=nm(), anim_role="static")
    ctx.add_tb(panel_x + pad, panel_y + 134, iw, 58, st.get("top_title", ""), pt=18.5, col=c.ink, role="title", bold=True, ls=1.26, min_pt=14.0, name=nm(), anim_role="static")
    ctx.add_tb(panel_x + pad, panel_y + 196, iw, 88, st.get("top_desc", ""), pt=14.0, col=c.muted, role="body", ls=1.50, min_pt=11.5, name=nm(), anim_role="static")

    bot_y = panel_y + 306.0
    ctx.add_rect(panel_x + pad, bot_y + 8, 5.0, 174, fill=c.acc, name=nm(), anim_role="static")
    ctx.add_tb(panel_x + pad + 26, bot_y, iw - 26, 30, st.get("bottom_label", ""), pt=11.5, col=c.acc, role="eyebrow", bold=True, name=nm(), anim_role="static")
    ctx.add_tb(panel_x + pad + 26, bot_y + 34, iw - 26, 58, st.get("bottom_title", ""), pt=18.5, col=c.ink, role="title", bold=True, ls=1.26, min_pt=14.0, name=nm(), anim_role="static")
    ctx.add_tb(panel_x + pad + 26, bot_y + 96, iw - 26, 94, st.get("bottom_desc", ""), pt=14.0, col=c.muted, role="body", ls=1.50, min_pt=11.5, name=nm(), anim_role="static")

    # Progress rail + stage selector chips
    prog_y = panel_y + panel_h - 134.0
    ctx.add_rect(panel_x + pad, prog_y, iw, 5, fill=c.line, rounded=True, corner_radius=0.5, name=nm(), anim_role="static")
    prog_w = max(44.0, iw * ((si + 1) / max(1, len(stages))))
    ctx.add_rect(panel_x + pad, prog_y, prog_w, 5, fill=c.acc, rounded=True, corner_radius=0.5, name=nm(), anim_role="static")

    chip_gap = 12.0
    chip_w = (iw - chip_gap * max(0, len(labels) - 1)) / max(1, len(labels))
    for k, yl in enumerate(labels):
      act = (k == si)
      chx = panel_x + pad + k * (chip_w + chip_gap)
      ctx.add_rect(chx, prog_y + 32, chip_w, 48, fill=(c.acc if act else c.bg), border=(None if act else c.line), border_pt=0.75, rounded=True, corner_radius=0.45, name=nm(), anim_role="static")
      ctx.add_tb(chx, prog_y + 32, chip_w, 48, yl, pt=11.0, col=(c.on_acc if act else c.muted), role="mono", bold=act, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name=nm(), anim_role="static")

    # Upgraded right-side precision concentric dial (outer fine ring + inner ring + radial ticks!)
    ctx.add_oval(dial_cx - dial_sz * 0.5, dial_cy - dial_sz * 0.5, dial_sz, dial_sz, fill=c.surf, border=c.line, border_pt=1.2, name=nm(), anim_role="static")
    in_sz = dial_sz * 0.84
    ctx.add_oval(dial_cx - in_sz * 0.5, dial_cy - in_sz * 0.5, in_sz, in_sz, fill=None, border=c.line, border_pt=0.8, name=nm(), anim_role="static")
    # Highlighted clock ticks proportional to active stage progress
    n_ticks = 12
    lit_ticks = max(1, int(round(n_ticks * ((si + 1) / max(1, len(stages))))))
    r_tick = dial_sz * 0.465
    for ti in range(n_ticks):
      ang = math.radians(-90 + ti * (360.0 / n_ticks))
      tx = dial_cx + math.cos(ang) * r_tick - 5.0
      ty = dial_cy + math.sin(ang) * r_tick - 5.0
      is_lit = ti < lit_ticks
      ctx.add_oval(tx, ty, 10.0 if is_lit else 6.0, 10.0 if is_lit else 6.0, fill=(c.acc if is_lit else c.line), name=nm(), anim_role="static")

    ctx.add_tb(dial_cx - 160, dial_cy - 122, 320, 36, "同频坐标", pt=12.5, col=c.muted, role="eyebrow", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name=nm(), anim_role="static")
    ctx.add_art_heading(dial_cx - 180, dial_cy - 80, 360, 134, st.get("dial_big", ""), pt=70.0 if ctx.is_rich() else 60.0, col_hex=c.ink_hx, accent_hex=c.acc_hx, style_variant="kpi_hero", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, min_pt=40.0, name=nm(), anim_role="static")
    ctx.add_tb(dial_cx - 170, dial_cy + 58, 340, 56, st.get("dial_sub", ""), pt=18.0, col=c.acc, role="title", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name=nm(), anim_role="static")


# ======================================================================
# 3. process_chevron — Anti-box horizontal track + numbered circles
# ======================================================================

def render_process_chevron(ctx: SlideContext) -> None:
  """4-5 step open horizontal methodology flow: continuous rail + big numbered dots + bare columns."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""), ct.get("subtitle", ""))

  steps = list(ct.get("steps", []))[:5]
  if not steps:
    return
  n = len(steps)
  gutter = 38.0 if n >= 5 else 52.0
  col_w = (sb.w - gutter * (n - 1)) / n

  node_sz = 62.0 if n <= 4 else 54.0
  rail_y = y0 + 96.0

  # Continuous track connecting first node center to last node center
  track_x0 = sb.x + node_sz * 0.5
  track_x1 = sb.x + (n - 1) * (col_w + gutter) + node_sz * 0.5
  if track_x1 > track_x0:
    ctx.add_line(track_x0, rail_y - 0.75, track_x1 - track_x0, 1.5, color=c.line, alpha=85, anim_role="header")

  pals = ctx.pop_palette()
  for si, st in enumerate(steps):
    cx = sb.x + si * (col_w + gutter)
    scol = pals[si % len(pals)]

    if si < n - 1:
      mid_x = cx + col_w + gutter * 0.5 - 8.0
      ctx.add_shape_kind(
          MSO_SHAPE.ISOSCELES_TRIANGLE, mid_x, rail_y - 9.0, 16.0, 18.0,
          fill=scol, alpha=82, rot=90.0, anim_role=f"item_{si}", anim_group=si,
      )

    if ctx.is_rich():
      ctx.add_organic_wash(cx - 16, rail_y - node_sz * 0.85, node_sz * 1.9, node_sz * 1.9, scol, alpha=20, anim_role="bg")
      num_str = str(st.get("num") or f"{si + 1:02d}")
      ctx.add_art_heading(
          cx - 6, rail_y - 52, node_sz + 62, 92, num_str,
          pt=56.0 if n <= 4 else 48.0, col_hex=scol, style_variant="kpi_hero",
          rot=(-3.0 if si % 2 == 0 else 2.5), valign=MSO_ANCHOR.MIDDLE,
          anim_role=f"item_{si}", anim_group=si,
      )
    else:
      is_first = (si == 0)
      is_last = (si == n - 1)
      fill_c = c.acc if (is_first or is_last) else c.bg
      num_c = c.on_acc if (is_first or is_last) else c.acc
      ctx.add_oval(
          cx, rail_y - node_sz * 0.5, node_sz, node_sz,
          fill=fill_c, border=c.acc, border_pt=2.0,
          anim_role=f"item_{si}", anim_group=si,
      )
      num_str = str(st.get("num") or f"{si + 1:02d}")
      ctx.add_tb(
          cx, rail_y - node_sz * 0.5, node_sz, node_sz, num_str,
          pt=18.0 if n <= 4 else 16.0, col=num_c, role="kpi", bold=True,
          align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, autofit=False,
          anim_role=f"item_{si}", anim_group=si,
      )

    # Open bare step column below rail (ZERO card boxes, WordArt titles!)
    ty = rail_y + node_sz * 0.5 + 38.0
    ctx.add_art_heading(cx, ty, col_w, 66, st.get("title", ""), pt=24.0 if (ctx.is_rich() and n <= 4) else (20.5 if ctx.is_rich() else 17.5), col_hex=c.ink_hx, accent_hex=scol, style_variant="accent", ls=1.22, min_pt=14.0, anim_role=f"item_{si}", anim_group=si)
    ctx.add_highlight_strip(cx, ty + 72, 68.0, 7.0, color=scol, alpha=68, rot=-1.2, anim_role=f"item_{si}", anim_group=si)

    tag = str(st.get("output_tag") or "").strip()
    ft_y = sb.bottom - 88.0
    body_h = max(120.0, (ft_y - 26.0) - (ty + 94.0))
    ctx.add_tb(cx, ty + 94.0, col_w, body_h, st.get("body", ""), pt=15.8 if (ctx.is_rich() and n <= 4) else (14.2 if ctx.is_rich() else 13.0), col=c.ink if ctx.is_rich() else c.muted, role="body", ls=1.52, min_pt=11.0, anim_role=f"item_{si}", anim_group=si)

    if tag:
      ctx.add_highlight_strip(cx, ft_y + 18, col_w * 0.78, 12.0, color=scol, alpha=26, rot=-1.2, anim_role=f"item_{si}", anim_group=si)
      ctx.add_tb(cx, ft_y + 8, col_w, 36, tag, pt=12.5, col=scol, role="mono", bold=True, valign=MSO_ANCHOR.MIDDLE, anim_role=f"item_{si}", anim_group=si)


# ======================================================================
# 4. quadrant_matrix — Clean 2x2 crosshair matrix + open right summary
# ======================================================================

def render_quadrant_matrix(ctx: SlideContext) -> None:
  """Strategic 2x2 matrix with subtle tint ONLY on highlighted quadrant + right open insight."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  mx_x = sb.x + 18.0
  mx_y = y0 + 52.0
  mx_w = sb.w * 0.64 - 24.0
  mx_h = max(420.0, sb.bottom - mx_y - 54.0)
  mid_x = mx_x + mx_w * 0.5
  mid_y = mx_y + mx_h * 0.5
  qw = mx_w * 0.5
  qh = mx_h * 0.5

  # Default mapping: [top-left, top-right (star/core), bottom-left, bottom-right]
  quads = list(ct.get("quadrants", []))[:4]
  if quads and not any(q.get("highlight") for q in quads) and len(quads) >= 2:
    # Subtle highlight defaults to top-right quadrant (index 1)
    hi_idx = 1
  else:
    hi_idx = next((i for i, q in enumerate(quads) if q.get("highlight")), -1)

  slots = [
      (mx_x, mx_y),        # 0: Top-left
      (mid_x, mx_y),       # 1: Top-right
      (mx_x, mid_y),       # 2: Bottom-left
      (mid_x, mid_y),      # 3: Bottom-right
  ]

  # Highlight wash behind star quadrant: vibrant soft circle in rich mode (zero rectangular highlight box!)
  if 0 <= hi_idx < len(slots):
    hx, hy = slots[hi_idx]
    if ctx.is_rich():
      ctx.add_organic_wash(hx + 8, hy + 8, qw - 16, qh - 16, c.acc_hx, alpha=16, anim_role="visual")
    else:
      ctx.add_rect(hx + 4, hy + 4, qw - 8, qh - 8, fill=c.acc_soft, border=None, anim_role="visual")

  # Crisp 2x2 crosshair axes with subtle arrow caps at high ends
  ctx.add_line(mx_x, mid_y - 0.75, mx_w, 1.5, color=c.ink, alpha=70, anim_role="visual")
  ctx.add_line(mid_x - 0.75, mx_y, 1.5, mx_h, color=c.ink, alpha=70, anim_role="visual")
  ctx.add_shape_kind(MSO_SHAPE.ISOSCELES_TRIANGLE, mx_x + mx_w - 6, mid_y - 7, 12, 14, fill=c.ink, alpha=75, rot=90.0, anim_role="visual")
  ctx.add_shape_kind(MSO_SHAPE.ISOSCELES_TRIANGLE, mid_x - 7, mx_y - 6, 14, 12, fill=c.ink, alpha=75, rot=0.0, anim_role="visual")

  # Axis labels (x_axis_low sits ABOVE horizontal axis symmetrically with x_axis_high to avoid bottom-left collision!)
  if ct.get("y_axis_high"):
    ctx.add_tb(mid_x - 180, mx_y - 42, 360, 36, ct["y_axis_high"], pt=11.5, col=c.ink, role="label", bold=True, align=PP_ALIGN.CENTER, anim_role="header")
  if ct.get("y_axis_low"):
    ctx.add_tb(mid_x - 180, mx_y + mx_h + 10, 360, 36, ct["y_axis_low"], pt=11.5, col=c.muted, role="label", align=PP_ALIGN.CENTER, anim_role="header")
  if ct.get("x_axis_low"):
    ctx.add_tb(mx_x + 4, mid_y - 38, 220, 34, ct["x_axis_low"], pt=11.0, col=c.muted, role="label", anim_role="header")
  if ct.get("x_axis_high"):
    ctx.add_tb(mx_x + mx_w - 224, mid_y - 38, 216, 34, ct["x_axis_high"], pt=11.0, col=c.ink, role="label", bold=True, align=PP_ALIGN.RIGHT, anim_role="header")

  # Populate each quadrant cleanly
  for qi, qd in enumerate(quads):
    qx, qy = slots[qi]
    is_hi = (qi == hi_idx)
    pad = 32.0
    iw = qw - 2 * pad
    cur_y = qy + (24.0 if qi < 2 else 30.0)
    tag_txt = str(qd.get("tag") or ("核心优先级" if is_hi else "")).strip()
    if tag_txt:
      ctx.add_tb(qx + pad, cur_y, iw, 34, f"★  {tag_txt}" if is_hi and "★" not in tag_txt else tag_txt, pt=10.5, col=(c.acc if is_hi else c.muted), role="eyebrow", bold=True, anim_role=f"item_{qi}", anim_group=qi)
      cur_y += 34.0
    ctx.add_tb(qx + pad, cur_y, iw, 42, qd.get("name", ""), pt=19.0, col=(c.acc if is_hi else c.ink), role="title", bold=True, ls=1.24, min_pt=14.0, anim_role=f"item_{qi}", anim_group=qi)
    cur_y += 48.0
    raw_items = qd.get("items", "")
    items_txt = "\n".join(f"· {x}" for x in raw_items) if isinstance(raw_items, list) else str(raw_items)
    ctx.add_tb(qx + pad, cur_y, iw, max(64.0, qy + qh - 24.0 - cur_y), items_txt, pt=13.2, col=(c.ink if is_hi else c.muted), role="body", ls=1.50, min_pt=10.5, anim_role=f"item_{qi}", anim_group=qi)

  # Right open strategic summary column
  rx = mx_x + mx_w + 56.0
  rw = sb.right - rx
  ctx.add_line(rx - 28.0, mx_y + 12, 0.75, mx_h - 24, color=c.line, alpha=68, anim_role="callout")
  ctx.add_line(rx, mx_y + 24, 48.0, 3.0, color=c.acc, anim_role="callout")
  ctx.add_tb(rx, mx_y + 42, rw, 28, "STRATEGIC TAKEAWAY", pt=10.5, col=c.acc, role="eyebrow", bold=True, anim_role="callout")
  if ct.get("summary_title"):
    ctx.add_tb(rx, mx_y + 78, rw, 86, ct["summary_title"], pt=23.0, col=c.ink, role="title", bold=True, ls=1.30, min_pt=16.0, anim_role="callout")
  if ct.get("summary_body"):
    ctx.add_tb(rx, mx_y + 178, rw, max(160.0, mx_h - 190.0), ct["summary_body"], pt=14.8, col=c.muted, role="body", ls=1.64, min_pt=11.5, anim_role="callout")


# ======================================================================
# 5. layered_architecture — 3-5 horizontal layer bars + vertical pillar
# ======================================================================

def render_layered_architecture(ctx: SlideContext) -> None:
  """Clean horizontal architecture stack with optional vertical side guard pillar."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  layers = list(ct.get("layers", []))[:5]
  if not layers:
    return
  n = len(layers)

  side = ct.get("side_pillar") if isinstance(ct.get("side_pillar"), dict) and str(ct["side_pillar"].get("title", "")).strip() else None
  stack_w = sb.w * 0.77 if side else sb.w
  gap_y = 20.0 if n <= 4 else 14.0
  stack_y = y0 + 22.0
  stack_h = max(360.0, sb.bottom - stack_y - 24.0)
  row_h = (stack_h - gap_y * (n - 1)) / n

  lbl_w = min(280.0, stack_w * 0.23)
  mod_area_x = sb.x + lbl_w + 18.0
  mod_area_w = stack_w - lbl_w - 18.0

  # Clean horizontal architecture stack — ZERO 20+ bordered module boxes in rich mode!
  pals = ctx.pop_palette()
  for li, layer in enumerate(layers):
    ly = stack_y + li * (row_h + gap_y)
    is_acc = bool(layer.get("accent", False))
    lcol = pals[li % len(pals)]

    if ctx.is_rich():
      # Open horizontal band: soft wash + bold vertical color slash + WordArt layer name + floating bare module terms!
      ctx.add_highlight_strip(sb.x, ly + 8, 10.0, row_h - 16, color=lcol, alpha=82 if is_acc else 56, rot=0.0, anim_role=f"item_{li}", anim_group=li)
      if is_acc:
        ctx.add_organic_wash(sb.x - 16, ly - 10, stack_w + 20, row_h + 24, lcol, alpha=14, anim_role="bg")
      ctx.add_line(sb.x, ly + row_h + gap_y * 0.45, stack_w, 0.85, color=lcol, alpha=38, anim_role=f"item_{li}", anim_group=li)
      has_sub = bool(str(layer.get("subtitle") or "").strip())
      if has_sub:
        ctx.add_art_heading(sb.x + 26, ly + row_h * 0.5 - 38, lbl_w - 28, 44, layer.get("name", ""), pt=22.0 if n <= 4 else 18.0, col_hex=lcol, style_variant="accent", valign=MSO_ANCHOR.BOTTOM, min_pt=14.0, anim_role=f"item_{li}", anim_group=li)
        ctx.add_tb(sb.x + 26, ly + row_h * 0.5 + 8, lbl_w - 28, 30, layer.get("subtitle", ""), pt=12.5, col=c.muted, role="body", valign=MSO_ANCHOR.TOP, min_pt=10.0, anim_role=f"item_{li}", anim_group=li)
      else:
        ctx.add_art_heading(sb.x + 26, ly + 8, lbl_w - 28, row_h - 16, layer.get("name", ""), pt=23.0 if n <= 4 else 19.0, col_hex=lcol, style_variant="accent", valign=MSO_ANCHOR.MIDDLE, min_pt=14.0, anim_role=f"item_{li}", anim_group=li)

      mods = list(layer.get("modules", []))[:5]
      if mods:
        mgap = 24.0
        mw = (mod_area_w - mgap * (len(mods) - 1)) / len(mods)
        for mi, mod in enumerate(mods):
          mx = mod_area_x + mi * (mw + mgap)
          if mi > 0:
            ctx.add_tb(mx - mgap * 0.5 - 24.0, ly + 8, 48.0, row_h - 16, "/", pt=22.0, col=lcol, role="mono", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, autofit=False, anim_role=f"item_{li}", anim_group=li)
          ctx.add_highlight_strip(mx + 6, ly + row_h * 0.62, mw - 12, 12.0, color=lcol, alpha=22 if is_acc else 14, rot=(-1.2 if mi % 2 == 0 else 1.2), anim_role=f"item_{li}", anim_group=li)
          ctx.add_tb(mx + 8, ly + 8, mw - 16, row_h - 16, str(mod), pt=17.5 if n <= 4 else 15.0, col=c.ink, role="body", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, min_pt=11.5, anim_role=f"item_{li}", anim_group=li)
    else:
      lfill = c.acc if (is_acc and not c.is_hero) else c.surf_alt
      ltext = c.on_acc if (is_acc and not c.is_hero) else c.ink
      lsub = _mix_hex(c.acc_hx, c.on_acc_hx, 0.78) if (is_acc and not c.is_hero) else c.muted
      ctx.add_rect(sb.x, ly, lbl_w, row_h, fill=lfill, border=None, rounded=True, corner_radius=0.04, anim_role=f"item_{li}", anim_group=li)
      if not is_acc:
        ctx.add_rect(sb.x, ly, 4.5, row_h, fill=c.acc, anim_role=f"item_{li}", anim_group=li)
      has_sub = bool(str(layer.get("subtitle") or "").strip())
      if has_sub:
        ctx.add_tb(sb.x + 22, ly + row_h * 0.5 - 32, lbl_w - 36, 36, layer.get("name", ""), pt=16.5 if n <= 4 else 14.5, col=ltext, role="title", bold=True, valign=MSO_ANCHOR.BOTTOM, min_pt=12.0, anim_role=f"item_{li}", anim_group=li)
        ctx.add_tb(sb.x + 22, ly + row_h * 0.5 + 4, lbl_w - 36, 28, layer.get("subtitle", ""), pt=11.0, col=lsub, role="body", valign=MSO_ANCHOR.TOP, min_pt=9.5, anim_role=f"item_{li}", anim_group=li)
      else:
        ctx.add_tb(sb.x + 22, ly + 8, lbl_w - 36, row_h - 16, layer.get("name", ""), pt=17.0 if n <= 4 else 15.0, col=ltext, role="title", bold=True, valign=MSO_ANCHOR.MIDDLE, min_pt=12.0, anim_role=f"item_{li}", anim_group=li)
      mods = list(layer.get("modules", []))[:5]
      if mods:
        mgap = 14.0
        mw = (mod_area_w - mgap * (len(mods) - 1)) / len(mods)
        mfill = c.acc_soft if (is_acc and not c.is_hero) else c.surf
        mborder = None if is_acc else c.line
        for mi, mod in enumerate(mods):
          mx = mod_area_x + mi * (mw + mgap)
          ctx.add_rect(mx, ly, mw, row_h, fill=mfill, border=mborder, border_pt=0.75, rounded=True, corner_radius=0.04, anim_role=f"item_{li}", anim_group=li)
          ctx.add_tb(mx + 12, ly + 8, mw - 24, row_h - 16, str(mod), pt=14.0 if n <= 4 else 12.5, col=(c.acc if is_acc and not c.is_hero else c.ink), role="body", bold=is_acc, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, min_pt=10.5, anim_role=f"item_{li}", anim_group=li)

  # Optional full-height vertical side pillar — borderless organic wash in rich mode!
  if side is not None:
    px0 = sb.x + stack_w + sb.w * 0.03
    pw0 = sb.right - px0
    if ctx.is_rich():
      ctx.add_organic_wash(px0 - 20, stack_y - 10, pw0 + 60, stack_h + 20, pals[2], alpha=14, anim_role="callout")
      ctx.add_highlight_strip(px0, stack_y + 12, 8.0, stack_h - 24, color=pals[2], alpha=68, rot=0.0, anim_role="callout")
    else:
      ctx.add_rect(px0, stack_y, pw0, stack_h, fill=c.surf_alt, border=None, rounded=True, corner_radius=0.03, anim_role="callout")
      ctx.add_rect(px0, stack_y, pw0, 5.0, fill=c.acc, anim_role="callout")
    ctx.add_art_heading(px0 + 22, stack_y + 18, pw0 - 32, 98, side.get("title", ""), pt=22.0 if ctx.is_rich() else 16.0, col_hex=pals[2] if ctx.is_rich() else c.ink_hx, style_variant="section", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.22, min_pt=14.0, anim_role="callout")
    sitems = list(side.get("items", []))[:4]
    if sitems:
      top_i = stack_y + 126.0
      ih = (stack_h - 140.0) / len(sitems)
      for si, txt in enumerate(sitems):
        iy = top_i + si * ih
        ctx.add_line(px0 + 28, iy, pw0 - 46, 0.85, color=pals[2], alpha=42, anim_role="callout")
        ctx.add_tb(px0 + 24, iy + 8, pw0 - 36, ih - 16, str(txt), pt=15.5 if ctx.is_rich() else 13.2, col=c.ink if ctx.is_rich() else c.muted, role="body", bold=ctx.is_rich(), align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.38, min_pt=11.0, anim_role="callout")


# ======================================================================
# 6. cycle_flywheel — Exact polar-coordinate native vector closed loop
# ======================================================================

def render_cycle_flywheel(ctx: SlideContext) -> None:
  """Native vector polar-coordinate closed-loop flywheel (3-5 nodes) + right leverage insights."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  nodes = list(ct.get("nodes", []))[:5]
  n = len(nodes)
  avail_h = max(420.0, sb.bottom - y0 - 24.0)
  left_w = sb.w * 0.56
  cx = sb.x + left_w * 0.5
  cy = y0 + avail_h * 0.51

  # Careful polar geometry so 3, 4, or 5 outer cards have generous bottom padding & clear center halo gap
  node_w = 290.0 if n <= 4 else 242.0
  node_h = 172.0 if n <= 4 else 154.0
  max_r_x = (left_w - node_w - 14.0) * 0.5
  max_r_y = (avail_h - node_h - 14.0) * 0.5
  orbit_r = max(156.0, min(max_r_x, max_r_y, 248.0))
  core_d = min(184.0, orbit_r * 0.78)

  # Outer guide ring + subtle inner halo ring
  ctx.add_oval(cx - orbit_r, cy - orbit_r, orbit_r * 2, orbit_r * 2, fill=None, border=c.line, border_pt=1.5, anim_role="visual")
  halo_d = core_d + 28.0
  ctx.add_oval(cx - halo_d * 0.5, cy - halo_d * 0.5, halo_d, halo_d, fill=None, border=c.acc, border_pt=0.9, anim_role="visual")

  # Solid core engine circle
  core_fill = c.ink if c.is_hero else c.acc
  core_ink = c.bg if c.is_hero else c.on_acc
  core_sub = _mix_hex(c.ink_hx if c.is_hero else c.acc_hx, c.bg_hx if c.is_hero else c.on_acc_hx, 0.80)
  ctx.add_oval(cx - core_d * 0.5, cy - core_d * 0.5, core_d, core_d, fill=core_fill, border=None, anim_role="visual")
  if ct.get("center_title"):
    ctx.add_tb(cx - core_d * 0.42, cy - 44, core_d * 0.84, 52, ct["center_title"], pt=20.0, col=core_ink, role="title", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM, min_pt=13.5, anim_role="visual")
  if ct.get("center_sub"):
    ctx.add_tb(cx - core_d * 0.42, cy + 12, core_d * 0.84, 42, ct["center_sub"], pt=11.5, col=core_sub, role="body", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.TOP, min_pt=9.5, anim_role="visual")

  # Tangent clockwise arrowheads midway between consecutive nodes
  if n >= 2:
    for i in range(n):
      ang_mid_deg = -90.0 + (i + 0.5) * (360.0 / n)
      ang_mid = math.radians(ang_mid_deg)
      ax = cx + math.cos(ang_mid) * orbit_r - 9.0
      ay = cy + math.sin(ang_mid) * orbit_r - 10.0
      # Moving clockwise in screen coords (+y down): tangent vector matches triangle rot = θ + 180°
      rot_deg = (ang_mid_deg + 180.0) % 360.0
      ctx.add_shape_kind(
          MSO_SHAPE.ISOSCELES_TRIANGLE, ax, ay, 18.0, 20.0,
          fill=c.acc, rot=rot_deg, anim_role="visual",
      )

  # Polar-positioned nodes — ZERO rounded rectangle card boxes in rich mode!
  pals = ctx.pop_palette()
  for i, nd in enumerate(nodes):
    ang = math.radians(-90.0 + i * (360.0 / max(1, n)))
    nx = cx + math.cos(ang) * orbit_r - node_w * 0.5
    ny = cy + math.sin(ang) * orbit_r - node_h * 0.5
    ncol = pals[i % len(pals)]
    if ctx.is_rich():
      ctx.add_organic_wash(nx - 10, ny - 10, node_w + 20, node_h + 20, ncol, alpha=20, anim_role=f"item_{i}", anim_group=i)
      ctx.add_highlight_strip(nx + 12, ny + 8, node_w * 0.58, 8.0, color=ncol, alpha=70, rot=(-1.8 if i % 2 == 0 else 1.8), anim_role=f"item_{i}", anim_group=i)
      ctx.add_art_heading(nx + 12, ny + 14, node_w - 24, 46, f"{i + 1:02d} · {nd.get('title', '')}", pt=18.0 if n <= 4 else 15.5, col_hex=ncol, style_variant="accent", align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, min_pt=12.0, anim_role=f"item_{i}", anim_group=i)
      ctx.add_tb(nx + 14, ny + 62, node_w - 28, node_h - 66, nd.get("desc", ""), pt=13.0 if n <= 4 else 11.5, col=c.ink, role="body", align=PP_ALIGN.CENTER, ls=1.34, min_pt=9.5, anim_role=f"item_{i}", anim_group=i)
    else:
      ctx.add_rect(nx, ny, node_w, node_h, fill=c.surf, border=c.line, border_pt=0.8, rounded=True, corner_radius=0.06, anim_role=f"item_{i}", anim_group=i)
      ctx.add_rect(nx, ny, node_w, 3.5, fill=(c.acc if i == 0 else c.sec), anim_role=f"item_{i}", anim_group=i)
      ctx.add_tb(nx + 16, ny + 12, node_w - 32, 36, f"{i + 1:02d} · {nd.get('title', '')}", pt=13.5 if n <= 4 else 12.0, col=c.ink, role="title", bold=True, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, min_pt=10.5, anim_role=f"item_{i}", anim_group=i)
      ctx.add_tb(nx + 16, ny + 50, node_w - 32, node_h - 56, nd.get("desc", ""), pt=10.8 if n <= 4 else 10.0, col=c.muted, role="body", ls=1.32, min_pt=9.0, anim_role=f"item_{i}", anim_group=i)

  # Right open leverage insights column (zero boxes!)
  rx = sb.x + left_w + sb.w * 0.04
  rw = sb.right - rx
  ctx.add_line(rx - sb.w * 0.02, y0 + 28, 0.75, avail_h - 56, color=c.line, alpha=68, anim_role="callout")
  ctx.add_tb(rx, y0 + 34, rw, 28, "FLYWHEEL LEVERAGE  ·  加速杠杆", pt=11.0, col=c.acc, role="eyebrow", bold=True, anim_role="callout")

  levs = list(ct.get("leverage_points", []))[:3]
  if not levs:
    return
  ly0 = y0 + 84.0
  lstep = min(182.0, (avail_h - 108.0) / len(levs))
  for li, lv in enumerate(levs):
    ly = ly0 + li * lstep
    if li > 0:
      ctx.add_line(rx, ly, rw, 0.7, color=c.line, alpha=68, anim_role=f"item_{li}", anim_group=li)
    ctx.add_tb(rx, ly + 18, 46, 36, f"{li + 1:02d}", pt=20.0, col=c.acc, role="kpi", bold=True, anim_role=f"item_{li}", anim_group=li)
    ctx.add_tb(rx + 48, ly + 18, rw - 48, 36, lv.get("title", ""), pt=18.0, col=c.ink, role="title", bold=True, valign=MSO_ANCHOR.MIDDLE, min_pt=13.5, anim_role=f"item_{li}", anim_group=li)
    ctx.add_tb(rx + 48, ly + 60, rw - 48, max(54.0, lstep - 74), lv.get("body", ""), pt=14.0, col=c.muted, role="body", ls=1.56, min_pt=11.5, anim_role=f"item_{li}", anim_group=li)
