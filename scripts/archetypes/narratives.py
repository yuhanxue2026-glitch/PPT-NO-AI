# -*- coding: utf-8 -*-
"""Narrative, editorial, grid & comparison slide archetypes (8 layouts) for PPT — No AI v2.0.

Anti-Box First Principles:
- `three_pillars`: borderless editorial open columns by default (giant 01/02/03 numerals + hairlines).
- `bento_grid`: strictly capped at 3 cells (1 left hero + 2 airy right stacked), borderless tonal surfaces.
- `big_statement`: high-whitespace hero manifesto with inline **accent** highlight support.
- `editorial_gallery`: 55% edge-bleed photo (!!morph_media_primary) + 45% open hairline narrative.
- `split_compare`: legacy-compatible asymmetric story + 2 open KPIs + photo/structured fallback.
- `versus_matrix`: 2 opposing surfaces only (no mini-boxes per bullet!), central !!morph_focus_dot badge.
- `spotlight_steps`: legacy-compatible full-bleed dark scene + !!spot_veil / !!spot_ring.
- `polaroid_stack`: legacy-compatible clean_grid (default for serious families) & angled_archive modes.
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from slide_primitives import (
    PIL_OK,
    SafeBox,
    SlideContext,
    hex_to_tuple,
    px,
    rgb,
    tuple_to_hex,
)

if PIL_OK:
  from PIL import Image, ImageDraw, ImageFilter


# ======================================================================
# Shared internal helpers (self-contained so module imports cleanly)
# ======================================================================

_EASTERN_FAMILIES = {"eastern-epigraphy", "eastern-civic"}
_SERIOUS_GRID_FAMILIES = {
    "academic-prestige",
    "academic-journal",
    "international-academic",
    "executive-consulting",
    "top300-enterprise-design",
    "swiss-modernism",
    "swiss-consulting",
}


def _family_id(ctx: SlideContext) -> str:
  return str(ctx.sdata.get("style_family") or ctx.template.get("family") or "").strip().lower()


def _is_eastern_family(ctx: SlideContext) -> bool:
  return _family_id(ctx) in _EASTERN_FAMILIES


def _mix_hex(hex_a: str, hex_b: str, ratio_b: float) -> str:
  ra, ga, ba = hex_to_tuple(hex_a)
  rb, gb, bb = hex_to_tuple(hex_b)
  t = max(0.0, min(1.0, float(ratio_b)))
  return tuple_to_hex((
      round(ra + (rb - ra) * t),
      round(ga + (gb - ga) * t),
      round(ba + (bb - ba) * t),
  ))


def _rel_luminance(hx: str) -> float:
  r, g, b = hex_to_tuple(hx)
  def _lin(c: int) -> float:
    s = c / 255.0
    return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4
  return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def _contrast_ratio(hx1: str, hx2: str) -> float:
  l1, l2 = _rel_luminance(hx1), _rel_luminance(hx2)
  hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
  return (hi + 0.05) / (lo + 0.05)


def _render_chrome(ctx: SlideContext, draw_bg: bool = True) -> SafeBox:
  """Call chrome_styles.render_chrome cleanly with standalone fallback."""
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
    title_text: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    pt: float = 38.0,
    role: str = "title",
    anim_role: str = "header",
    anim_group: int = 0,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
) -> None:
  """Render eastern calligraphic PNG only when appropriate; native editable typography otherwise."""
  txt = str(title_text or "").strip()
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
        ty = y + (h - th) * 0.5 if valign == MSO_ANCHOR.MIDDLE else y
        pic = ctx.slide.shapes.add_picture(str(png), px(x), px(ty), px(tw), px(th))
        cnv = pic._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
        if cnv is not None:
          cnv.set("descr", txt)
        ctx.anim.record(pic, anim_role, group=anim_group, effect_hint="fade")
        return
    except Exception:
      pass
  ctx.add_tb(
      x, y, w, h, txt,
      pt=pt, col=ctx.c.ink, role=role, bold=True,
      ls=1.18, valign=valign, min_pt=22.0,
      anim_role=anim_role, anim_group=anim_group,
  )


def _draw_compact_header(
    ctx: SlideContext,
    sb: SafeBox,
    eyebrow: str,
    title: str,
    subtitle: str = "",
    *,
    split_legacy: bool = False,
) -> float:
  """Draw crisp editorial header and return body start Y coordinate."""
  c = ctx.c
  eye = str(eyebrow or "").strip()
  ttl = str(title or "").strip()
  sub = str(subtitle or "").strip()

  if split_legacy and ttl and len(ttl) <= 10 and (eye or sub):
    left_w = min(440.0, sb.w * 0.27)
    _render_art_or_title(ctx, ttl, sb.x, sb.y + 8, left_w, 96, pt=38.0, role="title")
    ctx.add_line(sb.x + left_w + 20, sb.y + 22, 1.0, 68, color=c.line, alpha=80, anim_role="header")
    rx = sb.x + left_w + 48
    rw = sb.right - rx
    if eye:
      ctx.add_tb(rx, sb.y + 18, rw, 30, eye, pt=11.5, col=c.acc, role="eyebrow", bold=True, anim_role="header")
    if sub:
      ctx.add_tb(rx, sb.y + 48, rw, 52, sub, pt=16.5, col=c.muted, role="body", ls=1.35, min_pt=12.5, anim_role="header")
    return sb.y + 128.0

  y = sb.y + 6.0
  if eye:
    ctx.add_tb(sb.x, y, sb.w * 0.85, 36, eye, pt=11.5, col=c.acc, role="eyebrow", bold=True, anim_role="header")
    y += 38.0
  if ttl:
    th = 66.0 if not sub else 62.0
    _render_art_or_title(ctx, ttl, sb.x, y, sb.w * 0.92, th, pt=32.0, role="title", valign=MSO_ANCHOR.TOP)
    y += th + 4.0
  if sub:
    ctx.add_tb(sb.x, y, sb.w * 0.86, 40, sub, pt=15.0, col=c.muted, role="body", ls=1.34, min_pt=11.5, anim_role="header")
    y += 44.0
  return y + 12.0


def _resolve_existing_image(ctx: SlideContext, raw_path: str | None) -> str | None:
  if not raw_path:
    return None
  p = Path(raw_path)
  if not p.is_absolute() and ctx.bp_dir is not None:
    cand = (ctx.bp_dir / p).resolve()
    if cand.exists():
      return str(cand)
  return str(p) if p.exists() else None


def _render_spotlight_veil_fallback(out_path: Path, bg_hex: str) -> str:
  if not PIL_OK:
    return ""
  w, h = 1920, 1080
  cx, cy, radius = w // 2, h // 2, 185
  r, g, b = hex_to_tuple(bg_hex)
  mask = Image.new("L", (w, h), 228)
  mdraw = ImageDraw.Draw(mask)
  mdraw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=0)
  mask = mask.filter(ImageFilter.GaussianBlur(radius=32))
  veil = Image.new("RGBA", (w, h), (r, g, b, 255))
  veil.putalpha(mask)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  veil.save(out_path, "PNG")
  return str(out_path)


# ======================================================================
# 1. three_pillars — Default borderless editorial open columns
# ======================================================================

def render_three_pillars(ctx: SlideContext) -> None:
  """Open editorial 3-column thesis layout (zero big boxes by default; framed opt-in)."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  title_txt = ct.get("art_title") or ct.get("title") or ""
  y0 = _draw_compact_header(
      ctx, sb,
      ct.get("eyebrow", ""),
      title_txt,
      ct.get("subtitle", ""),
      split_legacy=bool(ct.get("art_title")),
  )

  pillars = list(ct.get("pillars", []))[:3]
  if not pillars:
    return
  n = len(pillars)
  card_style = str(ct.get("card_style") or "editorial_columns").strip().lower()
  framed = card_style == "framed"

  band_top = y0 + 24.0
  band_bot = sb.bottom - 22.0
  band_h = max(320.0, band_bot - band_top)

  if not framed:
    # Editorial open columns: top hairline across full safe width + ultra-thin vertical dividers
    ctx.add_line(sb.x, band_top, sb.w, 1.0, color=c.line, alpha=80, anim_role="header")
    gutter = 64.0
    col_w = (sb.w - gutter * max(0, n - 1)) / n

    for pi, pil in enumerate(pillars):
      cx = sb.x + pi * (col_w + gutter)
      topc = c.acc if pi == 0 else (c.sec if pi == 2 and not c.is_hero else c.ink)
      num_col = c.acc if pi == 0 else c.muted
      if pi > 0:
        div_x = cx - gutter * 0.5
        ctx.add_line(div_x, band_top + 28, 0.75, band_h - 46, color=c.line, alpha=75, anim_role="header")

      # Short accent notch above active column numeral
      ctx.add_line(cx, band_top - 1.0, 56.0 if pi == 0 else 28.0, 3.0, color=(c.acc if pi == 0 else c.line), anim_role=f"item_{pi}", anim_group=pi)

      # Giant 44pt numeral with generous clearance above kicker (zero touching!)
      ctx.add_tb(
          cx, band_top + 22, col_w * 0.65, 118,
          f"{pi + 1:02d}",
          pt=44.0, col=(c.acc if pi == 0 else num_col), role="kpi", bold=True,
          ls=1.0, autofit=True, min_pt=32.0,
          anim_role=f"item_{pi}", anim_group=pi,
      )

      kicker = str(pil.get("kicker") or "").strip()
      if kicker:
        ctx.add_tb(
            cx, band_top + 148, col_w, 36, kicker,
            pt=11.5, col=topc, role="eyebrow", bold=True,
            anim_role=f"item_{pi}", anim_group=pi,
        )
        title_y = band_top + 190
      else:
        title_y = band_top + 150

      ctx.add_tb(
          cx, title_y, col_w, 112,
          pil.get("title", ""),
          pt=20.0, col=c.ink, role="title", bold=True, ls=1.34, min_pt=14.0,
          anim_role=f"item_{pi}", anim_group=pi,
      )

      rule_y = title_y + 120
      ctx.add_line(cx, rule_y, 52.0, 2.5, color=(c.acc if pi == 0 else c.sec), anim_role=f"item_{pi}", anim_group=pi)

      body_h = max(140.0, band_bot - 66 - (rule_y + 22))
      ctx.add_tb(
          cx, rule_y + 22, col_w, body_h,
          pil.get("body", ""),
          pt=14.5, col=c.muted, role="body", ls=1.64, min_pt=11.5,
          anim_role=f"item_{pi}", anim_group=pi,
      )

      # Footer baseline metadata (pure rule + tag)
      ft_y = band_bot - 50
      ctx.add_line(cx, ft_y, col_w, 0.75, color=c.line, alpha=70, anim_role=f"item_{pi}", anim_group=pi)
      ctx.add_tb(
          cx, ft_y + 12, col_w * 0.68, 34,
          pil.get("footer_tag", ""),
          pt=12.0, col=c.ink, role="title", bold=True, valign=MSO_ANCHOR.MIDDLE,
          anim_role=f"item_{pi}", anim_group=pi,
      )
      ctx.add_tb(
          cx + col_w * 0.68, ft_y + 12, col_w * 0.32, 34,
          f"{pi + 1:02d} / {n:02d}",
          pt=11.0, col=c.muted, role="mono", align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
          anim_role=f"item_{pi}", anim_group=pi,
      )
    return

  # Opt-in framed mode (only when content.card_style == "framed")
  gap = 28.0
  col_w = (sb.w - gap * max(0, n - 1)) / n
  for pi, pil in enumerate(pillars):
    cx = sb.x + pi * (col_w + gap)
    topc = c.acc if pi == 0 else c.sec
    ctx.add_rect(cx, band_top, col_w, band_h, fill=c.surf, border=c.line, border_pt=0.8, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_rect(cx, band_top, col_w, 5, fill=topc, anim_role=f"item_{pi}", anim_group=pi)
    pad = 36.0
    iw = col_w - 2 * pad
    ctx.add_tb(cx + pad, band_top + 28, iw, 56, f"{pi + 1:02d}", pt=36.0, col=topc, role="kpi", bold=True, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(cx + pad, band_top + 92, iw, 30, pil.get("kicker", ""), pt=11.5, col=topc, role="eyebrow", bold=True, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(cx + pad, band_top + 130, iw, 118, pil.get("title", ""), pt=18.0, col=c.ink, role="title", bold=True, ls=1.36, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_line(cx + pad, band_top + 260, 56.0, 2.5, color=topc, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(cx + pad, band_top + 284, iw, max(120.0, band_h - 360), pil.get("body", ""), pt=14.0, col=c.muted, role="body", ls=1.60, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(cx + pad, band_bot - 52, iw * 0.68, 34, pil.get("footer_tag", ""), pt=12.0, col=c.ink, bold=True, valign=MSO_ANCHOR.MIDDLE, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(cx + pad + iw * 0.68, band_bot - 52, iw * 0.32, 34, f"{pi + 1:02d} / {n:02d}", pt=11.0, col=c.muted, role="mono", align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, anim_role=f"item_{pi}", anim_group=pi)


# ======================================================================
# 2. bento_grid — Strictly max 3 borderless tonal cells (1 hero + 2 sub)
# ======================================================================

def render_bento_grid(ctx: SlideContext) -> None:
  """Minimal 3-cell Bento layout: 55% left hero (!!morph_bento_hero) + 2 airy right cells."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_compact_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))

  raw_cells = list(ct.get("cells", []))
  if not raw_cells:
    return

  # Strictly enforce max 3 cells (P0 anti-box discipline)
  hero_idx = next((i for i, cell in enumerate(raw_cells) if str(cell.get("span", "")).lower() == "hero"), 0)
  hero_cell = raw_cells[hero_idx]
  sub_cells = [cell for i, cell in enumerate(raw_cells) if i != hero_idx][:2]

  gap = 28.0
  grid_h = max(360.0, sb.bottom - y0 - 16.0)
  hero_w = (sb.w - gap) * 0.55 if sub_cells else sb.w
  sub_x = sb.x + hero_w + gap
  sub_w = sb.right - sub_x

  # Left Hero Cell — !!morph_bento_hero (never entrance-animated)
  hero_img = _resolve_existing_image(ctx, hero_cell.get("image_path"))
  hero_accent = bool(hero_cell.get("accent", False)) and not c.is_hero
  hero_fill = c.acc if hero_accent else c.surf_alt
  hero_ink = c.on_acc if hero_accent else c.ink
  hero_muted = _mix_hex(c.acc_hx if hero_accent else c.surf_alt_hx, c.on_acc_hx if hero_accent else c.ink_hx, 0.78)

  ctx.add_rect(
      sb.x, y0, hero_w, grid_h,
      fill=hero_fill, border=None, rounded=True, corner_radius=0.025,
      name="!!morph_bento_hero", anim_role="morph_anchor",
  )

  if hero_img:
    ctx.add_pic_or_placeholder(
        hero_img, sb.x, y0, hero_w, grid_h,
        label=hero_cell.get("heading", ""),
        name="!!morph_bento_hero_media", anim_role="morph_anchor",
    )
    # Dark scrim from bottom up so hero copy stays AAA-crisp over photography
    scrim_h = grid_h * 0.64
    ctx.add_gradient_fade_rect(sb.x, y0 + grid_h - scrim_h, hero_w, scrim_h, "#111214", a_start=90000, a_mid=62000, ang=270)
    hero_ink = rgb("#FAF9F6")
    hero_muted = "#E2E0DA"
    tag_col = rgb("#F5F2EB")
  else:
    tag_col = c.on_acc if hero_accent else c.acc

  pad_h = 46.0
  hw_in = hero_w - 2 * pad_h
  hy_cur = y0 + (grid_h * 0.46 if hero_img else 48.0)

  if hero_cell.get("tag"):
    ctx.add_tb(sb.x + pad_h, hy_cur, hw_in, 28, hero_cell["tag"], pt=11.5, col=tag_col, role="eyebrow", bold=True, anim_role="morph_anchor")
    hy_cur += 36.0
  if hero_cell.get("metric") and not hero_img:
    ctx.add_tb(sb.x + pad_h, hy_cur, hw_in, 108, str(hero_cell["metric"]), pt=68.0, col=hero_ink, role="kpi", bold=True, ls=1.0, min_pt=38.0, anim_role="morph_anchor")
    hy_cur += 116.0
  if hero_cell.get("heading"):
    ctx.add_tb(sb.x + pad_h, hy_cur, hw_in, 108, hero_cell["heading"], pt=28.0 if not hero_img else 26.0, col=hero_ink, role="title", bold=True, ls=1.28, min_pt=19.0, anim_role="morph_anchor")
    hy_cur += 116.0
  if hero_cell.get("body"):
    rem_h = max(84.0, y0 + grid_h - 44.0 - hy_cur)
    ctx.add_tb(sb.x + pad_h, hy_cur, hw_in, rem_h, hero_cell["body"], pt=14.8, col=hero_muted, role="body", ls=1.58, min_pt=11.5, anim_role="morph_anchor")

  # Optional subtle hero image metric pinned top-left if photo AND metric both present
  if hero_img and hero_cell.get("metric"):
    ctx.add_rect(sb.x + 36, y0 + 36, min(260.0, hero_w * 0.42), 78, fill=c.bg_hx, alpha=86, rounded=True, corner_radius=0.14)
    ctx.add_tb(sb.x + 56, y0 + 42, min(220.0, hero_w * 0.36), 66, str(hero_cell["metric"]), pt=36.0, col=c.ink, role="kpi", bold=True, valign=MSO_ANCHOR.MIDDLE, anim_role="morph_anchor")

  # Right column: 1 or 2 airy borderless sub-cells
  n_sub = len(sub_cells)
  if n_sub == 0:
    return
  sub_h = (grid_h - gap * (n_sub - 1)) / n_sub
  for si, cell in enumerate(sub_cells):
    sy = y0 + si * (sub_h + gap)
    is_acc = bool(cell.get("accent", False)) and not c.is_hero
    sfill = c.acc_soft if is_acc else c.surf_alt
    ctx.add_rect(
        sub_x, sy, sub_w, sub_h,
        fill=sfill, border=None, rounded=True, corner_radius=0.035,
        anim_role=f"item_{si}", anim_group=si,
    )
    spad = 38.0
    sub_img = _resolve_existing_image(ctx, cell.get("image_path"))
    text_w = sub_w - 2 * spad
    if sub_img:
      img_w = min(210.0, sub_w * 0.33)
      ctx.add_pic_or_placeholder(sub_img, sub_x + sub_w - img_w, sy, img_w, sub_h, label=cell.get("heading", ""), anim_role=f"item_{si}", anim_group=si)
      text_w = sub_w - img_w - spad - 20.0

    cy_cur = sy + 32.0
    if cell.get("tag"):
      ctx.add_tb(sub_x + spad, cy_cur, text_w, 26, cell["tag"], pt=11.0, col=(c.acc if is_acc or si == 0 else c.muted), role="eyebrow", bold=True, anim_role=f"item_{si}", anim_group=si)
      cy_cur += 32.0
    if cell.get("metric"):
      ctx.add_tb(sub_x + spad, cy_cur, text_w, 72, str(cell["metric"]), pt=46.0, col=(c.acc if is_acc else c.ink), role="kpi", bold=True, ls=1.0, min_pt=28.0, anim_role=f"item_{si}", anim_group=si)
      cy_cur += 76.0
    if cell.get("heading"):
      ctx.add_tb(sub_x + spad, cy_cur, text_w, 60, cell["heading"], pt=20.0, col=c.ink, role="title", bold=True, ls=1.28, min_pt=14.5, anim_role=f"item_{si}", anim_group=si)
      cy_cur += 64.0
    if cell.get("body"):
      rem = max(56.0, sy + sub_h - 26.0 - cy_cur)
      ctx.add_tb(sub_x + spad, cy_cur, text_w, rem, cell["body"], pt=13.5, col=c.muted, role="body", ls=1.54, min_pt=11.0, anim_role=f"item_{si}", anim_group=si)


# ======================================================================
# 3. big_statement — High-whitespace manifesto / hero quote slide
# ======================================================================

def render_big_statement(ctx: SlideContext) -> None:
  """Ultra-clean manifesto quote slide with optional full-bleed real photo backdrop + **inline accent emphasis**."""
  ct = ctx.content
  c = ctx.c
  img_path = ct.get("image_path") or ct.get("bg_image_path")
  has_photo = ctx.add_photo_backdrop(img_path, scrim_style="cinema_center", name="!!backdrop_photo") if img_path else False
  if has_photo:
    sb = _render_chrome(ctx, draw_bg=False)
    ink_use = "#FAF8F4"
    muted_use = "#E2DED4"
    line_use = "#D8D4CC"
    hi_col = _mix_hex(c.acc_hx, "#FFFFFF", 0.35)
    q_col = "#FFFFFF"
  else:
    sb = _render_chrome(ctx)
    ink_use = c.ink
    muted_use = c.muted
    line_use = c.line
    if c.is_hero:
      hi_col = c.sec if _contrast_ratio(c.bg_hx, c.sec_hx) >= 3.2 else c.ink
    else:
      hi_col = c.acc if _contrast_ratio(c.bg_hx, c.acc_hx) >= 3.0 else c.ink
    q_col = _mix_hex(c.bg_hx, c.ink_hx, 0.14) if c.is_hero else _mix_hex(c.bg_hx, c.acc_hx, 0.22)

  margin_x = sb.x + 76.0
  col_w = sb.w - 152.0

  # Oversized editorial opening quote glyph (subtle tint, zero overflow)
  ctx.add_tb(sb.x + 12, sb.y + 44, 220, 220, "“", pt=88.0, col=q_col, role="serif", bold=True, autofit=True, min_pt=56.0, anim_role="header", text_shadow=has_photo)

  eyebrow = str(ct.get("eyebrow") or "").strip()
  if eyebrow:
    ctx.add_tb(margin_x, sb.y + 126, col_w, 34, eyebrow, pt=12.0, col=(hi_col if has_photo else (c.muted if c.is_hero else c.acc)), role="eyebrow", bold=True, anim_role="header", text_shadow=has_photo)

  statement = str(ct.get("statement") or ct.get("title") or "").strip()
  stmt_y = sb.y + 196.0
  stmt_h = max(260.0, sb.bottom - 246.0 - stmt_y)
  ctx.add_tb(
      margin_x, stmt_y, col_w, stmt_h, statement,
      pt=48.0, col=ink_use, role="serif", bold=True,
      ls=1.42, valign=MSO_ANCHOR.MIDDLE, min_pt=26.0,
      highlight_col=hi_col,
      anim_role="visual", anim_group=0, text_shadow=has_photo,
  )

  # Bottom hairline + attribution + optional supporting stat (open, zero box!)
  rule_y = sb.bottom - 200.0
  ctx.add_line(margin_x, rule_y, col_w, 1.0, color=line_use, alpha=75, anim_role="callout")

  stat = ct.get("supporting_stat") if isinstance(ct.get("supporting_stat"), dict) else None
  has_stat = bool(stat and str(stat.get("value", "")).strip())
  attr_w = col_w * 0.64 if has_stat else col_w

  attribution = str(ct.get("attribution") or "").strip()
  if attribution:
    ctx.add_tb(
        margin_x, rule_y + 28, attr_w, 118, attribution,
        pt=15.5, col=muted_use, role="body", ls=1.52, valign=MSO_ANCHOR.MIDDLE, min_pt=12.0,
        anim_role="callout", text_shadow=has_photo,
    )

  if has_stat and stat is not None:
    div_x = margin_x + col_w * 0.68
    ctx.add_line(div_x, rule_y + 28, 0.75, 112, color=line_use, alpha=70, anim_role="callout")
    sx = div_x + 38.0
    sw = margin_x + col_w - sx
    ctx.add_tb(
        sx, rule_y + 18, sw, 78, str(stat.get("value", "")),
        pt=52.0, col=(hi_col if has_photo else (c.ink if c.is_hero else c.acc)), role="kpi", bold=True, ls=1.0, min_pt=30.0,
        anim_role="callout", text_shadow=has_photo,
    )
    if stat.get("label"):
      ctx.add_tb(
          sx, rule_y + 98, sw, 46, str(stat["label"]),
          pt=12.5, col=muted_use, role="body", ls=1.35, min_pt=10.5,
          anim_role="callout", text_shadow=has_photo,
      )


# ======================================================================
# 4. editorial_gallery — 55% edge-bleed photo + 45% open hairline reading
# ======================================================================

def render_editorial_gallery(ctx: SlideContext) -> None:
  """Magazine spread: 55% dramatic photo (!!morph_media_primary) + 45% borderless insights."""
  sb = _render_chrome(ctx, draw_bg=True)
  c = ctx.c
  ct = ctx.content

  side = str(ct.get("image_side") or "left").strip().lower()
  img_left = side != "right"
  chrome = str(ctx.chrome_style or "editorial_minimal").strip().lower()

  # Respect chrome safe boundaries so headers/rails/tickers never collide with full-bleed photos
  if chrome == "full_bleed_cinema":
    py, ph = 0.0, 1080.0
    left_edge, right_edge = 0.0, 1920.0
  elif chrome == "vertical_rail":
    py, ph = 0.0, 1022.0
    left_edge, right_edge = 64.0, 1920.0
  elif chrome == "bottom_ticker":
    py, ph = 0.0, 1002.0
    left_edge, right_edge = 0.0, 1920.0
  elif chrome == "museum_placard":
    py, ph = sb.y, sb.h
    left_edge, right_edge = sb.x, sb.right
  elif chrome == "editorial_minimal":
    py, ph = 60.0, 958.0
    left_edge, right_edge = 0.0, 1920.0
  else:  # swiss_index
    py, ph = 74.0, 940.0
    left_edge, right_edge = 0.0, 1920.0

  span_w = right_edge - left_edge
  img_w = span_w * 0.54
  if img_left:
    img_x = left_edge
    txt_x = img_x + img_w + 68.0
    txt_w = sb.right - txt_x
  else:
    img_x = right_edge - img_w
    txt_x = sb.x
    txt_w = img_x - 68.0 - txt_x

  txt_w = max(420.0, txt_w)

  ctx.add_pic_or_placeholder(
      ct.get("image_path"), img_x, py, img_w, ph,
      label=ct.get("caption") or ct.get("title") or "画册主视觉",
      name="!!morph_media_primary", anim_role="morph_anchor",
  )

  # Subtle bottom photo caption bar when caption exists
  cap = str(ct.get("caption") or "").strip()
  if cap:
    cap_y = py + ph - 58.0
    cap_bg = "#121210" if not c.is_dark else c.bg_hx
    ctx.add_rect(img_x, cap_y, img_w, 58.0, fill=cap_bg, alpha=78, anim_role="morph_anchor")
    ctx.add_tb(img_x + 32, cap_y + 8, img_w - 64, 42, cap, pt=11.5, col="#F5F3EE", role="label", valign=MSO_ANCHOR.MIDDLE, anim_role="morph_anchor")

  # Right/Left open narrative column (zero boxes!)
  cur_y = sb.y + 42.0
  eyebrow = str(ct.get("eyebrow") or "").strip()
  if eyebrow:
    ctx.add_tb(txt_x, cur_y, txt_w, 28, eyebrow, pt=11.5, col=c.acc, role="eyebrow", bold=True, anim_role="header")
    cur_y += 38.0

  title = str(ct.get("title") or "").strip()
  if title:
    ctx.add_tb(txt_x, cur_y, txt_w, 128, title, pt=33.0, col=c.ink, role="title", bold=True, ls=1.26, min_pt=22.0, anim_role="header")
    cur_y += 136.0

  ctx.add_line(txt_x, cur_y, 56.0, 3.0, color=c.acc, anim_role="header")
  cur_y += 28.0

  lead = str(ct.get("lead") or "").strip()
  if lead:
    ctx.add_tb(txt_x, cur_y, txt_w, 134, lead, pt=15.0, col=c.muted, role="body", ls=1.60, min_pt=12.0, anim_role="header")
    cur_y += 152.0

  points = list(ct.get("points", []))[:3]
  if not points:
    return
  rem_h = max(180.0, sb.bottom - 28.0 - cur_y)
  row_h = rem_h / len(points)
  for pi, pt_item in enumerate(points):
    ry = cur_y + pi * row_h
    ctx.add_line(txt_x, ry, txt_w, 0.75, color=c.line, alpha=75, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(txt_x, ry + 18, 44, 34, f"{pi + 1:02d}", pt=13.0, col=c.acc, role="kpi", bold=True, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(txt_x + 48, ry + 14, txt_w - 48, 38, pt_item.get("heading", ""), pt=16.5, col=c.ink, role="title", bold=True, ls=1.25, anim_role=f"item_{pi}", anim_group=pi)
    ctx.add_tb(txt_x + 48, ry + 54, txt_w - 48, max(54.0, row_h - 68), pt_item.get("body", ""), pt=13.5, col=c.muted, role="body", ls=1.50, min_pt=11.0, anim_role=f"item_{pi}", anim_group=pi)

  # For full_bleed_cinema only, overlay floating page number after full-bleed image
  if chrome == "full_bleed_cinema":
    _render_chrome(ctx, draw_bg=False)


# ======================================================================
# 5. split_compare — Legacy-compatible narrative + 2 open KPIs + photo
# ======================================================================

def render_split_compare(ctx: SlideContext) -> None:
  """Asymmetric story + 2 borderless KPIs + real photography (or structured KPI showcase fallback)."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  left_w = sb.w * 0.43
  gap = sb.w * 0.04
  right_x = sb.x + left_w + gap
  right_w = sb.right - right_x

  cur_y = sb.y + 18.0
  if ct.get("eyebrow"):
    ctx.add_tb(sb.x, cur_y, left_w, 30, ct["eyebrow"], pt=11.5, col=c.acc, role="eyebrow", bold=True, anim_role="header")
    cur_y += 38.0
  if ct.get("art_title"):
    _render_art_or_title(ctx, ct["art_title"], sb.x, cur_y, min(left_w, 420.0), 84, pt=36.0, role="title", valign=MSO_ANCHOR.TOP)
    cur_y += 96.0
  if ct.get("heading"):
    ctx.add_tb(sb.x, cur_y, left_w, 152, ct["heading"], pt=24.0, col=c.ink, role="title", bold=True, ls=1.30, min_pt=17.0, anim_role="header")
    cur_y += 164.0
  if ct.get("lead"):
    ctx.add_tb(sb.x, cur_y, left_w, 156, ct["lead"], pt=14.8, col=c.muted, role="body", ls=1.60, min_pt=11.5, anim_role="header")

  # Bottom open KPIs (no boxes!)
  kpi_rule_y = sb.bottom - 246.0
  ctx.add_line(sb.x, kpi_rule_y, left_w, 1.0, color=c.line, alpha=80, anim_role="item_0")
  kpis = list(ct.get("kpis", []))[:2]
  if kpis:
    kw = (left_w - 36.0) / max(1, len(kpis))
    for k, kpi in enumerate(kpis):
      kx = sb.x + k * (kw + 36.0)
      if k > 0:
        ctx.add_line(kx - 18.0, kpi_rule_y + 24, 0.75, 168, color=c.line, alpha=70, anim_role=f"item_{k}")
      val_txt = str(kpi.get("value", ""))
      unit_txt = str(kpi.get("unit", ""))
      disp = f"{val_txt} {unit_txt}".strip() if len(val_txt) <= 7 else val_txt
      ctx.add_tb(kx, kpi_rule_y + 26, kw, 94, disp, pt=46.0, col=(c.acc if k == 0 else c.ink), role="kpi", bold=True, valign=MSO_ANCHOR.MIDDLE, min_pt=28.0, anim_role=f"item_{k}", anim_group=k)
      if len(val_txt) > 7 and unit_txt:
        ctx.add_tb(kx, kpi_rule_y + 114, kw, 26, unit_txt, pt=12.0, col=c.muted, role="label", anim_role=f"item_{k}", anim_group=k)
        lbl_y = kpi_rule_y + 142
      else:
        lbl_y = kpi_rule_y + 124
      ctx.add_tb(kx, lbl_y, kw, 76, kpi.get("label", ""), pt=13.5, col=c.muted, role="body", ls=1.44, min_pt=11.0, anim_role=f"item_{k}", anim_group=k)

  # Right visual stage
  vy = sb.y + 28.0
  vh = sb.bottom - vy - 24.0
  img_after = _resolve_existing_image(ctx, ct.get("image_after") or ct.get("image_path"))
  img_before = _resolve_existing_image(ctx, ct.get("image_before"))
  cap_b = str(ct.get("caption_before") or "").strip()
  cap_a = str(ct.get("caption_after") or "").strip()

  if img_before and img_after:
    # True dual-image side-by-side comparison
    hw = (right_w - 18.0) / 2.0
    ctx.add_pic_or_placeholder(img_before, right_x, vy, hw, vh, label=cap_b or "对比前", anim_role="visual")
    ctx.add_pic_or_placeholder(img_after, right_x + hw + 18.0, vy, hw, vh, label=cap_a or "对比后", name="!!morph_media_primary", anim_role="morph_anchor")
    if cap_b:
      ctx.add_rect(right_x + 20, vy + vh - 62, hw - 40, 44, fill=c.ink, alpha=84, rounded=True, corner_radius=0.35)
      ctx.add_tb(right_x + 20, vy + vh - 60, hw - 40, 40, cap_b, pt=11.5, col=c.bg, role="label", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    if cap_a:
      ctx.add_rect(right_x + hw + 38, vy + vh - 62, hw - 40, 44, fill=c.acc, alpha=92, rounded=True, corner_radius=0.35)
      ctx.add_tb(right_x + hw + 38, vy + vh - 60, hw - 40, 40, cap_a, pt=11.5, col=c.on_acc, role="label", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
  elif img_after:
    ctx.add_pic_or_placeholder(img_after, right_x, vy, right_w, vh, label=cap_a or "对比视觉主区", name="!!morph_media_primary", anim_role="morph_anchor")
    if cap_b:
      ctx.add_rect(right_x + 28, vy + vh - 72, min(330.0, right_w * 0.42), 48, fill=c.ink, alpha=84, rounded=True, corner_radius=0.40)
      ctx.add_tb(right_x + 28, vy + vh - 70, min(330.0, right_w * 0.42), 44, cap_b, pt=11.5, col=c.bg, role="label", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    if cap_a:
      aw = min(380.0, right_w * 0.46)
      ctx.add_rect(right_x + right_w - aw - 28, vy + vh - 72, aw, 48, fill=c.acc, alpha=92, rounded=True, corner_radius=0.40)
      ctx.add_tb(right_x + right_w - aw - 28, vy + vh - 70, aw, 44, cap_a, pt=11.5, col=c.on_acc, role="label", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
  else:
    # Elegant structured architectural comparison surface when no photos supplied (no ugly empty box!)
    ctx.add_rect(right_x, vy, right_w, vh, fill=c.surf_alt, border=None, rounded=True, corner_radius=0.02, name="!!morph_media_primary", anim_role="morph_anchor")
    ctx.add_line(right_x, vy, right_w, 4.0, color=c.acc, anim_role="visual")
    pad = 54.0
    ctx.add_tb(right_x + pad, vy + 48, right_w - 2 * pad, 30, "BEFORE  →  AFTER  ·  关键跃迁对照", pt=11.5, col=c.acc, role="eyebrow", bold=True, anim_role="visual")
    # Before row
    ctx.add_line(right_x + pad, vy + 108, right_w - 2 * pad, 0.75, color=c.line, alpha=80, anim_role="visual")
    ctx.add_tb(right_x + pad, vy + 130, 180, 38, "01 · 起点", pt=11.5, col=c.muted, role="mono", bold=True, anim_role="visual")
    ctx.add_tb(right_x + pad, vy + 174, right_w - 2 * pad, 118, cap_b or "传统基准阶段", pt=28.0, col=c.muted, role="title", bold=True, ls=1.28, anim_role="visual")
    # Transition arrow cue
    ctx.add_oval(right_x + pad, vy + vh * 0.48 - 26, 52, 52, fill=c.acc, anim_role="visual")
    ctx.add_tb(right_x + pad, vy + vh * 0.48 - 26, 52, 52, "↓", pt=15.0, col=c.on_acc, role="kpi", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, autofit=True, anim_role="visual")
    ctx.add_line(right_x + pad + 68, vy + vh * 0.48, right_w - 2 * pad - 68, 1.0, color=c.acc, alpha=50, anim_role="visual")
    # After row
    ay = vy + vh * 0.56
    ctx.add_tb(right_x + pad, ay, 180, 38, "02 · 跨越", pt=11.5, col=c.acc, role="mono", bold=True, anim_role="visual")
    ctx.add_tb(right_x + pad, ay + 40, right_w - 2 * pad, 132, cap_a or "高质量跃迁目标", pt=32.0, col=c.ink, role="title", bold=True, ls=1.28, anim_role="visual")
    if kpis:
      big_v = f"{kpis[0].get('value', '')} {kpis[0].get('unit', '')}".strip()
      ctx.add_tb(right_x + pad, vy + vh - 118, right_w - 2 * pad, 76, big_v, pt=48.0, col=c.acc, role="kpi", bold=True, ls=1.0, anim_role="visual")


# ======================================================================
# 6. versus_matrix — 2 clean opposing surfaces, ZERO mini-boxes per item
# ======================================================================

def render_versus_matrix(ctx: SlideContext) -> None:
  """High-contrast 2-panel comparison (no boxes around individual bullets!) + central !!morph_focus_dot."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  y0 = _draw_compact_header(ctx, sb, ct.get("eyebrow", ""), ct.get("title", ""))
  gap = 72.0
  pw = (sb.w - gap) / 2.0
  ph = max(360.0, sb.bottom - y0 - 16.0)
  lx, rx = sb.x, sb.x + pw + gap

  # Left panel: calm neutral surface
  ctx.add_rect(lx, y0, pw, ph, fill=c.surf_alt, border=None, rounded=True, corner_radius=0.02, anim_role="item_0", anim_group=0)
  # Right panel: authoritative clean elevated surface with accent top bar (or hero contrast on light bg)
  r_fill = c.acc_soft if not c.is_hero else c.surf
  ctx.add_rect(rx, y0, pw, ph, fill=r_fill, border=None, rounded=True, corner_radius=0.02, anim_role="item_1", anim_group=1)
  ctx.add_rect(rx, y0, pw, 5.0, fill=(c.ink if c.is_hero else c.acc), anim_role="item_1", anim_group=1)

  # Central VS / -> Morph anchor badge
  badge_sz = 64.0
  bx = lx + pw + (gap - badge_sz) * 0.5
  by = y0 + 36.0
  ctx.add_oval(bx, by, badge_sz, badge_sz, fill=(c.ink if c.is_hero else c.acc), border=c.bg, border_pt=3.0, name="!!morph_focus_dot", anim_role="morph_anchor")
  ctx.add_tb(
      bx, by, badge_sz, badge_sz,
      str(ct.get("center_label") or "VS"),
      pt=15.0, col=(c.bg if c.is_hero else c.on_acc), role="kpi", bold=True,
      align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, autofit=False,
      anim_role="morph_anchor",
  )

  def _fill_panel(px0: float, is_right: bool, title: str, badge: str, items: list[dict[str, Any]]) -> None:
    pad = 40.0
    iw = pw - 2 * pad
    # Header row
    b_txt = str(badge or "").strip()
    if b_txt:
      bw = min(216.0, max(124.0, len(b_txt) * 26.0 + 40.0))
      ctx.add_rect(px0 + pw - pad - bw, y0 + 34, bw, 38, fill=(c.acc if is_right and not c.is_hero else c.bg), alpha=(92 if is_right else 80), rounded=True, corner_radius=0.45, anim_role="item_1" if is_right else "item_0")
      ctx.add_tb(px0 + pw - pad - bw, y0 + 34, bw, 38, b_txt, pt=10.5, col=(c.on_acc if is_right and not c.is_hero else c.muted), role="label", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, anim_role="item_1" if is_right else "item_0")
      tw = iw - bw - 16.0
    else:
      tw = iw

    ctx.add_tb(px0 + pad, y0 + 26, tw, 56, title, pt=23.0, col=(c.ink if is_right else c.muted), role="title", bold=True, valign=MSO_ANCHOR.MIDDLE, min_pt=16.0, anim_role="item_1" if is_right else "item_0")
    rule_y = y0 + 96.0
    ctx.add_line(px0 + pad, rule_y, iw, (2.0 if is_right else 1.2), color=(c.acc if is_right and not c.is_hero else c.line), anim_role="item_1" if is_right else "item_0")

    pts = list(items or [])[:4]
    if not pts:
      return
    body_top = rule_y + 18.0
    row_h = (y0 + ph - 26.0 - body_top) / len(pts)
    for ii, it in enumerate(pts):
      ry = body_top + ii * row_h
      if ii > 0:
        ctx.add_line(px0 + pad, ry, iw, 0.65, color=c.line, alpha=65, anim_role=f"item_{ii}", anim_group=ii)
      marker = "✓" if is_right else "—"
      ctx.add_tb(px0 + pad, ry + 14, 42, 48, marker, pt=14.0, col=(c.acc if is_right and not c.is_hero else c.muted), role="kpi", bold=True, valign=MSO_ANCHOR.MIDDLE, autofit=True, anim_role=f"item_{ii}", anim_group=ii)
      ctx.add_tb(px0 + pad + 44, ry + 16, iw - 44, 42, it.get("title", ""), pt=16.5, col=c.ink, role="title", bold=True, ls=1.24, min_pt=13.0, anim_role=f"item_{ii}", anim_group=ii)
      ctx.add_tb(px0 + pad + 44, ry + 58, iw - 44, max(44.0, row_h - 68), it.get("desc", ""), pt=13.5, col=c.muted, role="body", ls=1.48, min_pt=11.0, anim_role=f"item_{ii}", anim_group=ii)

  _fill_panel(lx, False, ct.get("left_title", "传统方案"), ct.get("left_badge", ""), ct.get("left_items", []))
  _fill_panel(rx, True, ct.get("right_title", "革新方案"), ct.get("right_badge", ""), ct.get("right_items", []))


# ======================================================================
# 7. spotlight_steps — Legacy dark full-bleed scene + !!spot_veil/ring
# ======================================================================

def render_spotlight_steps(ctx: SlideContext) -> None:
  """Full-bleed dark photograph with 3 floating cards & feathered !!spot_veil / !!spot_ring."""
  c_dark = ctx.colors_for("dark")
  ct = ctx.content

  ctx.add_rect(0, 0, 1920, 1080, fill=c_dark.bg, anim_role="bg")
  ctx.add_pic_or_placeholder(ct.get("image_path"), 0, 80, 1920, 916, label="全景底图", anim_role="bg")

  coords = [(148, 456, 488, 252), (696, 304, 600, 260), (1144, 628, 620, 248)]
  centers = [(392, 582), (996, 434), (1454, 752)]
  for ci, card in enumerate(list(ct.get("cards", []))[:3]):
    cx0, cy0, cw0, ch0 = coords[ci]
    accent_c = c_dark.sec if ci == 1 else c_dark.acc
    ctx.add_rect(cx0, cy0, cw0, ch0, fill=c_dark.bg, alpha=88, border=c_dark.line, border_pt=0.75, anim_role=f"item_{ci}", anim_group=ci)
    ctx.add_rect(cx0, cy0, 5, ch0, fill=accent_c, anim_role=f"item_{ci}", anim_group=ci)
    ctx.add_tb(cx0 + 30, cy0 + 20, cw0 - 54, 34, card.get("tag", ""), pt=11.5, col=accent_c, role="eyebrow", bold=True, anim_role=f"item_{ci}", anim_group=ci)
    ctx.add_tb(cx0 + 30, cy0 + 58, cw0 - 54, 58, card.get("title", ""), pt=19.0, col=c_dark.ink, role="title", bold=True, ls=1.28, anim_role=f"item_{ci}", anim_group=ci)
    ctx.add_tb(cx0 + 30, cy0 + 122, cw0 - 54, ch0 - 140, card.get("body", ""), pt=13.5, col=c_dark.muted, role="body", ls=1.50, min_pt=11.0, anim_role=f"item_{ci}", anim_group=ci)

  fidx = int(ct.get("focus_index", 0))
  is_full = ct["spotlight_full"] if "spotlight_full" in ct else bool(ctx.spotlight_standalone)
  if not bool(is_full) and 0 <= fidx < 3:
    veil_path = ctx.asset_dir / "spot_veil.png"
    veil = ""
    try:
      import visual_assets  # type: ignore
      veil = visual_assets.render_spotlight_veil(veil_path, c_dark.bg_hx, c_dark.acc_hx)
    except Exception:
      veil = _render_spotlight_veil_fallback(veil_path, c_dark.bg_hx)
    scx, scy = centers[fidx]
    if veil and Path(veil).exists():
      vp = ctx.slide.shapes.add_picture(str(veil), px(scx - 1920), px(scy - 1080), px(3840), px(2160))
      vp.name = "!!spot_veil"
    ctx.add_oval(
        scx - 325, scy - 325, 650, 650,
        fill=None, border=c_dark.acc, border_pt=2.5,
        name="!!spot_ring", anim_role="morph_anchor",
    )

  # Render chrome over top/bottom without repainting the middle photo
  old_c = ctx.colors
  ctx.colors = c_dark
  ctx.c = c_dark
  try:
    sb = _render_chrome(ctx, draw_bg=False)
    if ct.get("eyebrow"):
      ctx.add_tb(sb.x, sb.y + 12, sb.w * 0.72, 30, ct["eyebrow"], pt=11.5, col=c_dark.acc, role="eyebrow", bold=True, anim_role="header")
    if ct.get("art_title"):
      _render_art_or_title(ctx, ct["art_title"], sb.x, sb.y + 44, 420.0, 86, pt=36.0, role="title", valign=MSO_ANCHOR.TOP)
  finally:
    ctx.colors = old_c
    ctx.c = old_c


# ======================================================================
# 8. polaroid_stack — clean_grid (default serious) & angled_archive
# ======================================================================

def render_polaroid_stack(ctx: SlideContext) -> None:
  """Editorial gallery strip (clean_grid) or gently tilted archive cards (angled_archive)."""
  sb = _render_chrome(ctx)
  c = ctx.c
  ct = ctx.content

  title_txt = ct.get("art_title") or ct.get("title") or ""
  y0 = _draw_compact_header(ctx, sb, ct.get("eyebrow", ""), title_txt, ct.get("subtitle", ""), split_legacy=bool(ct.get("art_title")))

  cards = list(ct.get("cards", []))[:5]
  if not cards:
    return
  n = len(cards)

  explicit_style = str(ct.get("style") or "").strip().lower()
  if explicit_style in ("clean_grid", "angled_archive"):
    style = explicit_style
  else:
    style = "clean_grid" if _family_id(ctx) in _SERIOUS_GRID_FAMILIES else "angled_archive"

  if style == "clean_grid":
    # Borderless Swiss/editorial gallery row — zero boxes, zero tilt!
    gap = 32.0 if n <= 4 else 24.0
    cw = (sb.w - gap * (n - 1)) / n
    img_h = min(310.0, (sb.bottom - y0 - 240.0) * 0.62)
    cy = y0 + 28.0
    for ci, card in enumerate(cards):
      cx0 = sb.x + ci * (cw + gap)
      ctx.add_pic_or_placeholder(
          card.get("image_path"), cx0, cy, cw, img_h,
          label=card.get("title", ""), anim_role=f"item_{ci}", anim_group=ci,
      )
      ctx.add_line(cx0, cy + img_h + 18, cw, 1.5, color=(c.acc if ci == 0 else c.line), anim_role=f"item_{ci}", anim_group=ci)
      if card.get("tag"):
        ctx.add_tb(cx0, cy + img_h + 30, cw, 26, card["tag"], pt=10.5, col=c.acc, role="eyebrow", bold=True, anim_role=f"item_{ci}", anim_group=ci)
      ctx.add_tb(cx0, cy + img_h + 58, cw, 54, card.get("title", ""), pt=16.0 if n <= 4 else 14.5, col=c.ink, role="title", bold=True, ls=1.28, min_pt=12.5, anim_role=f"item_{ci}", anim_group=ci)
      desc_y = cy + img_h + 116
      desc_h = max(90.0, sb.bottom - 26.0 - desc_y)
      ctx.add_tb(cx0, desc_y, cw, desc_h, card.get("desc", ""), pt=13.0 if n <= 4 else 12.0, col=c.muted, role="body", ls=1.54, min_pt=10.5, anim_role=f"item_{ci}", anim_group=ci)
    return

  # Angled archive cards (gentle archival tilt, strictly bounded inside safe_box)
  gap = 18.0 if n >= 5 else 28.0
  cw = min(380.0, (sb.w - gap * (n - 1)) / n)
  total_w = cw * n + gap * (n - 1)
  start_x = sb.x + (sb.w - total_w) * 0.5
  rots = [-2.2, 1.8, -1.5, 2.1, -1.8]
  offsets = [24.0, 92.0, 14.0, 92.0, 24.0]
  ch = min(500.0, sb.bottom - y0 - 110.0)
  img_h = min(215.0, ch * 0.44)

  for ci, card in enumerate(cards):
    cx0 = start_x + ci * (cw + gap)
    cy0 = y0 + 18.0 + offsets[ci % len(offsets)] * (0.65 if n <= 3 else 1.0)
    rt = rots[ci % len(rots)]
    ctx.add_rect(cx0, cy0, cw, ch, fill=c.surf, border=c.line, border_pt=1.0, rot=rt, name=f"!!deal_{ci}", anim_role="morph_anchor")
    ctx.add_pic_or_placeholder(card.get("image_path"), cx0 + 16, cy0 + 16, cw - 32, img_h, label=card.get("title", ""), rot=rt, anim_role=f"item_{ci}", anim_group=ci)
    ty = cy0 + img_h + 30
    ctx.add_tb(cx0 + 22, ty, cw - 44, 28, card.get("tag", ""), pt=10.5, col=c.acc, role="eyebrow", bold=True, rot=rt, anim_role=f"item_{ci}", anim_group=ci)
    ctx.add_tb(cx0 + 22, ty + 30, cw - 44, 58, card.get("title", ""), pt=15.0, col=c.ink, role="title", bold=True, ls=1.26, min_pt=12.0, rot=rt, anim_role=f"item_{ci}", anim_group=ci)
    ctx.add_tb(cx0 + 22, ty + 90, cw - 44, max(64.0, ch - (img_h + 132)), card.get("desc", ""), pt=12.0, col=c.muted, role="body", ls=1.50, min_pt=10.5, rot=rt, anim_role=f"item_{ci}", anim_group=ci)
