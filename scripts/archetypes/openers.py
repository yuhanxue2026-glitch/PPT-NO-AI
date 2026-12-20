# -*- coding: utf-8 -*-
"""Cover & chapter divider archetypes (5 layouts) for PPT — No AI v2.0.

Anti-box philosophy: oversized dual-track typography, 35-45% breathing whitespace, single hairline
rules, full-bleed editorial splits, and shared !!morph_* anchors for cinema-grade transitions.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from chrome_styles import _blend_hex, auto_ink_on, render_chrome
from slide_primitives import (
    CANVAS_H,
    CANVAS_W,
    SlideContext,
    _strip_default_shape_style,
    px,
    rgb,
)

PIL_OK = False
try:
  from PIL import Image
  PIL_OK = True
except ImportError:
  pass

_EASTERN_FAMILIES = {"eastern-epigraphy", "eastern-civic"}


def _try_visual_assets() -> Any:
  try:
    import visual_assets  # type: ignore
    return visual_assets
  except Exception:
    return None


def _is_eastern_family(ctx: SlideContext) -> bool:
  fam = str(ctx.template.get("family") or ctx.sdata.get("style_family") or "").strip().lower()
  return fam in _EASTERN_FAMILIES


def _chrome_palette(ctx: SlideContext) -> tuple[str, str, str, str]:
  """Return (ink_hx, muted_hx, line_hx, acc_hx) tuned cleanly for hero vs light/dark surfaces."""
  c = ctx.c
  if c.is_hero:
    return (
        c.ink_hx,
        _blend_hex(c.ink_hx, c.bg_hx, 0.28),
        _blend_hex(c.ink_hx, c.bg_hx, 0.65),
        c.ink_hx,
    )
  return c.ink_hx, c.muted_hx, c.line_hx, c.acc_hx


def _contrast_panel_colors(ctx: SlideContext) -> tuple[str, str, str]:
  """Return (panel_bg_hx, panel_ink_hx, panel_muted_hx) with guaranteed WCAG legibility."""
  c = ctx.c
  if c.is_hero:
    dark_c = ctx.colors_for("dark")
    panel_bg = dark_c.bg_hx if dark_c.bg_hx.upper() != c.bg_hx.upper() else "#141413"
    panel_ink = auto_ink_on(panel_bg, dark_ink="#141413", light_ink="#FAF8F4")
  elif c.is_dark:
    panel_bg = c.acc_hx
    panel_ink = c.on_acc_hx or auto_ink_on(panel_bg)
  else:
    panel_bg = c.ink_hx
    panel_ink = auto_ink_on(panel_bg, dark_ink="#141413", light_ink=c.bg_hx)
  panel_muted = _blend_hex(panel_ink, panel_bg, 0.30)
  return panel_bg, panel_ink, panel_muted


def _add_diagonal_panel(ctx: SlideContext, fill_hx: str, right_side: bool, name: str) -> Any:
  """Draw a crisp native vector diagonal trapezoid via python-pptx FreeformBuilder."""
  if right_side:
    pts = [(1116, 0), (CANVAS_W, 0), (CANVAS_W, CANVAS_H), (904, CANVAS_H)]
  else:
    pts = [(0, 0), (1016, 0), (804, CANVAS_H), (0, CANVAS_H)]
  fb = ctx.slide.shapes.build_freeform(px(pts[0][0]), px(pts[0][1]))
  fb.add_line_segments([(px(x), px(y)) for x, y in pts[1:]], close=True)
  shp = fb.convert_to_shape()
  _strip_default_shape_style(shp)
  shp.fill.solid()
  shp.fill.fore_color.rgb = rgb(fill_hx)
  shp.line.fill.background()
  shp.name = name
  ctx.anim.record(shp, "morph_anchor")
  return shp


def _maybe_art_title(
    ctx: SlideContext,
    title_text: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    pt: float = 36.0,
    ink_hx: str = "",
    sec_hx: str = "",
    anim_role: str = "header",
) -> None:
  """Render eastern calligraphy PNG ONLY for eastern families when editable_titles is False; otherwise native text."""
  txt = str(title_text or "").strip()
  if not txt:
    return
  use_art = _is_eastern_family(ctx) and (not ctx.editable_titles) and PIL_OK
  if use_art:
    va = _try_visual_assets()
    fn = getattr(va, "render_art_title_png", None) if va is not None else None
    if callable(fn):
      try:
        out_p = ctx.asset_dir / f"art_{ctx.slide_num:02d}.png"
        png = fn(
            txt,
            out_p,
            ink_hx or ctx.c.ink_hx,
            sec_hx or ctx.c.sec_hx,
            ctx.typography.get("cjk_display", "STXingkai"),
        )
        if png and Path(png).exists():
          with Image.open(png) as im:
            ar = im.width / max(1, im.height)
          th = min(h, w / max(0.2, ar))
          tw = th * ar
          tx = x + (w - tw) / 2.0 if align == PP_ALIGN.CENTER else (x + w - tw if align == PP_ALIGN.RIGHT else x)
          ty = y + (h - th) / 2.0
          pic = ctx.slide.shapes.add_picture(str(png), px(tx), px(ty), px(tw), px(th))
          cnv = pic._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
          if cnv is not None:
            cnv.set("descr", txt)
          ctx.anim.record(pic, anim_role, group=0, effect_hint="fade")
          return
      except Exception:
        pass

  ctx.add_tb(
      x, y, w, h, txt,
      pt=pt, col=ink_hx or ctx.c.ink_hx,
      role="hero" if pt >= 46 else "serif",
      bold=True, align=align, valign=MSO_ANCHOR.MIDDLE,
      ls=1.18 if pt >= 46 else 1.28, anim_role=anim_role,
  )


def _wordart_palette(ctx: SlideContext, has_photo: bool) -> tuple[str, str, str, str, str, str]:
  """Return (top_hex, bot_hex, outline_hex, ink_hx, muted_hx, acc_hx) for borderless photo + WordArt."""
  ink_hx, muted_hx, line_hx, acc_hx = _chrome_palette(ctx)
  if has_photo:
    warm_tint = _blend_hex("#FFFFFF", ctx.c.acc_hx, 0.16)
    bright_acc = _blend_hex(ctx.c.acc_hx, "#FFFFFF", 0.34)
    return ("#FFFFFF", warm_tint, "#FFFFFF", "#FAF8F4", "#E6E2D8", bright_acc)
  if ctx.c.is_dark or ctx.c.is_hero:
    bot = _blend_hex(ink_hx, acc_hx, 0.22)
    return (ink_hx, bot, ink_hx, ink_hx, muted_hx, acc_hx)
  bot = _blend_hex(ink_hx, acc_hx, 0.28)
  return (ink_hx, bot, acc_hx, ink_hx, muted_hx, acc_hx)


def render_cover_cutout(ctx: SlideContext) -> None:
  """Borderless full-bleed real photo backdrop + 100% editable DrawingML WordArt cover (ZERO boxes)."""
  ct = ctx.content
  img_path = ct.get("image_path") or ct.get("bg_image_path")
  has_photo = ctx.add_photo_backdrop(img_path, scrim_style="cinema_center", name="!!backdrop_photo") if img_path else False
  if not has_photo:
    render_chrome(ctx, bg_img=None, draw_bg=True, force_style="full_bleed_cinema", show_page_num=False)
  _, _, line_hx, _ = _chrome_palette(ctx)
  wa_top, wa_bot, wa_out, ink_hx, muted_hx, acc_hx = _wordart_palette(ctx, has_photo)
  if has_photo:
    line_hx = "#D8D4CC"

  # Subtle bottom edge hairline Morph anchor (10px tall, not a content box)
  panel_hx = acc_hx if has_photo else (_blend_hex(ctx.c.ink_hx, ctx.c.bg_hx, 0.08) if ctx.c.is_hero else acc_hx)
  ctx.add_rect(0, CANVAS_H - 8, CANVAS_W, 8, fill=panel_hx, name="!!morph_hero_panel", anim_role="morph_anchor")

  # Optional borderless typographic vertical seal (strictly ZERO rectangular box border!)
  seal = str(ct.get("seal_text") or "").strip()
  if seal:
    ctx.add_tb(
        1756, 106, 62, 176, "\n".join(list(seal[:4])),
        pt=15.0, col=acc_hx, role="serif", bold=True,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.10,
        anim_role="callout", text_shadow=has_photo,
    )

  # Top restrained eyebrow
  eyebrow = str(ct.get("eyebrow") or "").strip()
  if eyebrow:
    ctx.add_tb(
        220, 206, 1480, 48, eyebrow.upper(),
        pt=12.0, col=acc_hx, role="eyebrow", bold=True,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.2,
        anim_role="header", text_shadow=has_photo,
    )

  # 100% natively editable DrawingML WordArt hero title (zero boxes, never rasterized PNG!)
  hero_title = str(ct.get("hero_title") or "主题汇报").strip()
  ctx.add_wordart_tb(
      140, 278, 1640, 286, hero_title,
      pt=80.0, top_hex=wa_top, bot_hex=wa_bot, outline_hex=wa_out,
      outline_pt=0.7 if has_photo else 0.35,
      align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.16,
      min_pt=40.0, name="wordart_cover_title", anim_role="header",
  )

  # Crisp Morph accent hairline centered beneath main WordArt
  ctx.add_rect(914, 592, 92, 4.5, fill=acc_hx, name="!!morph_accent_bar", anim_role="morph_anchor")

  # Borderless subtitle & quiet tagline floating cleanly over the real photograph
  subtitle = str(ct.get("subtitle") or "").strip()
  if subtitle:
    ctx.add_tb(
        180, 636, 1560, 112, subtitle,
        pt=27.0, col=ink_hx, role="serif", bold=False,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.35,
        anim_role="item_0", text_shadow=has_photo,
    )
  tagline = str(ct.get("tagline") or "").strip()
  if tagline:
    ctx.add_line(660, 816, 600, 0.85, color=line_hx, alpha=70, anim_role="callout")
    ctx.add_tb(
        240, 838, 1440, 64, tagline,
        pt=13.5, col=muted_hx, role="body",
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.45,
        anim_role="callout", text_shadow=has_photo,
    )


def render_cover_editorial_split(ctx: SlideContext) -> None:
  """Full-bleed real photo backdrop + left-aligned editorial editable WordArt (ZERO rectangular boxes)."""
  ct = ctx.content
  img_path = ct.get("image_path") or ct.get("bg_image_path")
  has_photo = ctx.add_photo_backdrop(img_path, scrim_style="cinema_left", name="!!backdrop_photo") if img_path else False
  if not has_photo:
    render_chrome(ctx, bg_img=None, draw_bg=True, force_style="full_bleed_cinema", show_page_num=False)
  _, _, line_hx, _ = _chrome_palette(ctx)
  wa_top, wa_bot, wa_out, ink_hx, muted_hx, acc_hx = _wordart_palette(ctx, has_photo)
  if has_photo:
    line_hx = "#D8D4CC"

  issue_tag = str(ct.get("issue_tag") or ct.get("year_tag") or "").strip()
  pad_x = 104.0
  col_w = 1040.0 if has_photo else 1120.0

  eyebrow = str(ct.get("eyebrow") or "").strip()
  if eyebrow:
    ctx.add_tb(
        pad_x, 98, col_w, 40, eyebrow.upper(),
        pt=11.5, col=acc_hx, role="eyebrow", bold=True,
        valign=MSO_ANCHOR.MIDDLE, anim_role="header", text_shadow=has_photo,
    )

  if issue_tag:
    ctx.add_tb(
        1420, 92, 396, 52, issue_tag.upper(),
        pt=18.0, col=muted_hx, role="mono", bold=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, anim_role="header", text_shadow=has_photo,
    )

  hero_title = str(ct.get("hero_title") or "主题汇报").strip()
  ctx.add_wordart_tb(
      pad_x, 244, col_w, 332, hero_title,
      pt=74.0, top_hex=wa_top, bot_hex=wa_bot, outline_hex=wa_out,
      outline_pt=0.7 if has_photo else 0.35,
      align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.BOTTOM, ls=1.15,
      min_pt=38.0, name="wordart_cover_title", anim_role="header",
  )

  # Shared Morph horizontal accent rule
  ctx.add_rect(pad_x, 608, 108, 5.0, fill=acc_hx, name="!!morph_accent_bar", anim_role="morph_anchor")

  subtitle = str(ct.get("subtitle") or "").strip()
  if subtitle:
    ctx.add_tb(
        pad_x, 646, min(col_w, 920.0), 134, subtitle,
        pt=22.0, col=ink_hx if has_photo else muted_hx, role="serif", bold=False,
        valign=MSO_ANCHOR.TOP, ls=1.45, min_pt=15.0, anim_role="item_0", text_shadow=has_photo,
    )

  meta_line = str(ct.get("meta_line") or ct.get("tagline") or "").strip()
  ctx.add_line(pad_x, 914, 720, 0.85, color=line_hx, alpha=70, anim_role="callout")
  if meta_line:
    ctx.add_tb(
        pad_x, 930, 1200, 56, meta_line,
        pt=12.5, col=muted_hx, role="mono",
        valign=MSO_ANCHOR.MIDDLE, ls=1.35, anim_role="callout", text_shadow=has_photo,
    )


def render_cover_bold_poster(ctx: SlideContext) -> None:
  """Borderless cinema poster cover: full-bleed real photo + massive editable WordArt (ZERO boxes)."""
  ct = ctx.content
  img_path = ct.get("image_path") or ct.get("bg_image_path")
  has_photo = ctx.add_photo_backdrop(img_path, scrim_style="cinema_bottom", name="!!backdrop_photo") if img_path else False
  if not has_photo:
    render_chrome(ctx, bg_img=None, draw_bg=True, force_style="full_bleed_cinema", show_page_num=False)
  _, _, line_hx, _ = _chrome_palette(ctx)
  wa_top, wa_bot, wa_out, ink_hx, muted_hx, acc_hx = _wordart_palette(ctx, has_photo)
  if has_photo:
    line_hx = "#D8D4CC"

  # Top poster bar: kicker on left, crisp tabular year/issue tag on right
  kicker = str(ct.get("kicker") or ct.get("eyebrow") or "").strip()
  year_tag = str(ct.get("year_tag") or ct.get("issue_tag") or "").strip()
  if kicker:
    ctx.add_tb(
        88, 66, 1180, 48, kicker.upper(),
        pt=12.5, col=acc_hx, role="eyebrow", bold=True,
        valign=MSO_ANCHOR.MIDDLE, anim_role="header", text_shadow=has_photo,
    )
  if year_tag:
    ctx.add_tb(
        1420, 56, 412, 60, year_tag,
        pt=28.0, col=ink_hx, role="kpi", bold=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="header", text_shadow=has_photo,
    )
  ctx.add_line(88, 126, 1744, 1.0, color=line_hx, alpha=65, anim_role="chrome")

  # Massive edge-to-edge native editable WordArt headline (zero boxes!)
  hero_title = str(ct.get("hero_title") or "重构叙事").strip()
  title_pt = 86.0 if len(hero_title) <= 14 else (78.0 if len(hero_title) <= 20 else 66.0)
  ctx.add_wordart_tb(
      88, 176, 1744, 448, hero_title,
      pt=title_pt, top_hex=wa_top, bot_hex=wa_bot, outline_hex=wa_out,
      outline_pt=0.75 if has_photo else 0.35,
      align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, ls=1.08,
      min_pt=42.0, name="wordart_cover_title", anim_role="header",
  )

  # Minimal left accent anchor for Morph handoff (thin 6px bar, never a content box)
  ctx.add_rect(88, 686, 118, 6.0, fill=acc_hx, name="!!morph_accent_bar", anim_role="morph_anchor")
  ctx.add_rect(0, CANVAS_H - 8, CANVAS_W, 8, fill=acc_hx, name="!!morph_hero_panel", anim_role="morph_anchor")

  # Borderless bottom-right subtitle & author typography (ZERO backing box!)
  px0, py0, pw0 = 1040.0, 688.0, 792.0
  subtitle = str(ct.get("subtitle") or "").strip()
  author_line = str(ct.get("author_line") or ct.get("meta_line") or ct.get("tagline") or "").strip()
  if subtitle:
    ctx.add_tb(
        px0, py0, pw0, 126, subtitle,
        pt=22.0, col=ink_hx, role="serif", bold=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.TOP, ls=1.38, min_pt=15.0,
        anim_role="item_0", text_shadow=has_photo,
    )
  if author_line:
    ctx.add_line(px0 + 220, py0 + 148, pw0 - 220, 0.85, color=line_hx, alpha=65, anim_role="item_1")
    ctx.add_tb(
        px0, py0 + 164, pw0, 52, author_line,
        pt=13.0, col=muted_hx, role="mono",
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.25,
        anim_role="item_1", text_shadow=has_photo,
    )


def render_section_hero(ctx: SlideContext) -> None:
  """Couture chapter divider: 180-210pt !!morph_sec_num + !!morph_hero_panel band + 0-3 hairline preview points."""
  ct = ctx.content
  render_chrome(ctx, bg_img=ct.get("image_path"), draw_bg=True, force_style="full_bleed_cinema", show_page_num=True)
  ink_hx, muted_hx, line_hx, acc_hx = _chrome_palette(ctx)

  # Left sculptural monolith band (shared !!morph_hero_panel)
  band_w = 660.0
  if ctx.c.is_hero:
    band_bg = _blend_hex(ctx.c.bg_hx, ctx.c.ink_hx, 0.14)
    num_col = ctx.c.ink_hx
  else:
    hero_c = ctx.colors_for("hero")
    band_bg = hero_c.bg_hx if hero_c.bg_hx.upper() != ctx.c.bg_hx.upper() else ctx.c.acc_hx
    num_col = auto_ink_on(band_bg, dark_ink="#141413", light_ink="#FAF8F4")

  ctx.add_rect(0, 0, band_w, CANVAS_H, fill=band_bg, name="!!morph_hero_panel", anim_role="morph_anchor")

  # Monumental 176pt chapter numeral (shared !!morph_sec_num) — sized cleanly inside band_w
  sec_num = str(ct.get("section_num") or ctx.morph.section_num_str or "01").strip()
  num_pt = 172.0 if len(sec_num) <= 2 else (136.0 if len(sec_num) <= 4 else 88.0)
  ctx.add_tb(
      20, 240, band_w - 40, 540, sec_num,
      pt=num_pt, col=num_col, role="kpi", bold=True,
      align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=0.98,
      min_pt=56.0, name="!!morph_sec_num", anim_role="morph_anchor",
  )

  # Right expansive open editorial zone
  rx, rw = 788.0, 1020.0
  eyebrow = str(ct.get("eyebrow") or ctx.sdata.get("section") or "").strip()
  if eyebrow:
    ctx.add_tb(
        rx, 240, rw, 40, eyebrow.upper(),
        pt=11.0, col=acc_hx, role="eyebrow", bold=False,
        valign=MSO_ANCHOR.MIDDLE, anim_role="header",
    )

  ctx.add_rect(rx, 294, 76, 4.5, fill=acc_hx, name="!!morph_accent_bar", anim_role="morph_anchor")

  title = str(ct.get("title") or "核心章节").strip()
  ctx.add_tb(
      rx, 326, rw, 168, title,
      pt=52.0, col=ink_hx, role="hero", bold=True,
      valign=MSO_ANCHOR.TOP, ls=1.18, min_pt=30.0, anim_role="header",
  )

  subtitle = str(ct.get("subtitle") or "").strip()
  if subtitle:
    ctx.add_tb(
        rx, 504, min(rw, 920.0), 124, subtitle,
        pt=18.5, col=muted_hx, role="body",
        valign=MSO_ANCHOR.TOP, ls=1.52, min_pt=13.5, anim_role="item_0",
    )

  # 0-3 preview items separated ONLY by whisper-thin hairlines (anti-box!)
  raw_pts = list(ct.get("preview_points") or [])[:3]
  if raw_pts:
    y0 = 664.0
    step_y = 76.0
    for idx_p, item in enumerate(raw_pts):
      if isinstance(item, dict):
        pt_txt = str(item.get("title") or item.get("text") or item.get("heading") or "").strip()
      else:
        pt_txt = str(item or "").strip()
      if not pt_txt:
        continue
      ry = y0 + idx_p * step_y
      ctx.add_line(rx, ry, rw, 0.75, color=line_hx, alpha=85, anim_role=f"item_{idx_p + 1}")
      ctx.add_tb(
          rx, ry + 14, 64, 48, f"{idx_p + 1:02d}",
          pt=13.0, col=acc_hx, role="mono", bold=True,
          valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role=f"item_{idx_p + 1}",
      )
      ctx.add_tb(
          rx + 74, ry + 14, rw - 74, 48, pt_txt,
          pt=15.5, col=ink_hx, role="body",
          valign=MSO_ANCHOR.MIDDLE, ls=1.32, anim_role=f"item_{idx_p + 1}",
      )
    ctx.add_line(rx, y0 + len(raw_pts) * step_y, rw, 0.75, color=line_hx, alpha=85, anim_role="callout")


def render_wave_bridge(ctx: SlideContext) -> None:
  """Dual-surface pivot bridge (100% backward compatible with v1 wave_bridge + panel/diagonal/minimal variants)."""
  ct = ctx.content
  render_chrome(ctx, bg_img=ct.get("image_path"), draw_bg=True, force_style="full_bleed_cinema", show_page_num=True)

  split_style = str(ct.get("split_style") or "panel").strip().lower()
  if split_style not in ("panel", "diagonal", "minimal"):
    split_style = "panel"
  wave_side = str(ct.get("wave_side") or "right").strip().lower()
  is_panel_right = (wave_side != "left")

  # Partner surface colors for high-contrast day/night transition
  if ctx.c.is_hero:
    cd = ctx.colors_for("light")
  else:
    cd = ctx.colors_for("light" if ctx.c.is_dark else "dark")

  l_ink, l_muted, l_line, l_acc = _chrome_palette(ctx)
  r_ink, r_muted, r_acc = cd.ink_hx, cd.muted_hx, cd.acc_hx

  if split_style == "minimal":
    # Pure open two-column typographic split divided by a razor vertical accent spine
    spine_x = 955.0
    ctx.add_rect(spine_x, 152, 8.0, 776.0, fill=l_acc, name="!!morph_hero_panel", anim_role="morph_anchor")
    p_ink, p_muted, p_acc = l_ink, l_muted, l_acc
    left_x, left_w = 104.0, 760.0
    right_x, right_w = 1056.0, 760.0
    right_align = PP_ALIGN.LEFT
    left_align = PP_ALIGN.LEFT
  elif split_style == "diagonal":
    _add_diagonal_panel(ctx, cd.bg_hx, right_side=is_panel_right, name="!!morph_hero_panel")
    p_ink, p_muted, p_acc = r_ink, r_muted, r_acc
    if is_panel_right:
      left_x, left_w, left_align = 96.0, 760.0, PP_ALIGN.LEFT
      right_x, right_w, right_align = 1136.0, 688.0, PP_ALIGN.RIGHT
    else:
      left_x, left_w, left_align = 1064.0, 760.0, PP_ALIGN.RIGHT
      right_x, right_w, right_align = 96.0, 688.0, PP_ALIGN.LEFT
  else:  # "panel"
    if is_panel_right:
      ctx.add_rect(1032, 0, 888, CANVAS_H, fill=cd.bg_hx, name="!!morph_hero_panel", anim_role="morph_anchor")
      ctx.add_rect(1032, 0, 4.0, CANVAS_H, fill=l_acc, name="!!morph_accent_bar", anim_role="morph_anchor")
      left_x, left_w, left_align = 96.0, 840.0, PP_ALIGN.LEFT
      right_x, right_w, right_align = 1120.0, 704.0, PP_ALIGN.RIGHT
    else:
      ctx.add_rect(0, 0, 888, CANVAS_H, fill=cd.bg_hx, name="!!morph_hero_panel", anim_role="morph_anchor")
      ctx.add_rect(884, 0, 4.0, CANVAS_H, fill=l_acc, name="!!morph_accent_bar", anim_role="morph_anchor")
      left_x, left_w, left_align = 984.0, 840.0, PP_ALIGN.RIGHT
      right_x, right_w, right_align = 96.0, 704.0, PP_ALIGN.LEFT
    p_ink, p_muted, p_acc = r_ink, r_muted, r_acc

  # Left narrative column (outgoing thesis / context)
  left_eyebrow = str(ct.get("left_eyebrow") or "").strip()
  if left_eyebrow:
    ctx.add_tb(
        left_x, 168, left_w, 42, left_eyebrow.upper(),
        pt=11.0, col=l_acc, role="eyebrow", align=left_align, anim_role="header",
    )
  art_title = str(ct.get("art_title") or "").strip()
  if art_title:
    _maybe_art_title(
        ctx, art_title, left_x, 218, min(left_w, 540.0) if left_align == PP_ALIGN.LEFT else left_w, 108,
        align=left_align, pt=36.0, ink_hx=l_ink, sec_hx=ctx.c.sec_hx, anim_role="header",
    )
  left_heading = str(ct.get("left_heading") or "").strip()
  if left_heading:
    ctx.add_tb(
        left_x, 356, left_w, 156, left_heading,
        pt=24.0, col=l_ink, role="serif", bold=True,
        align=left_align, ls=1.36, min_pt=16.0, anim_role="item_0",
    )
  left_body = str(ct.get("left_body") or "").strip()
  if left_body:
    ctx.add_tb(
        left_x, 532, left_w - 40 if left_align == PP_ALIGN.LEFT else left_w, 224, left_body,
        pt=15.5, col=l_muted, role="body",
        align=left_align, ls=1.62, min_pt=12.0, anim_role="item_1",
    )
  bar_x = left_x if left_align == PP_ALIGN.LEFT else (left_x + left_w - 112)
  ctx.add_rect(bar_x, 782, 112, 3.5, fill=l_line if split_style == "minimal" else ctx.c.sec_hx, anim_role="callout")

  # Right/pivot column (incoming chapter / turning point)
  right_eyebrow = str(ct.get("right_eyebrow") or "").strip()
  if right_eyebrow:
    ctx.add_tb(
        right_x, 316, right_w, 44, right_eyebrow.upper(),
        pt=11.0, col=p_acc, role="eyebrow", align=right_align, anim_role="item_1",
    )
  right_title = str(ct.get("right_title") or "").strip()
  if right_title:
    ctx.add_tb(
        right_x, 372, right_w, 168, right_title,
        pt=44.0, col=p_ink, role="hero", bold=True,
        align=right_align, valign=MSO_ANCHOR.MIDDLE, ls=1.16, min_pt=26.0, anim_role="item_2",
    )
  right_body = str(ct.get("right_body") or "").strip()
  if right_body:
    ctx.add_tb(
        right_x, 560, right_w, 180, right_body,
        pt=15.5, col=p_muted, role="body",
        align=right_align, ls=1.58, min_pt=12.0, anim_role="callout",
    )
