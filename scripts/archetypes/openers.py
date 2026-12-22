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
  """Maximalist chapter divider: giant bleeding WordArt !!morph_sec_num + organic color washes + WordArt title (zero harsh slabs in rich mode!)."""
  ct = ctx.content
  render_chrome(ctx, bg_img=ct.get("image_path"), draw_bg=True, force_style="full_bleed_cinema", show_page_num=True)
  ink_hx, muted_hx, line_hx, acc_hx = _chrome_palette(ctx)
  pals = ctx.pop_palette()
  p0, p1, p2, p3 = pals[0], pals[1], pals[2], pals[3]

  # Left sculptural monolith anchor: full slab only in minimal mode; vibrant overlapping organic washes + giant tilted WordArt in rich mode!
  band_w = 660.0
  if ctx.c.is_hero:
    band_bg = _blend_hex(ctx.c.bg_hx, ctx.c.ink_hx, 0.14)
    num_col = ctx.c.ink_hx
  else:
    hero_c = ctx.colors_for("hero")
    band_bg = hero_c.bg_hx if hero_c.bg_hx.upper() != ctx.c.bg_hx.upper() else ctx.c.acc_hx
    num_col = auto_ink_on(band_bg, dark_ink="#141413", light_ink="#FAF8F4")

  if ctx.is_rich():
    # Bold bleeding organic circle washes instead of a stiff rectangular block!
    ctx.add_organic_wash(-180, -120, 960, 1280, band_bg, alpha=92 if not ctx.c.is_hero else 34, name="!!morph_hero_panel", anim_role="morph_anchor")
    ctx.add_organic_wash(180, 560, 580, 580, p2, alpha=24, anim_role="bg")
    ctx.add_organic_wash(420, -160, 420, 420, p3, alpha=22, anim_role="bg")
    ctx.add_highlight_strip(60, 910, 480, 14, color=p2, alpha=58, rot=-5.0, anim_role="bg")
  else:
    ctx.add_rect(0, 0, band_w, CANVAS_H, fill=band_bg, name="!!morph_hero_panel", anim_role="morph_anchor")

  # Monumental editable WordArt chapter numeral (shared !!morph_sec_num)
  sec_num = str(ct.get("section_num") or ctx.morph.section_num_str or "01").strip()
  num_pt = 216.0 if (ctx.is_rich() and len(sec_num) <= 2) else (172.0 if len(sec_num) <= 2 else (136.0 if len(sec_num) <= 4 else 88.0))
  wa_num_bot = _blend_hex(num_col, p2, 0.30) if ctx.is_rich() else num_col
  ctx.add_wordart_tb(
      -20 if ctx.is_rich() else 20, 210, 720 if ctx.is_rich() else band_w - 40, 620, sec_num,
      pt=num_pt, top_hex=num_col, bot_hex=wa_num_bot, outline_hex=num_col,
      outline_pt=0.75 if ctx.is_rich() else 0.3,
      align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=0.96,
      min_pt=56.0, rot=(-4.5 if ctx.is_rich() else 0.0),
      style_variant="kpi_hero", name="!!morph_sec_num", anim_role="morph_anchor",
  )

  # Right tight full-canvas editorial zone (larger title, less dead margin!)
  rx, rw = 740.0 if ctx.is_rich() else 788.0, 1110.0 if ctx.is_rich() else 1020.0
  eyebrow = str(ct.get("eyebrow") or ctx.sdata.get("section") or "").strip()
  if eyebrow:
    ctx.add_stamp_tag(
        rx, 158 if ctx.is_rich() else 240, rw, 52, eyebrow.upper(),
        color=(ink_hx if ctx.c.is_hero else p0), rot=(-1.8 if ctx.is_rich() else 0.0),
        pt=13.0 if ctx.is_rich() else 11.0, anim_role="header",
    )

  ctx.add_rect(rx, 232 if ctx.is_rich() else 294, 128 if ctx.is_rich() else 76, 6.0 if ctx.is_rich() else 4.5, fill=acc_hx, name="!!morph_accent_bar", anim_role="morph_anchor")

  title = str(ct.get("title") or "核心章节").strip()
  ctx.add_art_heading(
      rx, 260 if ctx.is_rich() else 326, rw, 210 if ctx.is_rich() else 168, title,
      pt=64.0 if ctx.is_rich() else 52.0, col_hex=ink_hx, accent_hex=(p2 if ctx.c.is_hero else p1),
      role="hero", style_variant="hero",
      valign=MSO_ANCHOR.TOP, ls=1.14, min_pt=32.0, anim_role="header",
  )

  subtitle = str(ct.get("subtitle") or "").strip()
  if subtitle:
    ctx.add_tb(
        rx, 482 if ctx.is_rich() else 504, min(rw, 1020.0), 146 if ctx.is_rich() else 124, subtitle,
        pt=22.0 if ctx.is_rich() else 18.5, col=muted_hx, role="body",
        valign=MSO_ANCHOR.TOP, ls=1.48, min_pt=14.0, anim_role="item_0",
    )

  # 0-3 preview items with colorful WordArt numbers & angled highlight accents (zero boxes!)
  raw_pts = list(ct.get("preview_points") or [])[:3]
  if raw_pts:
    y0 = 656.0 if ctx.is_rich() else 664.0
    step_y = 92.0 if ctx.is_rich() else 76.0
    for idx_p, item in enumerate(raw_pts):
      if isinstance(item, dict):
        pt_txt = str(item.get("title") or item.get("text") or item.get("heading") or "").strip()
      else:
        pt_txt = str(item or "").strip()
      if not pt_txt:
        continue
      ry = y0 + idx_p * step_y
      item_col = ink_hx if ctx.c.is_hero else pals[idx_p % len(pals)]
      ctx.add_line(rx, ry, rw, 1.0, color=line_hx, alpha=70, anim_role=f"item_{idx_p + 1}")
      ctx.add_art_heading(
          rx, ry + 10, 86, 68, f"{idx_p + 1:02d}",
          pt=30.0 if ctx.is_rich() else 15.0, col_hex=item_col, style_variant="kpi",
          valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role=f"item_{idx_p + 1}",
      )
      ctx.add_tb(
          rx + 96 if ctx.is_rich() else rx + 74, ry + 14, rw - 96, 60, pt_txt,
          pt=19.0 if ctx.is_rich() else 15.5, col=ink_hx, role="body", bold=ctx.is_rich(),
          valign=MSO_ANCHOR.MIDDLE, ls=1.30, anim_role=f"item_{idx_p + 1}",
      )
    ctx.add_line(rx, y0 + len(raw_pts) * step_y, rw, 1.0, color=line_hx, alpha=70, anim_role="callout")


def render_wave_bridge(ctx: SlideContext) -> None:
  """Dual-surface pivot bridge: expressive overlapping washes + WordArt on both sides (zero harsh slab boxes in rich mode!)."""
  ct = ctx.content
  render_chrome(ctx, bg_img=ct.get("image_path"), draw_bg=True, force_style="full_bleed_cinema", show_page_num=True)
  pals = ctx.pop_palette()

  split_style = str(ct.get("split_style") or "panel").strip().lower()
  if split_style not in ("panel", "diagonal", "minimal"):
    split_style = "panel"
  wave_side = str(ct.get("wave_side") or "right").strip().lower()
  is_panel_right = (wave_side != "left")

  if ctx.c.is_hero:
    cd = ctx.colors_for("light")
  else:
    cd = ctx.colors_for("light" if ctx.c.is_dark else "dark")

  l_ink, l_muted, l_line, l_acc = _chrome_palette(ctx)
  r_ink, r_muted, r_acc = cd.ink_hx, cd.muted_hx, cd.acc_hx

  if ctx.is_rich():
    # Bold diagonal/circular organic contrast sweep — zero stiff rectangular split boxes!
    if is_panel_right:
      _add_diagonal_panel(ctx, cd.bg_hx, right_side=True, name="!!morph_hero_panel")
      ctx.add_organic_wash(1220, -140, 760, 760, pals[2], alpha=16, anim_role="bg")
      ctx.add_highlight_strip(884, 180, 14, 720, color=l_acc, alpha=58, rot=9.0, name="!!morph_accent_bar", anim_role="morph_anchor")
      left_x, left_w, left_align = 64.0, 810.0, PP_ALIGN.LEFT
      right_x, right_w, right_align = 1090.0, 760.0, PP_ALIGN.RIGHT
    else:
      _add_diagonal_panel(ctx, cd.bg_hx, right_side=False, name="!!morph_hero_panel")
      ctx.add_organic_wash(-120, 420, 760, 760, pals[2], alpha=16, anim_role="bg")
      ctx.add_highlight_strip(960, 180, 14, 720, color=l_acc, alpha=58, rot=-9.0, name="!!morph_accent_bar", anim_role="morph_anchor")
      left_x, left_w, left_align = 1046.0, 810.0, PP_ALIGN.RIGHT
      right_x, right_w, right_align = 64.0, 760.0, PP_ALIGN.LEFT
    p_ink, p_muted, p_acc = r_ink, r_muted, r_acc
  elif split_style == "minimal":
    spine_x = 955.0
    ctx.add_rect(spine_x, 152, 8.0, 776.0, fill=l_acc, name="!!morph_hero_panel", anim_role="morph_anchor")
    p_ink, p_muted, p_acc = l_ink, l_muted, l_acc
    left_x, left_w, left_align = 104.0, 760.0, PP_ALIGN.LEFT
    right_x, right_w, right_align = 1056.0, 760.0, PP_ALIGN.LEFT
  elif split_style == "diagonal":
    _add_diagonal_panel(ctx, cd.bg_hx, right_side=is_panel_right, name="!!morph_hero_panel")
    p_ink, p_muted, p_acc = r_ink, r_muted, r_acc
    if is_panel_right:
      left_x, left_w, left_align = 96.0, 760.0, PP_ALIGN.LEFT
      right_x, right_w, right_align = 1136.0, 688.0, PP_ALIGN.RIGHT
    else:
      left_x, left_w, left_align = 1064.0, 760.0, PP_ALIGN.RIGHT
      right_x, right_w, right_align = 96.0, 688.0, PP_ALIGN.LEFT
  else:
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

  # Left narrative column — bold WordArt art_title + larger fuller copy
  left_eyebrow = str(ct.get("left_eyebrow") or "").strip()
  if left_eyebrow:
    ctx.add_stamp_tag(
        left_x, 120 if ctx.is_rich() else 168, left_w, 52, left_eyebrow.upper(),
        color=l_acc, rot=(-2.0 if left_align == PP_ALIGN.LEFT else 2.0),
        pt=13.0 if ctx.is_rich() else 11.0, align=left_align, anim_role="header",
    )
  art_title = str(ct.get("art_title") or "").strip()
  if art_title:
    ctx.add_art_heading(
        left_x, 186 if ctx.is_rich() else 218, left_w, 134 if ctx.is_rich() else 108, art_title,
        pt=56.0 if ctx.is_rich() else 36.0, col_hex=l_ink, accent_hex=pals[0],
        style_variant="hero", align=left_align, ls=1.12, min_pt=28.0, anim_role="header",
    )
  left_heading = str(ct.get("left_heading") or "").strip()
  if left_heading:
    ctx.add_tb(
        left_x, 344 if ctx.is_rich() else 356, left_w, 176 if ctx.is_rich() else 156, left_heading,
        pt=29.0 if ctx.is_rich() else 24.0, col=l_ink, role="serif", bold=True,
        align=left_align, ls=1.32, min_pt=18.0, anim_role="item_0",
    )
  left_body = str(ct.get("left_body") or "").strip()
  if left_body:
    ctx.add_tb(
        left_x, 540 if ctx.is_rich() else 532, left_w - 24 if left_align == PP_ALIGN.LEFT else left_w, 250 if ctx.is_rich() else 224, left_body,
        pt=18.0 if ctx.is_rich() else 15.5, col=l_muted, role="body",
        align=left_align, ls=1.56, min_pt=13.0, anim_role="item_1",
    )
  bar_x = left_x if left_align == PP_ALIGN.LEFT else (left_x + left_w - 136)
  ctx.add_highlight_strip(bar_x, 822 if ctx.is_rich() else 782, 136, 10, color=l_acc, alpha=68, rot=-1.5, anim_role="callout")

  # Right/pivot column — massive WordArt right_title!
  right_eyebrow = str(ct.get("right_eyebrow") or "").strip()
  if right_eyebrow:
    ctx.add_stamp_tag(
        right_x, 254 if ctx.is_rich() else 316, right_w, 52, right_eyebrow.upper(),
        color=p_acc, rot=(2.0 if right_align == PP_ALIGN.RIGHT else -2.0),
        pt=13.0 if ctx.is_rich() else 11.0, align=right_align, anim_role="item_1",
    )
  right_title = str(ct.get("right_title") or "").strip()
  if right_title:
    ctx.add_art_heading(
        right_x, 326 if ctx.is_rich() else 372, right_w, 210 if ctx.is_rich() else 168, right_title,
        pt=62.0 if ctx.is_rich() else 44.0, col_hex=p_ink, accent_hex=p_acc,
        style_variant="hero", align=right_align, valign=MSO_ANCHOR.MIDDLE,
        ls=1.12, min_pt=30.0, anim_role="item_2",
    )
  right_body = str(ct.get("right_body") or "").strip()
  if right_body:
    ctx.add_tb(
        right_x, 558 if ctx.is_rich() else 560, right_w, 220 if ctx.is_rich() else 180, right_body,
        pt=18.5 if ctx.is_rich() else 15.5, col=p_muted, role="body",
        align=right_align, ls=1.54, min_pt=13.0, anim_role="callout",
    )
