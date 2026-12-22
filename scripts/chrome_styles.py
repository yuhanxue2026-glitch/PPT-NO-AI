# -*- coding: utf-8 -*-
"""Differentiated 6-style page Chrome engine & unified SafeBox geometry for PPT — No AI v2.0.

Eliminates cookie-cutter top-dot-and-two-lines repetition across decks while keeping the shared
core safe region ([104, 1832] x [86, 988]) strictly overlap-free across all 28 archetypes.
"""

from __future__ import annotations

import inspect
from pathlib import Path
from typing import Any

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from slide_primitives import (
    CANVAS_H,
    CANVAS_W,
    SafeBox,
    SlideContext,
    cover_crop_pil,
    hex_to_tuple,
    px,
    resolve_and_downsample_image,
    rgb,
    tuple_to_hex,
)

PIL_OK = False
try:
  from PIL import Image
  PIL_OK = True
except ImportError:
  pass

CHROME_STYLES: tuple[str, ...] = (
    "editorial_minimal",
    "swiss_index",
    "vertical_rail",
    "bottom_ticker",
    "museum_placard",
    "full_bleed_cinema",
)

# Minimal (master) wide-margin SafeBoxes
SAFE_BOXES: dict[str, SafeBox] = {
    "editorial_minimal": SafeBox(88.0, 68.0, 1744.0, 938.0),
    "swiss_index": SafeBox(88.0, 86.0, 1744.0, 916.0),
    "vertical_rail": SafeBox(104.0, 60.0, 1736.0, 950.0),
    "bottom_ticker": SafeBox(88.0, 56.0, 1744.0, 932.0),
    "museum_placard": SafeBox(88.0, 80.0, 1744.0, 920.0),
    "full_bleed_cinema": SafeBox(88.0, 64.0, 1744.0, 952.0),
}

# Human-craft RICH tight SafeBoxes (default: minimize dead whitespace, fill 90-95% of canvas!)
RICH_SAFE_BOXES: dict[str, SafeBox] = {
    "editorial_minimal": SafeBox(44.0, 52.0, 1832.0, 962.0),
    "swiss_index": SafeBox(44.0, 66.0, 1832.0, 944.0),
    "vertical_rail": SafeBox(74.0, 38.0, 1806.0, 980.0),
    "bottom_ticker": SafeBox(44.0, 38.0, 1832.0, 960.0),
    "museum_placard": SafeBox(48.0, 50.0, 1824.0, 956.0),
    "full_bleed_cinema": SafeBox(44.0, 38.0, 1832.0, 984.0),
}

# Restraint textures safe to auto-render (cheap mesh blobs & heavy grids are deliberately excluded)
_ALLOWED_SUBTLE_TEXTURES = {
    "paper_fiber",
    "xuan_paper",
    "xuan-paper",
    "film_grain",
    "fine_grain",
    "linen",
    "stone",
    "micro_grain",
    "warm_paper",
}

_CHROME_ALIASES: dict[str, str] = {
    "editorial": "editorial_minimal",
    "minimal": "editorial_minimal",
    "magazine": "editorial_minimal",
    "swiss": "swiss_index",
    "index": "swiss_index",
    "academic": "swiss_index",
    "rail": "vertical_rail",
    "vertical": "vertical_rail",
    "eastern": "vertical_rail",
    "ticker": "bottom_ticker",
    "bottom": "bottom_ticker",
    "keynote": "bottom_ticker",
    "museum": "museum_placard",
    "placard": "museum_placard",
    "gallery": "museum_placard",
    "cinema": "full_bleed_cinema",
    "full_bleed": "full_bleed_cinema",
    "bleed": "full_bleed_cinema",
    "none": "full_bleed_cinema",
}


def normalize_chrome_style(style: str | None, fallback: str = "editorial_minimal") -> str:
  """Normalize chrome style identifier with safe alias resolution."""
  raw = str(style or "").strip().lower()
  if not raw or raw == "auto":
    return fallback if fallback in CHROME_STYLES else "editorial_minimal"
  if raw in CHROME_STYLES:
    return raw
  if raw in _CHROME_ALIASES:
    return _CHROME_ALIASES[raw]
  return fallback if fallback in CHROME_STYLES else "editorial_minimal"


def get_safe_box(chrome_style: str, density: str = "rich") -> SafeBox:
  """Return the exact SafeBox coordinates reserved by the requested chrome style & density."""
  canon = normalize_chrome_style(chrome_style)
  table = RICH_SAFE_BOXES if str(density or "rich").strip().lower() == "rich" else SAFE_BOXES
  sb = table[canon]
  return SafeBox(sb.x, sb.y, sb.w, sb.h)


def layout_box(safe_box: SafeBox, nx: float, ny: float, nw: float, nh: float) -> tuple[float, float, float, float]:
  """Map normalized coordinates (0..1) inside a SafeBox to absolute 1920x1080 canvas pixels."""
  return (
      safe_box.x + safe_box.w * float(nx),
      safe_box.y + safe_box.h * float(ny),
      safe_box.w * float(nw),
      safe_box.h * float(nh),
  )


def _blend_hex(hex_a: str, hex_b: str, t: float) -> str:
  a = hex_to_tuple(hex_a)
  b = hex_to_tuple(hex_b)
  tt = max(0.0, min(1.0, float(t)))
  return tuple_to_hex((
      int(round(a[0] + (b[0] - a[0]) * tt)),
      int(round(a[1] + (b[1] - a[1]) * tt)),
      int(round(a[2] + (b[2] - a[2]) * tt)),
  ))


def _relative_luminance(hx: str) -> float:
  r, g, b = hex_to_tuple(hx)
  def _lin(ch: int) -> float:
    u = ch / 255.0
    return u / 12.92 if u <= 0.03928 else ((u + 0.055) / 1.055) ** 2.4
  return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def auto_ink_on(bg_hx: str, dark_ink: str = "#141413", light_ink: str = "#FAF8F4") -> str:
  """Pick the highest-contrast readable ink on any solid fill (WCAG relative luminance)."""
  lum = _relative_luminance(bg_hx)
  c_dark = (max(lum, _relative_luminance(dark_ink)) + 0.05) / (min(lum, _relative_luminance(dark_ink)) + 0.05)
  c_light = (max(lum, _relative_luminance(light_ink)) + 0.05) / (min(lum, _relative_luminance(light_ink)) + 0.05)
  return light_ink if c_light >= c_dark else dark_ink


def _try_import_visual_assets() -> Any:
  try:
    import visual_assets  # type: ignore
    return visual_assets
  except Exception:
    return None


def _render_veiled_bg_fallback(image_path: str, out_path: Path, bg_hex: str, is_dark: bool, is_hero: bool) -> str:
  """Clean zero-blob fallback cover-crop veil when visual_assets is unavailable."""
  if not PIL_OK or not image_path or not Path(image_path).exists():
    return ""
  try:
    r, g, b = hex_to_tuple(bg_hex)
    with Image.open(image_path) as src:
      fitted = cover_crop_pil(src.convert("RGBA"), int(CANVAS_W), int(CANVAS_H))
    veil_alpha = 232 if is_hero else (228 if is_dark else 222)
    veil = Image.new("RGBA", (int(CANVAS_W), int(CANVAS_H)), (r, g, b, veil_alpha))
    comp = Image.alpha_composite(fitted, veil).convert("RGB")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    comp.save(out_path, "JPEG", quality=88, optimize=True)
    return str(out_path)
  except Exception:
    return ""


def _draw_background(ctx: SlideContext, bg_img: str | None, draw_bg: bool, style: str) -> None:
  c = ctx.c
  if not draw_bg:
    # For spotlight_steps layers: mask only the minimal chrome strips to preserve the full-bleed stage
    if style == "editorial_minimal":
      ctx.add_rect(0, 0, CANVAS_W, 60, fill=c.bg, anim_role="chrome")
      ctx.add_rect(0, 1018, CANVAS_W, 62, fill=c.bg, anim_role="chrome")
    elif style == "swiss_index":
      ctx.add_rect(0, 0, CANVAS_W, 74, fill=c.bg, anim_role="chrome")
      ctx.add_rect(0, 1014, CANVAS_W, 66, fill=c.bg, anim_role="chrome")
    elif style == "vertical_rail":
      ctx.add_rect(0, 0, 58, CANVAS_H, fill=c.bg, anim_role="chrome")
      ctx.add_rect(0, 1022, CANVAS_W, 58, fill=c.bg, anim_role="chrome")
    elif style == "bottom_ticker":
      ctx.add_rect(0, 1004, CANVAS_W, 76, fill=c.bg, anim_role="chrome")
    elif style == "museum_placard":
      ctx.add_rect(0, 0, CANVAS_W, 36, fill=c.bg, anim_role="chrome")
      ctx.add_rect(0, 1044, CANVAS_W, 36, fill=c.bg, anim_role="chrome")
      ctx.add_rect(0, 0, 36, CANVAS_H, fill=c.bg, anim_role="chrome")
      ctx.add_rect(1884, 0, 36, CANVAS_H, fill=c.bg, anim_role="chrome")
    return

  norm_bg = resolve_and_downsample_image(
      bg_img,
      ctx.asset_dir,
      bp_dir=ctx.bp_dir,
      max_dim=1920,
      quality=86,
      stats_sink=ctx.downsample_stats,
  ) if bg_img else None

  raw_texture = str(ctx.template.get("bg_texture") or "").strip().lower()
  use_texture = raw_texture in _ALLOWED_SUBTLE_TEXTURES
  made_bg = ""

  if norm_bg or use_texture:
    out_bg = ctx.asset_dir / f"bg_{ctx.slide_num:02d}_{c.mode}.jpg"
    va = _try_import_visual_assets()
    fn = getattr(va, "render_bg_atmosphere", None) if va is not None else None
    if callable(fn):
      try:
        sig = inspect.signature(fn)
        params = sig.parameters
        kwargs: dict[str, Any] = {}
        # Adapt flexibly across v2 visual_assets signatures
        if "image_path" in params:
          kwargs["image_path"] = norm_bg
        if "out_path" in params:
          kwargs["out_path"] = out_bg
        if "bg_hex" in params:
          kwargs["bg_hex"] = c.bg_hx
        if "is_dark" in params:
          kwargs["is_dark"] = c.is_dark
        if "is_hero" in params:
          kwargs["is_hero"] = c.is_hero
        if "mesh_aura" in params:
          kwargs["mesh_aura"] = False
        if "film_grain" in params:
          kwargs["film_grain"] = raw_texture in ("film_grain", "fine_grain", "micro_grain")
        if "acc_hex" in params:
          kwargs["acc_hex"] = c.acc_hx
        if "sec_hex" in params:
          kwargs["sec_hex"] = c.sec_hx
        if "texture" in params:
          kwargs["texture"] = raw_texture if use_texture else "solid"
        elif "art_style" in params and use_texture:
          kwargs["art_style"] = raw_texture
        if "active_effects" in params:
          # Pass through only restrained effects; never trigger blurred blobs
          safe_effs = ctx.active_effects - {
              "06-fluid-mesh-gradient",
              "08-impressionist-bokeh",
              "14-watercolor-wash",
          }
          kwargs["active_effects"] = safe_effs
        if kwargs:
          made_bg = str(fn(**kwargs) or "")
      except Exception:
        made_bg = ""

    if not made_bg and norm_bg:
      made_bg = _render_veiled_bg_fallback(norm_bg, out_bg, c.bg_hx, c.is_dark, c.is_hero)

  if made_bg and Path(made_bg).exists():
    pic = ctx.slide.shapes.add_picture(made_bg, px(0), px(0), px(CANVAS_W), px(CANVAS_H))
    pic.name = "bg_canvas"
  else:
    ctx.add_rect(0, 0, CANVAS_W, CANVAS_H, fill=c.bg, name="bg_canvas", anim_role="bg")


def _progress_ratio(ctx: SlideContext) -> float:
  if ctx.total <= 1:
    return 1.0
  return max(0.0, min(1.0, (ctx.slide_num - 1) / float(ctx.total - 1)))


def _chrome_text_colors(ctx: SlideContext) -> tuple[str, str, str, str]:
  """Return (fg_primary, fg_muted, line_hx, accent_hx) guaranteed legible on hero/dark/light."""
  c = ctx.c
  if c.is_hero:
    fg = c.ink_hx
    muted = _blend_hex(c.ink_hx, c.bg_hx, 0.30)
    line_hx = _blend_hex(c.ink_hx, c.bg_hx, 0.68)
    acc_hx = c.ink_hx
    return fg, muted, line_hx, acc_hx
  return c.ink_hx, c.muted_hx, c.line_hx, c.acc_hx


def _render_editorial_minimal(ctx: SlideContext, sec_txt: str, foot: str, show_page_num: bool) -> None:
  pg = ctx.slide_num
  fg, muted, line_hx, _ = _chrome_text_colors(ctx)
  # NO top line, NO colored dot! Restrained top-left eyebrow only.
  if sec_txt:
    ctx.add_tb(
        88, 22, 1280, 32, sec_txt.upper(),
        pt=9.5, col=muted, role="eyebrow", bold=False,
        valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
    )
  # Hairline bottom rule (0.75px) + serene footnote + italic serif numeral
  ctx.add_line(88, 1018, 1744, 0.75, color=line_hx, alpha=92, anim_role="chrome")
  if foot:
    ctx.add_tb(
        88, 1026, 1520, 36, foot,
        pt=9.0, col=muted, role="body",
        valign=MSO_ANCHOR.MIDDLE, ls=1.1, anim_role="chrome", autofit=False,
    )
  if show_page_num:
    ctx.add_tb(
        1712, 1022, 120, 42, f"{pg:02d}",
        pt=13.5, col=fg, role="serif", italic=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )


def _render_swiss_index(ctx: SlideContext, sec_txt: str, foot: str, show_page_num: bool) -> None:
  pg, total = ctx.slide_num, max(1, ctx.total)
  fg, muted, line_hx, acc_hx = _chrome_text_colors(ctx)
  badge_bg = fg if ctx.c.is_hero else acc_hx
  badge_fg = ctx.c.bg_hx if ctx.c.is_hero else ctx.c.on_acc_hx
  sec_num = ctx.morph.section_num_str or f"{max(1, ctx.morph.section_index):02d}"

  # Solid top-left index badge (borderless WordArt numeral + highlight slash in rich mode!)
  if show_page_num:
    if ctx.is_rich():
      ctx.add_highlight_strip(84, 38, 56, 10, color=badge_bg, alpha=52, rot=-3.0, anim_role="chrome")
      ctx.add_tb(
          80, 18, 64, 40, f"{pg:02d}",
          pt=14.0, col=badge_bg, role="kpi", bold=True,
          align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
          anim_role="chrome", autofit=False,
      )
      txt_x = 156
    else:
      ctx.add_rect(88, 22, 48, 34, fill=badge_bg, anim_role="chrome")
      ctx.add_tb(
          88, 22, 48, 34, f"{pg:02d}",
          pt=11.0, col=badge_fg, role="mono", bold=True,
          align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
          anim_role="chrome", autofit=False,
      )
      txt_x = 152
  else:
    txt_x = 88

  path_label = f"{sec_num}  /  {sec_txt.upper()}" if sec_txt else f"SECTION {sec_num}"
  ctx.add_tb(
      txt_x, 22, 1180, 34, path_label,
      pt=9.5, col=muted, role="mono", bold=False,
      valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
  )
  deck_tag = str(ctx.sdata.get("deck_tag") or "").strip()
  right_label = deck_tag.upper() if deck_tag else f"{pg:02d} — {total:02d}"
  if show_page_num or deck_tag:
    ctx.add_tb(
        1490, 22, 342, 34, right_label,
        pt=9.0, col=muted, role="mono",
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )

  # Top ultra-thin dual-track progress ruler
  ctx.add_line(88, 67, 1744, 0.9, color=line_hx, anim_role="chrome")
  prog_w = max(36.0, 1744.0 * (pg / float(total)))
  ctx.add_line(88, 66, prog_w, 2.2, color=acc_hx, name="!!morph_progress_bar", anim_role="morph_anchor")
  ctx.add_line(88, 72, 1744, 0.6, color=line_hx, alpha=52, anim_role="chrome")
  # Precision quartile ruler ticks
  if total >= 4:
    for q in (0.25, 0.5, 0.75):
      ctx.add_line(88 + 1744.0 * q, 64, 1.0, 9.0, color=line_hx, alpha=82, anim_role="chrome")

  # Bottom dual-column footer
  ctx.add_line(88, 1016, 1744, 0.75, color=line_hx, anim_role="chrome")
  if foot:
    ctx.add_tb(
        88, 1024, 1260, 36, foot,
        pt=8.8, col=muted, role="mono",
        valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
    )
  if show_page_num:
    ctx.add_tb(
        1512, 1024, 320, 36, f"SLIDE {pg:02d}",
        pt=8.8, col=fg, role="mono", bold=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )


def _render_vertical_rail(ctx: SlideContext, sec_txt: str, foot: str, show_page_num: bool) -> None:
  pg, total = ctx.slide_num, max(1, ctx.total)
  c = ctx.c
  fg, muted, line_hx, acc_hx = _chrome_text_colors(ctx)

  # Full-height 58px left architectural rail (top canvas completely freed!)
  rail_fill = _blend_hex(c.bg_hx, c.ink_hx, 0.14) if c.is_hero else c.surf_alt_hx
  ctx.add_rect(0, 0, 58, CANVAS_H, fill=rail_fill, anim_role="chrome")
  ctx.add_line(58, 0, 0.9, CANVAS_H, color=line_hx, alpha=88, anim_role="chrome")

  # Delicate vertical progression ticks along the rail
  track_top = 110.0
  track_h = 840.0
  steps = min(max(total, 2), 16)
  for k in range(steps):
    ty = track_top + (track_h * k / float(max(1, steps - 1)))
    ctx.add_line(20, ty, 18, 0.8, color=line_hx, alpha=70, anim_role="chrome")

  # Sliding Morph indicator block (smooth vertical travel across slides!)
  ind_h = max(48.0, min(92.0, track_h / max(3.0, float(total)) * 1.15))
  ratio = _progress_ratio(ctx)
  ind_y = track_top + (track_h - ind_h) * ratio
  ind_col = fg if c.is_hero else acc_hx
  ctx.add_rect(
      0, ind_y, 58, ind_h,
      fill=ind_col, name="!!morph_rail_indicator", anim_role="morph_anchor",
  )

  # Crisp page numeral anchored calmly at bottom of rail
  if show_page_num:
    ctx.add_tb(
        0, 1008, 58, 52, f"{pg:02d}",
        pt=11.5, col=fg, role="kpi", bold=True,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )

  # Discreet bottom-line metadata only (top remains completely open)
  ctx.add_line(104, 1024, 1736, 0.7, color=line_hx, alpha=65, anim_role="chrome")
  bottom_parts = [p for p in (sec_txt, foot) if p]
  if bottom_parts:
    ctx.add_tb(
        104, 1030, 1520, 34, "   ·   ".join(bottom_parts),
        pt=9.0, col=muted, role="body",
        valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
    )
  if show_page_num:
    ctx.add_tb(
        1690, 1030, 150, 34, f"{pg:02d} / {total:02d}",
        pt=9.0, col=muted, role="mono",
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )


def _render_bottom_ticker(ctx: SlideContext, sec_txt: str, foot: str, show_page_num: bool) -> None:
  pg, total = ctx.slide_num, max(1, ctx.total)
  c = ctx.c
  fg, muted, line_hx, acc_hx = _chrome_text_colors(ctx)

  # Upper 0..996px is 100% free of headers, dots, or lines!
  strip_fill = _blend_hex(c.bg_hx, c.ink_hx, 0.10) if c.is_hero else c.surf_alt_hx
  ctx.add_rect(0, 1004, CANVAS_W, 76, fill=strip_fill, alpha=48 if not c.is_hero else 90, anim_role="chrome")
  ctx.add_line(0, 1004, CANVAS_W, 0.9, color=line_hx, alpha=92, anim_role="chrome")

  # Full-bleed razor progress line running right across top edge of ticker
  prog_w = max(48.0, CANVAS_W * (pg / float(total)))
  ctx.add_line(0, 1003, prog_w, 2.5, color=acc_hx, name="!!morph_progress_bar", anim_role="morph_anchor")

  # Left ticker readout: SECTION  |  footnote
  meta_str = sec_txt.upper() if sec_txt else ""
  if meta_str and foot:
    ticker_txt = f"{meta_str}    |    {foot}"
  else:
    ticker_txt = meta_str or foot
  if ticker_txt:
    ctx.add_tb(
        88, 1016, 1460, 48, ticker_txt,
        pt=9.5, col=muted, role="mono",
        valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
    )

  # Right tabular page readout
  if show_page_num:
    ctx.add_tb(
        1610, 1014, 144, 52, f"{pg:02d}",
        pt=16.0, col=fg, role="kpi", bold=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )
    ctx.add_tb(
        1760, 1018, 74, 44, f"/ {total:02d}",
        pt=10.5, col=muted, role="mono",
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )


def _render_museum_placard(ctx: SlideContext, sec_txt: str, foot: str, show_page_num: bool) -> None:
  pg = ctx.slide_num
  c = ctx.c
  fg, muted, line_hx, acc_hx = _chrome_text_colors(ctx)

  if ctx.is_rich():
    # Open frameless gallery corners — zero heavy full-canvas mat box!
    for (cx, cy, cw, ch) in (
        (24, 24, 48, 3.0), (24, 24, 3.0, 48),
        (1848, 24, 48, 3.0), (1893, 24, 3.0, 48),
        (24, 1053, 48, 3.0), (24, 1008, 3.0, 48),
        (1848, 1053, 48, 3.0), (1893, 1008, 3.0, 48),
    ):
      ctx.add_rect(cx, cy, cw, ch, fill=acc_hx, alpha=72, anim_role="chrome")
    if foot:
      ctx.add_tb(
          52, 1014, 1340, 34, foot,
          pt=9.5, col=muted, role="body",
          valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
      )
    label_str = f"{(sec_txt or 'FEATURED').strip()[:22]}   ·   {pg:02d}" if show_page_num else (sec_txt or "").strip()[:22]
    if label_str:
      ctx.add_highlight_strip(1440, 1018, 420, 14, color=acc_hx, alpha=22, rot=-1.2, anim_role="chrome")
      ctx.add_tb(
          1440, 1008, 420, 40, label_str,
          pt=10.5, col=fg, role="eyebrow", bold=True,
          align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
          anim_role="chrome", autofit=False,
      )
    return

  # Clean 36px gallery margin with 1pt hairline mat frame (minimal mode only)
  ctx.add_rect(
      36, 36, 1848, 1008,
      fill=None, border=line_hx, border_pt=1.0, anim_role="chrome",
  )

  # Quiet bottom-left archival caption inside margin
  if foot:
    ctx.add_tb(
        88, 1004, 1320, 30, foot,
        pt=8.5, col=muted, role="body",
        valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
    )

  # Bottom-right museum exhibition placard masking the bottom frame line cleanly
  plac_w = 392.0
  plac_h = 56.0
  plac_x = 1884.0 - 44.0 - plac_w  # 1448
  plac_y = 1044.0 - plac_h / 2.0  # 1016..1072
  ctx.add_rect(
      plac_x, plac_y, plac_w, plac_h,
      fill=c.bg_hx, border=line_hx, border_pt=0.9, anim_role="chrome",
  )
  ctx.add_rect(plac_x, plac_y, 5, plac_h, fill=acc_hx, anim_role="chrome")
  plac_label = (sec_txt or "GALLERY").strip()[:22]
  ctx.add_tb(
      plac_x + 20, plac_y, plac_w - 92, plac_h, plac_label,
      pt=9.5, col=muted, role="eyebrow",
      valign=MSO_ANCHOR.MIDDLE, ls=1.0, anim_role="chrome", autofit=False,
  )
  if show_page_num:
    ctx.add_tb(
        plac_x + plac_w - 76, plac_y, 60, plac_h, f"{pg:02d}",
        pt=12.5, col=fg, role="serif", bold=True,
        align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
        anim_role="chrome", autofit=False,
    )


def _render_full_bleed_cinema(ctx: SlideContext, _sec_txt: str, _foot: str, show_page_num: bool) -> None:
  # Zero frames, zero lines, zero headers. Discreet page index only on non-cover slides.
  if not show_page_num:
    return
  arch = str(ctx.sdata.get("archetype") or "")
  if ctx.slide_num == 1 or arch.startswith("cover_"):
    return
  _, muted, _, _ = _chrome_text_colors(ctx)
  ctx.add_tb(
      1748, 1018, 96, 36, f"{ctx.slide_num:02d}",
      pt=10.5, col=muted, role="mono",
      align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE, ls=1.0,
      anim_role="chrome", autofit=False,
  )


_CHROME_RENDERERS = {
    "editorial_minimal": _render_editorial_minimal,
    "swiss_index": _render_swiss_index,
    "vertical_rail": _render_vertical_rail,
    "bottom_ticker": _render_bottom_ticker,
    "museum_placard": _render_museum_placard,
    "full_bleed_cinema": _render_full_bleed_cinema,
}


def render_chrome(
    ctx: SlideContext,
    bg_img: str | None = None,
    draw_bg: bool = True,
    force_style: str | None = None,
    show_page_num: bool = True,
) -> SafeBox:
  """Render clean background + differentiated Chrome frame and return the active SafeBox."""
  fallback = str(ctx.template.get("chrome_style") or "editorial_minimal")
  style = normalize_chrome_style(force_style or ctx.chrome_style, fallback=fallback)
  sb = get_safe_box(style, density=ctx.density)
  ctx.safe_box = sb

  _draw_background(ctx, bg_img, draw_bg=draw_bg, style=style)
  if draw_bg and ctx.is_rich():
    ctx.add_human_flourish_layer()

  sec_txt = " ".join(str(ctx.sdata.get("section") or "").split())
  foot = " ".join(str(ctx.sdata.get("footnote") or "").split())
  renderer = _CHROME_RENDERERS.get(style, _render_editorial_minimal)
  renderer(ctx, sec_txt, foot, show_page_num)
  return sb
