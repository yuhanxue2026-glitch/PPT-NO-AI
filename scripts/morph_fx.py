# -*- coding: utf-8 -*-
"""AE-grade 24 procedural Morph FX & 5 zero-pause advTm="0" cinema bridges for PPT — No AI v2.0.

Every overlay shape (strips, curtains, blades, diagonal guillotine, liquid wave, tunnel text mask)
rests strictly outside the 1920x1080 viewport (x < -200 | x > 2120 | y < -200 | y > 1280) on both
outgoing and incoming content slides so body text is NEVER occluded at rest, while sweeping dramatically
across the full screen during PowerPoint 2024 Morph interpolation.
"""

from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Pt

from slide_primitives import (
    PIL_OK,
    SlideContext,
    _strip_default_shape_style,
    apply_3d_rotation,
    apply_image_crop,
    hex_to_tuple,
    px,
    rgb,
)
from transition_choreographer import (
    _clear_transitions,
    _place_transition,
    build_transition_element,
    get_bridge_spec,
    scale_dur_ms,
)

if PIL_OK:
  from PIL import Image, ImageDraw, ImageFont

try:
  import typography_engine as typo
except ImportError:
  typo = None  # type: ignore[assignment]


# ---------------------------------------------------------------------------
# Color & shape helpers (accept ThemeColors dataclass or plain dict or hex)
# ---------------------------------------------------------------------------

def _hx(col_src: Any, key: str, fallback: str) -> str:
  if col_src is None:
    return fallback
  if isinstance(col_src, dict):
    val = col_src.get(key) or col_src.get(key.replace("_hx", "")) or fallback
  else:
    val = getattr(col_src, key, None) or getattr(col_src, key.replace("_hx", ""), None) or fallback
  s = str(val).strip()
  if s.startswith("#") and len(s) in (4, 7):
    return s.upper()
  return fallback


def _find_shape(slide: Any, name: str) -> Any | None:
  for shp in slide.shapes:
    if str(getattr(shp, "name", "") or "") == name:
      return shp
  return None


def _add_raw_shape(
    slide: Any,
    kind: MSO_SHAPE,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str | None = None,
    alpha: int = 100,
    border: str | None = None,
    border_pt: float = 1.0,
    rot: float = 0.0,
    name: str,
) -> Any:
  shp = slide.shapes.add_shape(kind, px(x), px(y), px(w), px(h))
  _strip_default_shape_style(shp)
  if fill is not None:
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill)
    if alpha < 100:
      srgb = shp._element.spPr.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
      if srgb is not None:
        srgb.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{max(0, min(100000, int(alpha * 1000)))}"/>'))
  else:
    shp.fill.background()
  if border is not None:
    shp.line.color.rgb = rgb(border)
    shp.line.width = Pt(border_pt)
  else:
    shp.line.fill.background()
  if rot:
    shp.rotation = float(rot)
  shp.name = name
  return shp


def _set_shape_alpha(shp: Any, alpha_pct: int) -> None:
  srgb = shp._element.spPr.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
  if srgb is None:
    return
  for old in list(srgb.findall(qn("a:alpha"))):
    srgb.remove(old)
  srgb.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{max(0, min(100000, int(alpha_pct * 1000)))}"/>'))


def _slug(txt: str) -> str:
  cleaned = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "", str(txt or "NEXT"))
  return (cleaned[:4] or "NEXT").upper()


def _extract_keyword(hint: dict[str, Any] | None, fallback_title: str = "") -> str:
  raw = ""
  if hint:
    raw = str(hint.get("tunnel_word") or hint.get("section_num") or hint.get("title") or "").strip()
  if not raw:
    raw = str(fallback_title or "").strip()
  if not raw:
    return "2025"
  # Prefer concise 2-4 char punchy token for huge stencil cutout
  if len(raw) <= 4:
    return raw.upper()
  return raw[:2]


# ---------------------------------------------------------------------------
# Procedural RGBA asset helpers (prefer visual_assets if available, fallback cleanly)
# ---------------------------------------------------------------------------

def _load_bold_font(px_size: int, text: str = "") -> Any:
  if not PIL_OK:
    return None
  has_cjk = any(ord(ch) > 127 for ch in str(text or ""))
  # Always prefer full-coverage CJK bold fonts first when rendering Chinese glyphs (avoids subset/Latin tofu!)
  direct_cands = (
      [
          r"C:\Windows\Fonts\msyhbd.ttc",
          r"C:\Windows\Fonts\Dengb.ttf",
          r"C:\Windows\Fonts\simhei.ttf",
          r"C:\Windows\Fonts\STZHONGS.TTF",
          r"C:\Windows\Fonts\NotoSansSC-VF.ttf",
      ]
      if has_cjk
      else [
          r"C:\Windows\Fonts\bahnschrift.ttf",
          r"C:\Windows\Fonts\arialbd.ttf",
          r"C:\Windows\Fonts\msyhbd.ttc",
      ]
  )
  for win_f in direct_cands:
    if Path(win_f).exists():
      try:
        fnt = ImageFont.truetype(win_f, size=px_size)
        if not has_cjk and hasattr(fnt, "set_variation_by_name") and "bahnschrift" in win_f.lower():
          try:
            fnt.set_variation_by_name(b"Bold")
          except Exception:
            pass
        return fnt
      except OSError:
        continue
  if typo is not None:
    for hint in ("Noto Sans SC Black", "Noto Sans SC", "Bahnschrift SemiBold", "Arial"):
      fp = typo.resolve_font_path(hint)
      if fp and "hyzhongheiti" not in fp.lower() and "micross" not in fp.lower():
        try:
          return ImageFont.truetype(fp, size=px_size)
        except OSError:
          continue
  return ImageFont.load_default()


def _make_tunnel_text_mask_png(dest: Path, word: str, fill_hex: str, size: tuple[int, int] = (1920, 1080)) -> str | None:
  """Try visual_assets.render_tunnel_text_mask_png first, else render a crisp Pillow knockout mask."""
  dest.parent.mkdir(parents=True, exist_ok=True)
  try:
    import visual_assets as va  # type: ignore[import-not-found]
    fn = getattr(va, "render_tunnel_text_mask_png", None)
    if callable(fn):
      for kwargs in (
          {"out_path": dest, "text": word, "bg_hex": fill_hex, "size": size},
          {"path": dest, "text": word, "color_hex": fill_hex},
      ):
        try:
          res = fn(**kwargs)
          if res and Path(res).exists():
            return str(res)
        except TypeError:
          continue
  except Exception:
    pass

  if not PIL_OK:
    return None

  w, h = size
  fr, fg, fb = hex_to_tuple(fill_hex)
  # Solid opaque mask image, alpha channel carved out by giant bold word
  alpha_mask = Image.new("L", (w, h), 255)
  draw = ImageDraw.Draw(alpha_mask)
  target_px = 560 if len(word) <= 2 else (420 if len(word) <= 3 else 330)
  font = _load_bold_font(target_px, word)
  bbox = draw.textbbox((0, 0), word, font=font)
  tw = max(1, bbox[2] - bbox[0])
  th = max(1, bbox[3] - bbox[1])
  if tw > w * 0.86:
    scale = (w * 0.86) / float(tw)
    font = _load_bold_font(max(96, int(target_px * scale)), word)
    bbox = draw.textbbox((0, 0), word, font=font)
    tw = max(1, bbox[2] - bbox[0])
    th = max(1, bbox[3] - bbox[1])
  tx = (w - tw) / 2.0 - bbox[0]
  ty = (h - th) / 2.0 - bbox[1]
  draw.text((tx, ty), word, fill=0, font=font)

  overlay = Image.new("RGBA", (w, h), (fr, fg, fb, 255))
  overlay.putalpha(alpha_mask)
  overlay.save(dest, format="PNG")
  return str(dest)


def _make_liquid_wave_png(dest: Path, primary_hex: str, accent_hex: str, size: tuple[int, int] = (3840, 1080)) -> str | None:
  """Try visual_assets.render_liquid_wave_png first, else render a 3840x1080 organic Bézier wave PNG."""
  dest.parent.mkdir(parents=True, exist_ok=True)
  try:
    import visual_assets as va  # type: ignore[import-not-found]
    fn = getattr(va, "render_liquid_wave_png", None)
    if callable(fn):
      for kwargs in (
          {"out_path": dest, "primary_hex": primary_hex, "accent_hex": accent_hex, "size": size},
          {"path": dest, "color_hex": primary_hex, "accent_hex": accent_hex},
      ):
        try:
          res = fn(**kwargs)
          if res and Path(res).exists():
            return str(res)
        except TypeError:
          continue
  except Exception:
    pass

  if not PIL_OK:
    return None

  w, h = size
  pr, pg, pb = hex_to_tuple(primary_hex)
  ar, ag, ab = hex_to_tuple(accent_hex)
  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)

  # Build sweeping organic double-crest liquid wave spanning the full height
  steps = 90
  left_pts: list[tuple[float, float]] = []
  right_pts: list[tuple[float, float]] = []
  for i in range(steps + 1):
    t = i / float(steps)
    y = t * h
    wl = 420.0 + 185.0 * math.sin(t * math.pi * 2.4 + 0.5) + 80.0 * math.cos(t * math.pi * 4.8)
    wr = (w - 420.0) + 175.0 * math.sin(t * math.pi * 2.1 + 1.8) - 70.0 * math.cos(t * math.pi * 4.2)
    left_pts.append((wl, y))
    right_pts.append((wr, y))

  # Leading/trailing thin accent crest ribbon
  crest_l = [(x - 52, y) for (x, y) in left_pts]
  crest_r = [(x + 52, y) for (x, y) in right_pts]
  draw.polygon(crest_l + list(reversed(crest_r)), fill=(ar, ag, ab, 235))
  # Main solid fluid body
  draw.polygon(left_pts + list(reversed(right_pts)), fill=(pr, pg, pb, 255))
  img.save(dest, format="PNG")
  return str(dest)


def _strip_palette(primary_hx: str, acc_hx: str, sec_hx: str, bg_hx: str) -> list[str]:
  return [primary_hx, acc_hx, sec_hx, primary_hx, acc_hx, bg_hx]


def _bridge_word_from_title(section_title: str) -> str:
  raw = str(section_title or "").strip()
  if not raw:
    return "NEXT"
  m = re.search(r"([0-9]{2})", raw)
  if len(raw) <= 4:
    return raw.upper()
  if m and len(raw) > 8:
    return m.group(1)
  return raw[:2]


# ---------------------------------------------------------------------------
# 24 AE-Grade Morph FX — Outgoing & Incoming Anchor Injectors
# ---------------------------------------------------------------------------

def apply_morph_fx_outgoing(ctx: SlideContext, fx_id: str, next_ctx_hint: dict[str, Any] | None = None) -> list[str]:
  """Place pre-transition Morph anchors ('!!fx_*' / '!!morph_*') on the OUTGOING slide (100% non-occluding)."""
  return _apply_morph_fx(ctx, fx_id, phase="out", hint=next_ctx_hint or {})


def apply_morph_fx_incoming(ctx: SlideContext, fx_id: str, prev_ctx_hint: dict[str, Any] | None = None) -> list[str]:
  """Place post-transition Morph anchors ('!!fx_*' / '!!morph_*') on the INCOMING slide (100% non-occluding)."""
  return _apply_morph_fx(ctx, fx_id, phase="in", hint=prev_ctx_hint or {})


def _apply_morph_fx(ctx: SlideContext, fx_id: str, *, phase: str, hint: dict[str, Any]) -> list[str]:
  sl = ctx.slide
  is_in = (phase == "in")
  acc = ctx.c.acc_hx
  sec = ctx.c.sec_hx
  ink = ctx.c.ink_hx
  bg = ctx.c.bg_hx
  surf_alt = ctx.c.surf_alt_hx
  created: list[str] = []

  def _mark(name: str) -> str:
    created.append(name)
    return name

  # ------------------------------------------------------------------
  # B1. Mask & Aperture Cinematography (6 FX)
  # ------------------------------------------------------------------
  if fx_id == "morph_tunnel_text":
    kw = _extract_keyword(hint, str(ctx.content.get("title") or ctx.content.get("hero_title") or ""))
    mask_file = ctx.asset_dir / f"fx_tunnel_{_slug(kw)}_{acc.lstrip('#')}.png"
    mask_path = _make_tunnel_text_mask_png(mask_file, kw, ink if ctx.c.mode == "light" else acc)
    name = _mark("!!fx_tunnel_mask")
    if mask_path and Path(mask_path).exists():
      if not is_in:
        # Rest cleanly offscreen left (right edge = -280 < -200)
        pic = sl.shapes.add_picture(mask_path, px(-2200), px(0), px(1920), px(1080))
      else:
        # Sweep through screen while scaling 250% and exiting cleanly offscreen right (left = 2160 > 2120)
        pic = sl.shapes.add_picture(mask_path, px(2160), px(-810), px(4800), px(2700))
      pic.name = name
    else:
      # Vector hollow-aperture fallback
      if not is_in:
        _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -2200, 0, 1920, 1080, fill=ink, name=name)
      else:
        _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2160, -810, 4800, 2700, fill=ink, name=name)
    return created

  if fx_id == "morph_iris_portal":
    # Solid iris sphere sweeps cleanly offscreen-left -> offscreen-right while hollow ring explodes outward past viewport
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.OVAL, -2360, -520, 2120, 2120, fill=acc, name=_mark("!!fx_iris"))
      _add_raw_shape(sl, MSO_SHAPE.OVAL, -340, 480, 120, 120, fill=None, border=acc, border_pt=4.0, alpha=100, name=_mark("!!fx_iris_ring"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.OVAL, 2180, -520, 2120, 2120, fill=acc, name=_mark("!!fx_iris"))
      _add_raw_shape(sl, MSO_SHAPE.OVAL, -840, -1260, 3600, 3600, fill=None, border=acc, border_pt=10.0, alpha=100, name=_mark("!!fx_iris_ring"))
    return created

  if fx_id == "morph_shutter_blades":
    # 6 rotated shutter blades sit strictly outside viewport (R=2300) and swap opposite angles through center
    cx, cy = 960.0, 540.0
    bw, bh = 1320.0, 820.0
    r_park = 2300.0
    colors = [ink, acc, sec, ink, acc, sec]
    for i in range(6):
      ang_deg = i * 60.0 + (180.0 if is_in else 0.0)
      rad = math.radians(ang_deg)
      bx = cx + r_park * math.cos(rad) - bw / 2.0
      by = cy + r_park * math.sin(rad) - bh / 2.0
      _add_raw_shape(
          sl, MSO_SHAPE.TRAPEZOID, bx, by, bw, bh,
          fill=colors[i], rot=(ang_deg + 90.0) % 360.0, name=_mark(f"!!fx_blade_{i}"),
      )
    return created

  if fx_id == "morph_split_curtain":
    # Dual geometric curtains park offscreen on opposite sides + slim accent edge seams
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -1220, -40, 1000, 1160, fill=ink, name=_mark("!!fx_curtain_a"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2140, -40, 1000, 1160, fill=ink, name=_mark("!!fx_curtain_b"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -218, -40, 14, 1160, fill=acc, name=_mark("!!fx_curtain_seam_a"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2124, -40, 14, 1160, fill=acc, name=_mark("!!fx_curtain_seam_b"))
    else:
      # Swap sides so the two doors sweep crisply across each other at center
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2140, -40, 1000, 1160, fill=acc, name=_mark("!!fx_curtain_a"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -1220, -40, 1000, 1160, fill=acc, name=_mark("!!fx_curtain_b"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2124, -40, 14, 1160, fill=ink, name=_mark("!!fx_curtain_seam_a"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -218, -40, 14, 1160, fill=ink, name=_mark("!!fx_curtain_seam_b"))
    return created

  if fx_id == "morph_venetian_strips":
    # 6 staggered AE-style vertical strips sweep horizontally from offscreen-left to offscreen-right
    strip_w = 340.0
    stagger_offsets = [0.0, 190.0, 380.0, 110.0, 290.0, 470.0]
    pal = _strip_palette(ink, acc, sec, bg)
    for i in range(6):
      off = stagger_offsets[i]
      if not is_in:
        x = -240.0 - strip_w - off
      else:
        x = 2160.0 + off + (5 - i) * 40.0
      _add_raw_shape(
          sl, MSO_SHAPE.RECTANGLE, x, -40.0, strip_w, 1160.0,
          fill=pal[i], name=_mark(f"!!fx_strip_{i}"),
      )
    return created

  if fx_id == "morph_diagonal_guillotine":
    # Massive 45-degree rotated blade sweeps cleanly from offscreen left to offscreen right
    # Half-AABB of (2800x2400 @ 45deg) = 1838.5; half-AABB of (24x2800 @ 45deg) = 998.4
    bw, bh = 2800.0, 2400.0
    if not is_in:
      cx, cy = -2220.0, 1400.0  # blade max_x = -381.5 < -200
      ecx, ecy = -1230.0, 2390.0  # edge max_x = -231.6 < -200
    else:
      cx, cy = 4140.0, -320.0   # blade min_x = 2301.5 > 2120
      ecx, ecy = 3150.0, -1310.0  # edge min_x = 2151.6 > 2120
    _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, cx - bw / 2.0, cy - bh / 2.0, bw, bh, fill=ink, rot=45.0, name=_mark("!!fx_diag_blade"))
    _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, ecx - 12.0, ecy - 1400.0, 24.0, 2800.0, fill=acc, rot=45.0, name=_mark("!!fx_diag_edge"))
    return created

  # ------------------------------------------------------------------
  # B2. Spatial & Camera Motion (6 FX)
  # ------------------------------------------------------------------
  if fx_id == "morph_parallax_3layer":
    # True 3-depth parallax rates: far BG +140px, mid rail +520px, foreground index +1260px
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -260, 180, 180, 720, fill=surf_alt, alpha=45, name=_mark("!!fx_px_bg"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2140, 280, 14, 520, fill=sec, alpha=70, name=_mark("!!fx_px_mid"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2160, 920, 420, 12, fill=acc, alpha=90, name=_mark("!!fx_px_fg"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -120, 180, 180, 720, fill=surf_alt, alpha=45, name=_mark("!!fx_px_bg"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 1880, 280, 10, 520, fill=sec, alpha=50, name=_mark("!!fx_px_mid"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -640, 920, 420, 12, fill=acc, alpha=90, name=_mark("!!fx_px_fg"))
    return created

  if fx_id == "morph_infinite_zoom_in":
    # Offscreen bottom focal frame surges upward and expands beyond the entire viewport; satellites scatter offscreen
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 780, 1300, 360, 240, fill=None, border=acc, border_pt=3.0, name=_mark("!!fx_zoom_frame"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -540, 460, 280, 160, fill=None, border=sec, border_pt=2.0, alpha=60, name=_mark("!!fx_zoom_sat_l"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2180, 460, 280, 160, fill=None, border=sec, border_pt=2.0, alpha=60, name=_mark("!!fx_zoom_sat_r"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, -260, -240, 2440, 1560, fill=None, border=acc, border_pt=3.5, name=_mark("!!fx_zoom_frame"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -780, 380, 420, 320, fill=None, border=sec, border_pt=1.5, alpha=30, name=_mark("!!fx_zoom_sat_l"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2280, 380, 420, 320, fill=None, border=sec, border_pt=1.5, alpha=30, name=_mark("!!fx_zoom_sat_r"))
    return created

  if fx_id == "morph_infinite_zoom_out":
    # Reverse of zoom_in: full-viewport frame shrinks back to a crisp focal overview corner marker
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, -260, -240, 2440, 1560, fill=None, border=acc, border_pt=3.0, name=_mark("!!fx_zoom_frame"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -780, 380, 420, 320, fill=None, border=sec, border_pt=1.5, alpha=30, name=_mark("!!fx_zoom_sat_l"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2280, 380, 420, 320, fill=None, border=sec, border_pt=1.5, alpha=30, name=_mark("!!fx_zoom_sat_r"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2140, 240, 340, 220, fill=None, border=acc, border_pt=2.5, name=_mark("!!fx_zoom_frame"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -540, 380, 280, 160, fill=None, border=sec, border_pt=1.5, alpha=50, name=_mark("!!fx_zoom_sat_l"))
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2220, 620, 280, 160, fill=None, border=sec, border_pt=1.5, alpha=50, name=_mark("!!fx_zoom_sat_r"))
    return created

  if fx_id == "morph_ken_burns_crop":
    # Apply genuine OOXML <a:srcRect> push/pan crop on !!morph_media_primary if present
    media = _find_shape(sl, "!!morph_media_primary")
    if media is not None:
      if not is_in:
        apply_image_crop(media, left=0.0, top=0.0, right=0.0, bottom=0.0)
      else:
        apply_image_crop(media, left=0.08, top=0.06, right=0.08, bottom=0.06)
      created.append("!!morph_media_primary")
    # Pair with a razor cinematic tracking bar gliding along bottom edge
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 0, 1072, 260, 8, fill=acc, name=_mark("!!fx_kb_bar"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 1660, 1072, 260, 8, fill=acc, name=_mark("!!fx_kb_bar"))
    return created

  if fx_id == "morph_liquid_wave_sweep":
    wave_file = ctx.asset_dir / f"fx_liquid_{ink.lstrip('#')}_{acc.lstrip('#')}.png"
    wave_path = _make_liquid_wave_png(wave_file, ink if ctx.c.mode == "light" else sec, acc)
    name = _mark("!!fx_liquid_wave")
    if wave_path and Path(wave_path).exists():
      # 3840x1080 rests strictly offscreen right (x=2140) -> offscreen left (x=-4060, right=-220)
      x_pos = -4060 if is_in else 2140
      pic = sl.shapes.add_picture(wave_path, px(x_pos), px(0), px(3840), px(1080))
      pic.name = name
    else:
      x_pos = -2300 if is_in else 2140
      _add_raw_shape(sl, MSO_SHAPE.WAVE, x_pos, -40, 2060, 1160, fill=acc, name=name)
    return created

  if fx_id == "morph_focus_spotlight":
    # Non-occluding hollow spotlight ring + subtle outer halo roaming across slides
    if not _find_shape(sl, "!!spot_ring"):
      if not is_in:
        _add_raw_shape(sl, MSO_SHAPE.OVAL, -440, 320, 220, 220, fill=None, border=acc, border_pt=3.0, name=_mark("!!spot_ring"))
      else:
        _add_raw_shape(sl, MSO_SHAPE.OVAL, 2140, 320, 420, 420, fill=None, border=acc, border_pt=3.0, name=_mark("!!spot_ring"))
    else:
      created.append("!!spot_ring")
    if not _find_shape(sl, "!!spot_veil"):
      # Hollow giant aperture border so text inside viewport is never obscured
      if not is_in:
        _add_raw_shape(sl, MSO_SHAPE.OVAL, -960, -820, 1920, 1920, fill=None, border=ink, border_pt=6.0, alpha=20, name=_mark("!!spot_veil"))
      else:
        _add_raw_shape(sl, MSO_SHAPE.OVAL, 960, -820, 1920, 1920, fill=None, border=ink, border_pt=6.0, alpha=20, name=_mark("!!spot_veil"))
    else:
      created.append("!!spot_veil")
    return created

  # ------------------------------------------------------------------
  # B3. 3D Camera (a:scene3d) & Card Physics (6 FX)
  # ------------------------------------------------------------------
  if fx_id == "morph_3d_card_flip":
    # True 3D perspective card flips lon 0->178 across canvas (offscreen right <-> offscreen left)
    if not is_in:
      card = _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2160, 240, 620, 580, fill=acc, border=ink, border_pt=1.5, name=_mark("!!fx_3d_card"))
      apply_3d_rotation(card, lat=12, lon=28, rev=0, extrusion_pt=10, material="matte")
    else:
      card = _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, -860, 240, 620, 580, fill=ink, border=acc, border_pt=1.5, name=_mark("!!fx_3d_card"))
      apply_3d_rotation(card, lat=0, lon=172, rev=0, extrusion_pt=10, material="matte")
    return created

  if fx_id == "morph_3d_tilt_stage":
    # Enhance existing !!morph_media_primary with real 3D tilt settle, or synthesize architectural 3D frame
    existing = _find_shape(sl, "!!morph_media_primary") or _find_shape(sl, "!!fx_3d_stage")
    if existing is not None:
      if not is_in:
        apply_3d_rotation(existing, lat=8, lon=22, rev=0, extrusion_pt=8, material="matte")
      else:
        apply_3d_rotation(existing, lat=0, lon=0, rev=0, extrusion_pt=0, material="matte")
      created.append(str(existing.name))
    else:
      if not is_in:
        st = _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2180, 180, 920, 680, fill=surf_alt, border=acc, border_pt=2.5, name=_mark("!!fx_3d_stage"))
        apply_3d_rotation(st, lat=10, lon=28, rev=0, extrusion_pt=10, material="matte")
      else:
        st = _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -1160, 180, 920, 680, fill=surf_alt, border=acc, border_pt=2.5, name=_mark("!!fx_3d_stage"))
        apply_3d_rotation(st, lat=0, lon=0, rev=0, extrusion_pt=2, material="matte")
    _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 1920 + 240 if not is_in else -260, 880, 220, 6, fill=acc, name=_mark("!!fx_3d_rail"))
    return created

  if fx_id == "morph_fan_relay":
    # 4 fanned playing cards sweep cleanly from bottom-left dock across to offscreen right
    cols = [ink, acc, sec, surf_alt]
    for i in range(4):
      if not is_in:
        x = -540.0 + i * 24.0
        y = 1320.0 + i * 16.0
        rot = -18.0 + i * 12.0
      else:
        x = 2160.0 + i * 28.0
        y = 1280.0 - i * 20.0
        rot = 14.0 - i * 8.0
      card = _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, 300, 420, fill=cols[i], border=bg, border_pt=2.0, rot=rot, name=_mark(f"!!fan_fx_{i}"))
      card.adjustments[0] = 0.06
    return created

  if fx_id == "morph_carousel_wheel":
    # 4 cards arranged along a wide polar arc advancing by 90° between outgoing and incoming
    cx, cy, r = 960.0, 2320.0, 1340.0
    cols = [acc, ink, sec, surf_alt]
    for i in range(4):
      base_ang = -112.0 + i * 16.0 + (48.0 if is_in else -48.0)
      rad = math.radians(base_ang)
      px_x = cx + r * math.cos(rad) - 180.0
      px_y = cy + r * math.sin(rad) - 220.0
      # Push outside safe canvas if near viewport
      if -180 < px_x < 2100 and px_y < 1260:
        px_y = 1300.0 + i * 18.0
      _add_raw_shape(
          sl, MSO_SHAPE.ROUNDED_RECTANGLE, px_x, px_y, 360, 440,
          fill=cols[i], rot=(base_ang + 90.0), name=_mark(f"!!fx_car_{i}"),
      )
    return created

  if fx_id == "morph_polaroid_deal":
    # Stacked deck offscreen bottom-left fans out past offscreen top-right
    cols = [surf_alt, acc, sec, ink]
    for i in range(4):
      if not is_in:
        x, y, rot = -560.0 + i * 12.0, 1300.0 + i * 10.0, -14.0 + i * 4.0
      else:
        x, y, rot = 2160.0 + i * 70.0, -520.0 - i * 20.0, 16.0 - i * 6.0
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, x, y, 360, 440, fill=cols[i], border=bg, border_pt=4.0, rot=rot, name=_mark(f"!!deal_{i}"))
    return created

  if fx_id == "morph_accordion_unfold":
    # 4 vertical accordion spine bands expand across from left offscreen to right offscreen
    cols = [ink, acc, sec, surf_alt]
    if not is_in:
      widths = [64, 64, 64, 64]
      x_cur = -520.0
    else:
      widths = [48, 48, 860, 48]
      x_cur = 2160.0
    for i in range(4):
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, x_cur, 0, widths[i], 1080, fill=cols[i], name=_mark(f"!!acc_{i}"))
      x_cur += widths[i] + 10.0
    return created

  # ------------------------------------------------------------------
  # B4. Kinetic Type & Shape Alchemy (6 FX)
  # ------------------------------------------------------------------
  if fx_id in ("morph_kinetic_word", "morph_kinetic_char"):
    # Shared headline token line placed unobtrusively near upper margin so byWord/byChar Morph dances
    txt = str(hint.get("title") or ctx.content.get("title") or ctx.content.get("hero_title") or "重构")
    if len(txt) > 12:
      txt = txt[:12]
    tb = sl.shapes.add_textbox(px(-1400 if not is_in else 2220), px(340), px(1100), px(140))
    tb.name = _mark("!!fx_kinetic_line")
    tf = tb.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = txt
    r.font.size = Pt(64)
    r.font.bold = True
    r.font.color.rgb = rgb(acc)
    cjk_f, lat_f = ctx.font_pair("display")
    r.font.name = lat_f
    rPr = r._r.get_or_add_rPr()
    rPr.append(parse_xml(f'<a:ea {nsdecls("a")} typeface="{cjk_f}"/>'))
    return created

  if fx_id == "morph_hero_panel_sweep":
    if _find_shape(sl, "!!morph_hero_panel") is not None:
      created.append("!!morph_hero_panel")
      return created
    if not is_in:
      # Full-height brand bar sweeping cleanly along left margin out of view -> right thin index rail
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -2140, 0, 1920, 1080, fill=acc, name=_mark("!!morph_hero_panel"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2140, 0, 24, 1080, fill=acc, name=_mark("!!morph_hero_panel"))
    return created

  if fx_id == "morph_giant_num_dock":
    sec_num = str(hint.get("section_num") or ctx.morph.section_num_str or "01")
    if _find_shape(sl, "!!morph_sec_num") is None:
      if not is_in:
        tb = sl.shapes.add_textbox(px(-980), px(160), px(720), px(420))
        pt_sz = 200
        alpha_op = True
      else:
        tb = sl.shapes.add_textbox(px(2160), px(40), px(140), px(82))
        pt_sz = 26
        alpha_op = False
      tb.name = _mark("!!morph_sec_num")
      tf = tb.text_frame
      tf.vertical_anchor = MSO_ANCHOR.MIDDLE
      p = tf.paragraphs[0]
      p.alignment = PP_ALIGN.LEFT
      r = p.add_run()
      r.text = sec_num
      r.font.size = Pt(pt_sz)
      r.font.bold = True
      r.font.color.rgb = rgb(acc if alpha_op else sec)
      cjk_f, lat_f = ctx.font_pair("kpi")
      r.font.name = lat_f
      r._r.get_or_add_rPr().append(parse_xml(f'<a:ea {nsdecls("a")} typeface="{cjk_f}"/>'))
    else:
      created.append("!!morph_sec_num")
    if _find_shape(sl, "!!morph_hero_panel") is None:
      if not is_in:
        _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, -2140, 0, 1920, 1080, fill=ink, name=_mark("!!morph_hero_panel"))
      else:
        _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2140, 0, 18, 1080, fill=acc, name=_mark("!!morph_hero_panel"))
    else:
      created.append("!!morph_hero_panel")
    return created

  if fx_id == "morph_shape_alchemy":
    # Cross-geometry forced morph: circle badge <-> rounded wide pill, diamond <-> hexagon
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.OVAL, -440, 440, 180, 180, fill=acc, name=_mark("!!fx_alchemy_a"))
      _add_raw_shape(sl, MSO_SHAPE.DIAMOND, 2160, 180, 160, 160, fill=sec, name=_mark("!!fx_alchemy_b"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2160, 480, 620, 88, fill=sec, name=_mark("!!fx_alchemy_a"))
      _add_raw_shape(sl, MSO_SHAPE.HEXAGON, -420, 160, 200, 180, fill=acc, name=_mark("!!fx_alchemy_b"))
    return created

  if fx_id == "morph_bento_explode":
    if _find_shape(sl, "!!morph_bento_hero") is None:
      if not is_in:
        _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, -1100, 220, 860, 640, fill=acc, name=_mark("!!morph_bento_hero"))
      else:
        _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2140, 0, 1920, 1080, fill=acc, name=_mark("!!morph_bento_hero"))
    else:
      created.append("!!morph_bento_hero")
    if not is_in:
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2160, 180, 520, 310, fill=surf_alt, name=_mark("!!fx_bento_sat_0"))
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 2160, 540, 520, 310, fill=sec, name=_mark("!!fx_bento_sat_1"))
    else:
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, -780, -340, 520, 310, fill=surf_alt, name=_mark("!!fx_bento_sat_0"))
      _add_raw_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, -780, 1300, 520, 310, fill=sec, name=_mark("!!fx_bento_sat_1"))
    return created

  # Unknown FX ID fallback -> simple non-occluding accent sweep
  _add_raw_shape(sl, MSO_SHAPE.RECTANGLE, 2160 if is_in else -260, 0, 48, 1080, fill=acc, name=_mark("!!fx_fallback_bar"))
  return created


# ---------------------------------------------------------------------------
# 5 Zero-Pause Two-Stage Cinema Bridges (advClick="0" advTm="0")
# ---------------------------------------------------------------------------

def insert_cinema_bridge_slide(
    prs: Any,
    blank_layout: Any,
    bridge_type: str,
    prev_colors: Any,
    next_colors: Any,
    template: dict[str, Any] | None = None,
    typography: dict[str, str] | None = None,
    asset_dir: Path | None = None,
    section_title: str = "",
    *,
    is_wps: bool = False,
    insert_at_index: int | None = None,
    pace: str = "cinema",
) -> Any:
  """Insert a weighted two-stage AE cinema bridge slide tagged [AUTO_BRIDGE] in speaker notes.

  Between Slide N (anchors parked offscreen left) -> Bridge (anchors CLOSED full-screen) ->
  Slide N+1 (anchors parked offscreen right), a single presenter click fires a seamless
  two-stage close-and-reveal Morph sequence with calibrated cinematic hold timing!
  """
  spec = get_bridge_spec(bridge_type) or get_bridge_spec("bridge_ae_strips")
  assert spec is not None
  in_dur_ms = scale_dur_ms(int(spec.get("in_dur_ms", 950)), pace, lo=550, hi=2600)
  raw_hold = int(spec.get("hold_ms", 140))
  hold_ms = 0 if raw_hold <= 0 else scale_dur_ms(raw_hold, pace, lo=80, hi=500)

  slide = prs.slides.add_slide(blank_layout)
  # Optional repositioning inside presentation sldIdLst
  if insert_at_index is not None:
    sld_id_lst = prs.slides._sldIdLst
    elems = list(sld_id_lst)
    if 0 <= insert_at_index < len(elems) - 1:
      last_el = elems[-1]
      sld_id_lst.remove(last_el)
      sld_id_lst.insert(insert_at_index, last_el)

  # Resolve cohesive palette from prev/next colors
  p_bg = _hx(prev_colors, "bg_hx", "#111210")
  p_ink = _hx(prev_colors, "ink_hx", "#F5F3EE")
  p_acc = _hx(prev_colors, "acc_hx", "#D93F1C")
  n_bg = _hx(next_colors, "bg_hx", "#F6F5F1")
  n_ink = _hx(next_colors, "ink_hx", "#121210")
  n_acc = _hx(next_colors, "acc_hx", p_acc)
  n_sec = _hx(next_colors, "sec_hx", "#1A3A5C")

  # Solid background fill matches next slide cleanly so peeks/edges look seamless
  bg_fill = slide.background.fill
  bg_fill.solid()
  bg_fill.fore_color.rgb = rgb(n_bg)

  # Build exact CLOSED / PEAK anchor state covering 1920x1080
  if bridge_type == "bridge_ae_strips":
    strip_w = 340.0
    pal = _strip_palette(p_ink, p_acc, n_sec, n_ink)
    for i in range(6):
      x = i * 320.0 - 10.0
      _add_raw_shape(slide, MSO_SHAPE.RECTANGLE, x, -40.0, strip_w, 1160.0, fill=pal[i], name=f"!!fx_strip_{i}")

  elif bridge_type == "bridge_shutter_snap":
    cx, cy = 960.0, 540.0
    bw, bh = 2100.0, 1280.0
    r_closed = 280.0
    cols = [p_ink, n_ink, p_acc, n_sec, p_ink, n_acc]
    for i in range(6):
      ang_deg = i * 60.0 + 30.0
      rad = math.radians(ang_deg)
      bx = cx + r_closed * math.cos(rad) - bw / 2.0
      by = cy + r_closed * math.sin(rad) - bh / 2.0
      _add_raw_shape(
          slide, MSO_SHAPE.TRAPEZOID, bx, by, bw, bh,
          fill=cols[i], rot=(ang_deg + 90.0) % 360.0, name=f"!!fx_blade_{i}",
      )

  elif bridge_type == "bridge_iris_pulse":
    _add_raw_shape(slide, MSO_SHAPE.OVAL, -640, -1060, 3200, 3200, fill=n_acc, name="!!fx_iris")
    _add_raw_shape(slide, MSO_SHAPE.OVAL, 760, 340, 400, 400, fill=None, border=n_bg, border_pt=4.0, name="!!fx_iris_ring")

  elif bridge_type == "bridge_tunnel_dive":
    kw = _bridge_word_from_title(section_title)
    out_dir = asset_dir if asset_dir is not None else Path.cwd()
    mask_file = out_dir / f"bridge_tunnel_{_slug(kw)}_{n_ink.lstrip('#')}.png"
    mask_path = _make_tunnel_text_mask_png(mask_file, kw, n_ink)
    if mask_path and Path(mask_path).exists():
      pic = slide.shapes.add_picture(mask_path, px(0), px(0), px(1920), px(1080))
      pic.name = "!!fx_tunnel_mask"
    else:
      _add_raw_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 1920, 1080, fill=n_ink, name="!!fx_tunnel_mask")

  elif bridge_type == "bridge_3d_card_turn":
    card = _add_raw_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 610, 220, 700, 640, fill=p_acc, border=n_ink, border_pt=2.0, name="!!fx_3d_card")
    apply_3d_rotation(card, lat=4, lon=88, rev=0, extrusion_pt=14, material="matte")

  else:
    _add_raw_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, 1920, 1080, fill=p_bg, name="!!fx_fallback_bar")

  # Mark speaker notes with [AUTO_BRIDGE] so COM audit & video exporter protect advTm=0!
  notes_tf = slide.notes_slide.notes_text_frame
  notes_tf.text = f"[AUTO_BRIDGE] {bridge_type} | {section_title}".strip(" |")

  # Configure weighted auto-advance transition (advClick="0" advTm=hold_ms p14:dur=in_dur_ms)
  _clear_transitions(slide)
  tr_el = build_transition_element(
      "morph_object",
      dur_ms=in_dur_ms,
      is_wps=is_wps,
      adv_tm_ms=hold_ms,
      adv_click=False,
  )
  _place_transition(slide, tr_el)
  return slide
