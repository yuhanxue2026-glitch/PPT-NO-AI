# -*- coding: utf-8 -*-
"""High-craft visual asset & texture renderer for PPT — No AI v2.0.

Key v2.0 upgrades:
  1. Zero default AI-slop blurred ellipse blobs and zero default full-screen grids.
     Clean solid color canvas by default; ultra-subtle 1.5% cotton paper / micro-grain
     only when bg_texture == 'paper_grain' or explicitly requested.
  2. New AE Morph procedural PNG mask renderers:
     - render_tunnel_text_mask_png(): 1920x1080 RGBA solid mask with ultra-bold alpha=0 punched text
     - render_liquid_wave_png(): 3840x1080 RGBA smooth cubic-Bezier organic wave with crisp accent ribbon
  3. Preserved & refined heritage assets (art titles, spotlight veil, cinnabar seal, GIF89a engines, galleries)
     wired cleanly through typography_engine.resolve_font_path and slide_primitives helpers.
"""

from __future__ import annotations

import io
import math
import random
from pathlib import Path
from typing import Any

from slide_primitives import cover_crop_pil, hex_to_tuple, tuple_to_hex
import typography_engine as typo

PIL_OK = False
try:
  from PIL import Image, ImageDraw, ImageFilter, ImageFont
  PIL_OK = True
except ImportError:
  pass


def _as_path(p: Path | str) -> Path:
  return p if isinstance(p, Path) else Path(p)


def _blend_rgb(a: tuple[int, int, int], b: tuple[int, int, int], t: float) -> tuple[int, int, int]:
  u = max(0.0, min(1.0, float(t)))
  return (
      int(round(a[0] + (b[0] - a[0]) * u)),
      int(round(a[1] + (b[1] - a[1]) * u)),
      int(round(a[2] + (b[2] - a[2]) * u)),
  )


def _has_cjk_font(font_hint: str = "") -> bool:
  return typo.resolve_font_path(font_hint) is not None


def _load_pil_font(size_px: float, style_hint: str = "", bold_variation: bool = False):
  if not PIL_OK:
    return None
  fpath = typo.resolve_font_path(style_hint)
  sz = max(8, int(round(size_px)))
  if fpath:
    try:
      fnt = ImageFont.truetype(fpath, size=sz)
      if bold_variation and hasattr(fnt, "set_variation_by_name"):
        for vname in ("Black", "ExtraBold", "Bold", "SemiBold"):
          try:
            fnt.set_variation_by_name(vname)
            break
          except Exception:
            continue
      return fnt
    except OSError:
      pass
  # Try Windows CJK fallbacks via typography_engine before bitmap default
  for fb in ("HYZhongHei 197", "Noto Sans SC Black", "Noto Sans SC", "Microsoft YaHei", "SimHei"):
    fb_path = typo.resolve_font_path(fb)
    if fb_path:
      try:
        return ImageFont.truetype(fb_path, size=sz)
      except OSError:
        continue
  return ImageFont.load_default()


def _resolve_heavy_display_font(size_px: int, font_hint: str = ""):
  """Select the heaviest crisp display font installed on OS for hollow tunnel masks."""
  if not PIL_OK:
    return None
  candidates: list[str] = []
  if font_hint:
    candidates.append(font_hint)
  candidates.extend(["HYZhongHei 197", "Noto Sans SC Black", "SimHei", "Microsoft YaHei Bold", "Noto Serif SC Black"])
  for cand in candidates:
    fp = typo.resolve_font_path(cand)
    if not fp:
      continue
    try:
      fnt = ImageFont.truetype(fp, size=max(16, int(size_px)))
      # Force Black/Bold weight if variable font (e.g. NotoSansSC-VF.ttf)
      if "vf" in Path(fp).name.lower() and hasattr(fnt, "set_variation_by_axes"):
        try:
          axes = fnt.get_variation_axes()
          if axes:
            vals = []
            for ax in axes:
              nm = ax.get("name", b"")
              if isinstance(nm, bytes):
                nm = nm.decode("utf-8", errors="ignore")
              if "weight" in str(nm).lower() or "wght" in str(nm).lower():
                vals.append(min(ax.get("maximum", 900), 900))
              else:
                vals.append(ax.get("default", 0))
            fnt.set_variation_by_axes(vals)
        except Exception:
          if hasattr(fnt, "set_variation_by_name"):
            for vn in ("Black", "ExtraBold", "Bold"):
              try:
                fnt.set_variation_by_name(vn)
                break
              except Exception:
                continue
      return fnt
    except OSError:
      continue
  return _load_pil_font(size_px, font_hint, bold_variation=True)


_GRAIN_TILE_CACHE: dict[bool, Any] = {}


def _get_grain_tile(is_dark: bool = False):
  """Build & cache an ultra-subtle 1.5% monochrome cotton-paper / analog micro-grain tile (256x256 RGBA)."""
  if not PIL_OK:
    return None
  if is_dark in _GRAIN_TILE_CACHE:
    return _GRAIN_TILE_CACHE[is_dark]
  rng = random.Random(202604 if is_dark else 202601)
  raw = bytearray(256 * 256 * 4)
  # ~1.5% opacity (alpha 3..5 out of 255) -> crisp tactile paper feel, zero TV-static noise
  for i in range(0, len(raw), 4):
    v = rng.random()
    if v < 0.22:
      # subtle bright fiber speck
      if is_dark:
        raw[i : i + 4] = b"\xf5\xf3\xee\x04"
      else:
        raw[i : i + 4] = b"\xff\xfd\xf8\x05"
    elif v < 0.44:
      # subtle dark tooth speck
      if is_dark:
        raw[i : i + 4] = b"\x00\x00\x00\x05"
      else:
        raw[i : i + 4] = b"\x28\x24\x1e\x04"
    else:
      raw[i : i + 4] = b"\x00\x00\x00\x00"
  tile = Image.frombytes("RGBA", (256, 256), bytes(raw))
  _GRAIN_TILE_CACHE[is_dark] = tile
  return tile


def render_bg_atmosphere(
    image_path: str | None,
    out_path: Path | str,
    bg_hex: str,
    is_dark: bool = False,
    mesh_aura: bool = False,
    film_grain: bool = False,
    acc_hex: str = "",
    sec_hex: str = "",
    art_style: str = "",
    active_effects: set[str] | None = None,
    bg_texture: str = "clean",
    allow_legacy_mesh: bool = False,
) -> str:
  """Render refined 1920x1080 background JPEG.

  De-AI-ified v2.0 defaults:
    - Without image & bg_texture='clean': pure crisp solid color canvas (zero blobs, zero grid!).
    - Ultra-subtle 1.5% cotton-paper / analog micro-grain only when bg_texture == 'paper_grain'
      or film_grain=True or '13-film-noir-grain' / '04-xuan-paper-fiber' is explicitly enabled.
    - With photo image_path: high-quality cover-crop + smooth readable veil.
    - Legacy blurred ellipse aura / bokeh / watercolor blobs render ONLY when
      allow_legacy_mesh=True AND explicitly requested.
  """
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 1920, 1080
  effs = set(active_effects or ())
  if art_style:
    style_alias = {
        "xuan-paper": "04-xuan-paper-fiber",
        "ink-wash": "05-ink-wash-vignette",
        "watercolor": "14-watercolor-wash",
        "oil-canvas": "20-oil-canvas-weave",
        "impressionist": "08-impressionist-bokeh",
        "dunhuang-halo": "36-dunhuang-mineral-halo",
        "chiaroscuro": "37-chiaroscuro-spotlight",
    }
    if art_style in style_alias:
      effs.add(style_alias[art_style])
  if film_grain:
    effs.add("13-film-noir-grain")
  if mesh_aura and allow_legacy_mesh:
    effs.add("06-fluid-mesh-gradient")

  r, g, b = hex_to_tuple(bg_hex)
  base = Image.new("RGBA", (w, h), (r, g, b, 255))

  if image_path and Path(image_path).exists():
    try:
      src = Image.open(image_path).convert("RGBA")
      fitted = cover_crop_pil(src, w, h)
      # Smooth weighted veil preserving photo depth without hurting text readability
      veil_alpha = 216 if is_dark else 208
      veil = Image.new("RGBA", (w, h), (r, g, b, veil_alpha))
      # Subtle edge falloff vignette to frame the focal center gracefully
      vig = Image.new("L", (w // 4, h // 4), 0)
      vd = ImageDraw.Draw(vig)
      vd.ellipse((-40, -30, w // 4 + 40, h // 4 + 30), fill=28)
      vig = vig.filter(ImageFilter.GaussianBlur(radius=42)).resize((w, h), Image.Resampling.BILINEAR)
      comp = Image.alpha_composite(fitted, veil)
      edge_mask = Image.eval(vig, lambda px_v: max(0, min(42, 34 - px_v)))
      edge_tint = Image.new("RGBA", (w, h), (r, g, b, 255))
      edge_tint.putalpha(edge_mask)
      base = Image.alpha_composite(comp, edge_tint)
    except OSError:
      pass

  ar, ag, ab = hex_to_tuple(acc_hex) if acc_hex else (64, 112, 104)
  sr, sg, sb = hex_to_tuple(sec_hex) if sec_hex else (168, 122, 72)

  # Legacy cheap blurred blobs STRICTLY gated behind allow_legacy_mesh=True
  if allow_legacy_mesh:
    if "06-fluid-mesh-gradient" in effs:
      aura = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
      ad = ImageDraw.Draw(aura)
      al = 52 if is_dark else 36
      ad.ellipse((-120, -100, 440, 380), fill=(ar, ag, ab, al))
      ad.ellipse((540, 150, 1080, 620), fill=(sr, sg, sb, al))
      aura = aura.filter(ImageFilter.GaussianBlur(radius=80)).resize((w, h), Image.Resampling.BILINEAR)
      base = Image.alpha_composite(base, aura)

    if "27-duotone-palette-shift" in effs:
      duo = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
      dd = ImageDraw.Draw(duo)
      dd.polygon([(0, 0), (w // 2, 0), (0, h // 2)], fill=(ar, ag, ab, 36 if is_dark else 26))
      dd.polygon([(w // 2, 0), (w // 2, h // 2), (0, h // 2)], fill=(sr, sg, sb, 30 if is_dark else 22))
      duo = duo.filter(ImageFilter.GaussianBlur(radius=54)).resize((w, h), Image.Resampling.BILINEAR)
      base = Image.alpha_composite(base, duo)

    if "14-watercolor-wash" in effs or "08-impressionist-bokeh" in effs:
      wc = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
      wcd = ImageDraw.Draw(wc)
      rng_wc = random.Random(214 if "14-watercolor-wash" in effs else 108)
      cnt = 12 if "08-impressionist-bokeh" in effs else 7
      for idx_p in range(cnt):
        px0, py0 = rng_wc.randint(40, w // 2 - 40), rng_wc.randint(30, h // 2 - 30)
        rad = rng_wc.randint(45, 160)
        col = (ar, ag, ab, 28 if is_dark else 22) if idx_p % 2 == 0 else (sr, sg, sb, 24 if is_dark else 18)
        wcd.ellipse((px0 - rad, py0 - rad, px0 + rad, py0 + rad), fill=col)
      wc = wc.filter(ImageFilter.GaussianBlur(radius=42)).resize((w, h), Image.Resampling.BILINEAR)
      base = Image.alpha_composite(base, wc)

    if "20-oil-canvas-weave" in effs:
      weave = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
      wd = ImageDraw.Draw(weave)
      col_w = (255, 255, 255, 10) if is_dark else (80, 70, 55, 10)
      for x0 in range(0, w // 2, 12):
        wd.line([(x0, 0), (x0, h // 2)], fill=col_w, width=1)
      for y0 in range(0, h // 2, 12):
        wd.line([(0, y0), (w // 2, y0)], fill=col_w, width=1)
      base = Image.alpha_composite(base, weave.resize((w, h), Image.Resampling.BILINEAR))

    if "45-double-exposure-silhouette" in effs:
      de = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
      ded = ImageDraw.Draw(de)
      ded.ellipse((520, 40, 920, 440), fill=(ar, ag, ab, 36 if is_dark else 28))
      ded.ellipse((620, 110, 980, 470), fill=(sr, sg, sb, 32 if is_dark else 24))
      base = Image.alpha_composite(base, de.filter(ImageFilter.GaussianBlur(radius=28)).resize((w, h), Image.Resampling.BILINEAR))

  # Tasteful explicit fine-art textures (no blobs, no noisy grid)
  if "04-xuan-paper-fiber" in effs:
    fib = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    fd = ImageDraw.Draw(fib)
    rng_xp = random.Random(104)
    fiber_col = (240, 232, 212, 9) if is_dark else (120, 104, 82, 10)
    for _ in range(280):
      x0, y0 = rng_xp.randint(0, w), rng_xp.randint(0, h)
      fd.line([(x0, y0), (x0 + rng_xp.randint(20, 95), y0 + rng_xp.randint(-8, 8))], fill=fiber_col, width=1)
    base = Image.alpha_composite(base, fib)

  if "05-ink-wash-vignette" in effs or "37-chiaroscuro-spotlight" in effs:
    vig_l = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
    vd = ImageDraw.Draw(vig_l)
    ink_c = (8, 10, 10, 28) if not is_dark else (0, 0, 0, 64)
    vd.ellipse((-220, -160, 340, 250), fill=ink_c)
    vd.ellipse((620, 280, 1180, 700), fill=ink_c)
    vig_l = vig_l.filter(ImageFilter.GaussianBlur(radius=72)).resize((w, h), Image.Resampling.BILINEAR)
    base = Image.alpha_composite(base, vig_l)

  if "36-dunhuang-mineral-halo" in effs:
    halo = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
    hd = ImageDraw.Draw(halo)
    hcx, hcy = int(w * 0.38), int(h * 0.25)
    for rr, ring_c in [(250, (ar, ag, ab, 24)), (192, (sr, sg, sb, 30)), (136, (ar, ag, ab, 20))]:
      hd.ellipse((hcx - rr, hcy - rr, hcx + rr, hcy + rr), outline=ring_c, width=6)
    halo = halo.filter(ImageFilter.GaussianBlur(radius=28)).resize((w, h), Image.Resampling.BILINEAR)
    base = Image.alpha_composite(base, halo)

  if "33-moving-spotlight-veil" in effs:
    beam = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
    bd = ImageDraw.Draw(beam)
    bd.polygon([(780, -40), (960, -40), (540, 580), (160, 580)], fill=(sr, sg, sb, 28 if is_dark else 16))
    beam = beam.filter(ImageFilter.GaussianBlur(radius=48)).resize((w, h), Image.Resampling.BILINEAR)
    base = Image.alpha_composite(base, beam)

  # Subtle 1.5% paper grain / micro-grain ONLY when opted in
  tex = str(bg_texture or "clean").strip().lower()
  want_grain = (tex == "paper_grain") or ("13-film-noir-grain" in effs) or ("04-xuan-paper-fiber" in effs)
  if want_grain:
    tile = _get_grain_tile(is_dark=is_dark)
    if tile is not None:
      grain = Image.new("RGBA", (w, h), (0, 0, 0, 0))
      for gx in range(0, w, 256):
        for gy in range(0, h, 256):
          grain.paste(tile, (gx, gy))
      base = Image.alpha_composite(base, grain)

  dest.parent.mkdir(parents=True, exist_ok=True)
  base.convert("RGB").save(dest, "JPEG", quality=92, optimize=True)
  return str(dest)


# ==========================================================
# v2.0 AE Morph Procedural Transparent PNG Assets
# ==========================================================

def render_tunnel_text_mask_png(
    text: str,
    out_path: Path | str,
    mask_bg_hex: str,
    font_hint: str = "",
    width: int = 1920,
    height: int = 1080,
) -> str:
  """Render 1920x1080 RGBA mask with solid mask_bg_hex exterior and alpha=0 punched-through ultra-bold text.

  Designed for AE-grade 'morph_tunnel_text' / 'bridge_tunnel_dive' 650% zoom-through transitions.
  """
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  label = " ".join(str(text or "破局").split())[:6] or "破局"
  w, h = max(320, int(width)), max(180, int(height))

  # Supersample alpha cutout mask at 1x -> 2x? 1x with crisp stroke + anti-aliased glyph raster is fast & sharp,
  # but 2x L mask downsampled with LANCZOS gives razor-sharp vector-like curves at 650% zoom.
  ss = 2 if (w <= 1920 and h <= 1080) else 1
  mw, mh = w * ss, h * ss
  target_w = mw * 0.78
  target_h = mh * 0.56

  # Iteratively size font to dominate the viewport comfortably with wide stroke portals
  font_size = int(mh * 0.54)
  min_size = int(mh * 0.14)
  fnt = _resolve_heavy_display_font(font_size, font_hint)
  probe = ImageDraw.Draw(Image.new("L", (64, 64), 0))
  stroke_w = max(2, int(round(font_size * 0.022)))
  bbox = (0, 0, 100, 100)
  while font_size >= min_size:
    fnt = _resolve_heavy_display_font(font_size, font_hint)
    stroke_w = max(2, int(round(font_size * 0.022)))
    bbox = probe.textbbox((0, 0), label, font=fnt, stroke_width=stroke_w)
    tw = max(1, bbox[2] - bbox[0])
    th = max(1, bbox[3] - bbox[1])
    if tw <= target_w and th <= target_h:
      break
    font_size = int(font_size * 0.90)

  tw = max(1, bbox[2] - bbox[0])
  th = max(1, bbox[3] - bbox[1])
  draw_x = (mw - tw) / 2.0 - bbox[0]
  draw_y = (mh - th) / 2.0 - bbox[1]

  # Exterior opaque (255), text glyphs punched completely transparent (0)
  alpha_mask = Image.new("L", (mw, mh), 255)
  md = ImageDraw.Draw(alpha_mask)
  md.text((draw_x, draw_y), label, fill=0, font=fnt, stroke_width=stroke_w, stroke_fill=0)

  if ss > 1:
    alpha_mask = alpha_mask.resize((w, h), Image.Resampling.LANCZOS)

  # Ensure pure solid center pixels hit exactly alpha=0 and outer edges stay exactly 255
  r, g, b = hex_to_tuple(mask_bg_hex)
  rgba = Image.new("RGBA", (w, h), (r, g, b, 255))
  rgba.putalpha(alpha_mask)

  dest.parent.mkdir(parents=True, exist_ok=True)
  rgba.save(dest, "PNG", optimize=True)
  return str(dest)


def _cubic_bezier_pts(
    p0: tuple[float, float],
    p1: tuple[float, float],
    p2: tuple[float, float],
    p3: tuple[float, float],
    steps: int = 48,
) -> list[tuple[float, float]]:
  pts: list[tuple[float, float]] = []
  for i in range(steps + 1):
    t = i / float(steps)
    mt = 1.0 - t
    x = mt**3 * p0[0] + 3 * mt**2 * t * p1[0] + 3 * mt * t**2 * p2[0] + t**3 * p3[0]
    y = mt**3 * p0[1] + 3 * mt**2 * t * p1[1] + 3 * mt * t**2 * p2[1] + t**3 * p3[1]
    pts.append((x, y))
  return pts


def _build_wave_curve(w: int, h: int, base_x: float, amp: float, phase: float = 0.0) -> list[tuple[float, float]]:
  """Build a silky organic 3-segment vertical cubic-Bezier S-wave spanning y=0..h."""
  y0, y1, y2, y3 = -2.0, h * 0.34, h * 0.68, h + 2.0
  a = amp * (1.0 if math.cos(phase) >= 0 else 0.92)
  d = math.sin(phase) * (amp * 0.28)
  s1 = _cubic_bezier_pts(
      (base_x - a * 0.45 + d, y0),
      (base_x + a * 0.95 + d, y1 * 0.38),
      (base_x - a * 0.90 - d, y1 * 0.72),
      (base_x + a * 0.20, y1),
      steps=48,
  )
  s2 = _cubic_bezier_pts(
      (base_x + a * 0.20, y1),
      (base_x + a * 1.15, y1 + (y2 - y1) * 0.35),
      (base_x - a * 0.85, y1 + (y2 - y1) * 0.70),
      (base_x - a * 0.12 - d, y2),
      steps=48,
  )[1:]
  s3 = _cubic_bezier_pts(
      (base_x - a * 0.12 - d, y2),
      (base_x + a * 0.82 - d, y2 + (y3 - y2) * 0.35),
      (base_x - a * 0.92 + d, y2 + (y3 - y2) * 0.72),
      (base_x + a * 0.38, y3),
      steps=48,
  )[1:]
  return s1 + s2 + s3


def render_liquid_wave_png(
    out_path: Path | str,
    fill_hex: str,
    edge_accent_hex: str = "",
    width: int = 3840,
    height: int = 1080,
) -> str:
  """Render 3840x1080 RGBA organic liquid wave sheet with crisp accent edge ribbon.

  Left leading edge (x ≈ 140..540) is transparent curving smoothly into solid opaque fill_hex
  extending cleanly through x = width so sweeping from x=+1920 to x=-1920 paints the full viewport.
  """
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = max(640, int(width)), max(180, int(height))
  fill_rgb = hex_to_tuple(fill_hex)
  if edge_accent_hex:
    acc_rgb = hex_to_tuple(edge_accent_hex)
  else:
    acc_rgb = _blend_rgb(fill_rgb, (250, 248, 244), 0.38)

  # 2x supersampled single-channel L masks for ultra-crisp vector-smooth curves with low RAM
  ss = 2 if (w <= 3840 and h <= 1080) else 1
  sw, sh = w * ss, h * ss

  # Primary solid body wave curve
  lead_x = sw * (340.0 / 3840.0)
  lead_amp = sw * (145.0 / 3840.0)
  main_curve = _build_wave_curve(sw, sh, base_x=lead_x, amp=lead_amp, phase=0.25)

  # Secondary leading translucent crest ribbon offset slightly ahead
  crest_curve = _build_wave_curve(sw, sh, base_x=lead_x - sw * (44.0 / 3840.0), amp=lead_amp * 1.08, phase=0.85)
  crest_poly = crest_curve + [(sw + 4, sh + 4), (sw + 4, -4)]

  # Inner bright hairline highlight curve riding the liquid rim
  rim_curve = _build_wave_curve(sw, sh, base_x=lead_x + sw * (18.0 / 3840.0), amp=lead_amp * 0.96, phase=0.25)

  # Layer 1: translucent outer accent wave wash
  crest_mask = Image.new("L", (sw, sh), 0)
  ImageDraw.Draw(crest_mask).polygon(crest_poly, fill=115)
  if ss > 1:
    crest_mask = crest_mask.resize((w, h), Image.Resampling.LANCZOS)
  crest_layer = Image.new("RGBA", (w, h), acc_rgb + (255,))
  crest_layer.putalpha(crest_mask)

  # Layer 2: crisp narrow solid accent ribbon right along main edge
  ribbon_mask = Image.new("L", (sw, sh), 0)
  ribbon_draw = ImageDraw.Draw(ribbon_mask)
  shifted_edge = [(px_v - sw * (14.0 / 3840.0), py_v) for px_v, py_v in main_curve]
  ribbon_draw.polygon(shifted_edge + [(sw + 4, sh + 4), (sw + 4, -4)], fill=255)
  if ss > 1:
    ribbon_mask = ribbon_mask.resize((w, h), Image.Resampling.LANCZOS)
  ribbon_layer = Image.new("RGBA", (w, h), acc_rgb + (255,))
  ribbon_layer.putalpha(ribbon_mask)

  # Layer 3: main opaque fluid fill sheet
  body_mask = Image.new("L", (sw, sh), 0)
  ImageDraw.Draw(body_mask).polygon(main_curve + [(sw + 4, sh + 4), (sw + 4, -4)], fill=255)
  if ss > 1:
    body_mask = body_mask.resize((w, h), Image.Resampling.LANCZOS)
  body_layer = Image.new("RGBA", (w, h), fill_rgb + (255,))
  body_layer.putalpha(body_mask)

  # Layer 4: delicate luminous inner contour line (AE liquid sheen)
  sheen_mask = Image.new("L", (sw, sh), 0)
  sheen_col = _blend_rgb(acc_rgb, (255, 255, 255), 0.35)
  ImageDraw.Draw(sheen_mask).line(rim_curve, fill=145, width=max(3, int(round(5 * ss))))
  if ss > 1:
    sheen_mask = sheen_mask.resize((w, h), Image.Resampling.LANCZOS)
  sheen_layer = Image.new("RGBA", (w, h), sheen_col + (255,))
  sheen_layer.putalpha(sheen_mask)

  out = Image.alpha_composite(crest_layer, ribbon_layer)
  out = Image.alpha_composite(out, body_layer)
  out = Image.alpha_composite(out, sheen_layer)

  dest.parent.mkdir(parents=True, exist_ok=True)
  out.save(dest, "PNG", optimize=True)
  return str(dest)


# ==========================================================
# Preserved & Refined Heritage Visual Assets
# ==========================================================

def render_art_title_png(text: str, out_path: Path | str, col_a: str, col_b: str, font_hint: str = "STXingkai") -> str:
  """Render crisp 2x gradient PNG title; returns '' if no TrueType CJK font exists so caller falls back to native text."""
  if not PIL_OK or not str(text or "").strip() or not _has_cjk_font(font_hint):
    return ""
  dest = _as_path(out_path)
  font = _load_pil_font(112, font_hint, bold_variation=True)
  probe = ImageDraw.Draw(Image.new("L", (64, 64), 0))
  tb = probe.textbbox((0, 0), text, font=font)
  tw, th = max(1, tb[2] - tb[0]), max(1, tb[3] - tb[1])
  w, h = max(920, tw + 80), max(180, th + 60)

  mask = Image.new("L", (w, h), 0)
  mdraw = ImageDraw.Draw(mask)
  mdraw.text((24 - tb[0], (h - th) // 2 - tb[1]), text, fill=255, font=font)

  c1, c2 = hex_to_tuple(col_a), hex_to_tuple(col_b)
  grad = Image.new("RGBA", (w, h))
  gdraw = ImageDraw.Draw(grad)
  for x in range(w):
    t = x / max(1, w - 1)
    cr, cg, cb = _blend_rgb(c1, c2, t)
    gdraw.line([(x, 0), (x, h)], fill=(cr, cg, cb, 255))

  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  img.paste(grad, (0, 0), mask)
  bbox = img.getbbox()
  if bbox:
    pad = 12
    img = img.crop((max(0, bbox[0] - pad), max(0, bbox[1] - pad), min(w, bbox[2] + pad), min(h, bbox[3] + pad)))
  dest.parent.mkdir(parents=True, exist_ok=True)
  img.save(dest, "PNG")
  return str(dest)


def render_spotlight_veil(out_path: Path | str, bg_hex: str, ring_hex: str = "") -> str:
  """Render soft feathered transparent circular spotlight hole inside dark veil."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 1920, 1080
  cx, cy, radius = w // 2, h // 2, 168
  r, g, b = hex_to_tuple(bg_hex)

  mask = Image.new("L", (w, h), 228)
  mdraw = ImageDraw.Draw(mask)
  mdraw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=0)
  mask = mask.filter(ImageFilter.GaussianBlur(radius=28))

  veil = Image.new("RGBA", (w, h), (r, g, b, 255))
  veil.putalpha(mask)
  if ring_hex:
    rc = hex_to_tuple(ring_hex)
    ring = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(ring).ellipse((cx - radius - 8, cy - radius - 8, cx + radius + 8, cy + radius + 8), outline=rc + (88,), width=2)
    veil = Image.alpha_composite(veil, ring)
  dest.parent.mkdir(parents=True, exist_ok=True)
  veil.save(dest, "PNG")
  return str(dest)


def render_cinnabar_seal_png(out_path: Path | str, glyph: str = "印", intaglio: bool = False) -> str:
  """Carved traditional vermilion cinnabar seal stamp PNG (relief or intaglio)."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  sz = 160
  img = Image.new("RGBA", (sz, sz), (0, 0, 0, 0))
  d = ImageDraw.Draw(img)
  red = (168, 34, 30, 232)
  ivory = (250, 246, 238, 240)
  txt = str(glyph or "印").strip()[:4]
  txt_col = ivory if intaglio else red
  if intaglio:
    d.rounded_rectangle((10, 10, sz - 10, sz - 10), radius=14, fill=red)
    d.rounded_rectangle((20, 20, sz - 20, sz - 20), radius=10, outline=ivory, width=3)
  else:
    d.rounded_rectangle((10, 10, sz - 10, sz - 10), radius=10, outline=red, width=7)
    d.rounded_rectangle((22, 22, sz - 22, sz - 22), radius=6, outline=red, width=2)
  if len(txt) >= 3:
    # Traditional 2x2 Chinese square seal grid (right-to-left vertical pairs: [0,1] right, [2,3] left)
    fnt = _load_pil_font(44, "STZhongsong", bold_variation=True)
    positions = [(108, 54), (108, 106), (52, 54), (52, 106)]
    for ch, (px_c, py_c) in zip(txt[:4], positions):
      d.text((px_c, py_c), ch, fill=txt_col, font=fnt, anchor="mm")
  else:
    fnt = _load_pil_font(66 if len(txt) == 1 else 54, "STZhongsong", bold_variation=True)
    d.text((sz // 2, sz // 2), txt, fill=txt_col, font=fnt, anchor="mm")
  dest.parent.mkdir(parents=True, exist_ok=True)
  img.save(dest, "PNG")
  return str(dest)


def render_wave_papercut_png(out_path: Path | str, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """Layered curved paper-cut wave accent along right margin."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)

  layers = [
      (0.72, 48, 0.25, _blend_rgb(bg_c, acc, 0.20 if is_dark else 0.14), 205),
      (0.81, 40, 1.35, _blend_rgb(bg_c, sec, 0.26 if is_dark else 0.18), 220),
      (0.89, 32, 2.40, _blend_rgb(bg_c, acc, 0.38 if is_dark else 0.28), 240),
  ]
  for x_frac, amp, phase, col, al in layers:
    pts: list[tuple[float, float]] = [(w + 4, -4)]
    for k in range(37):
      u = k / 36.0
      yy = u * h
      xx = w * x_frac + math.sin(u * math.pi * 2.15 + phase) * amp + math.cos(u * math.pi * 1.1 + phase * 0.5) * (amp * 0.42)
      pts.append((xx, yy))
    pts.append((w + 4, h + 4))
    sh = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(sh).polygon([(px_v - 8, py_v + 3) for px_v, py_v in pts], fill=(0, 0, 0, 56 if is_dark else 32))
    canvas = Image.alpha_composite(canvas, sh.filter(ImageFilter.GaussianBlur(radius=8)))
    ly = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(ly).polygon(pts, fill=col + (al,))
    ImageDraw.Draw(ly).line(pts[1:-1], fill=(255, 255, 255, 42 if is_dark else 84), width=2)
    canvas = Image.alpha_composite(canvas, ly)

  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_chinese_window_png(out_path: Path | str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """Delicate octagonal moon-window & Hui-wen corner lattice frame watermark."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(canvas)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  a_main = 56 if is_dark else 46
  a_sub = 34 if is_dark else 28

  draw.rectangle((26, 44, w - 26, h - 44), outline=acc + (a_main,), width=2)
  draw.rectangle((34, 52, w - 34, h - 52), outline=sec + (a_sub,), width=1)
  for cx, cy, sx, sy in [(34, 52, 1, 1), (w - 34, 52, -1, 1), (34, h - 52, 1, -1), (w - 34, h - 52, -1, -1)]:
    pts = [
        (cx, cy + sy * 34),
        (cx + sx * 12, cy + sy * 34),
        (cx + sx * 12, cy + sy * 12),
        (cx + sx * 34, cy + sy * 12),
        (cx + sx * 34, cy),
    ]
    draw.line(pts, fill=acc + (a_main + 20,), width=2)

  ocx, ocy, rad = w - 120, h // 2, 168
  for r_mul, col, al, wd in [(1.0, acc, a_main, 2), (0.86, sec, a_sub, 1), (0.62, acc, a_sub, 1)]:
    rr = rad * r_mul
    oct_pts = [
        (ocx + rr * math.cos(math.pi / 8 + k * math.pi / 4), ocy + rr * math.sin(math.pi / 8 + k * math.pi / 4))
        for k in range(8)
    ]
    draw.polygon(oct_pts, outline=col + (al,), width=wd)
  for k in range(4):
    ang = k * math.pi / 2
    px_c = ocx + math.cos(ang) * 44
    py_c = ocy + math.sin(ang) * 44
    draw.ellipse((px_c - 42, py_c - 42, px_c + 42, py_c + 42), outline=sec + (a_sub,), width=1)

  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_spotlight_beam_png(out_path: Path | str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """Circular aperture casting a restrained feathered triangular light cone."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  warm = (242, 200, 108) if is_dark else sec
  ox, oy = 804, 102

  beam = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  bdraw = ImageDraw.Draw(beam)
  bdraw.polygon([(ox - 12, oy - 16), (ox + 16, oy + 14), (490, 520), (220, 310)], fill=warm + (34 if is_dark else 20,))
  bdraw.polygon([(ox - 6, oy - 8), (ox + 8, oy + 6), (510, 470), (320, 320)], fill=acc + (28 if is_dark else 16,))
  canvas = Image.alpha_composite(canvas, beam.filter(ImageFilter.GaussianBlur(radius=22)))

  cdraw = ImageDraw.Draw(canvas)
  cdraw.ellipse((ox - 20, oy - 20, ox + 20, oy + 20), outline=warm + (205 if is_dark else 175,), width=4)
  cdraw.ellipse((ox - 11, oy - 11, ox + 11, oy + 11), outline=(255, 252, 238, 175), width=2)
  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_brush_flourish_png(out_path: Path | str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """Expressive swept Sumi brush flourish PNG behind hero/heading zone."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(canvas)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  pts = [(110 + k * 24, int(196 + math.sin(k * 0.25) * 18 - k * 1.4)) for k in range(30)]
  for off_y, wd, col in [(0, 24, acc + (38 if is_dark else 30)), (8, 11, sec + (46 if is_dark else 34))]:
    draw.line([(x, y + off_y) for x, y in pts], fill=col, width=wd)
  canvas = canvas.filter(ImageFilter.GaussianBlur(radius=3))
  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_celadon_mountain_png(out_path: Path | str, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """Layered misty Song-style mountain horizon along lower canvas."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  for base_y, amp, freq, phase, col, al in [
      (452, 46, 2.3, 0.2, sec, 30 if is_dark else 24),
      (472, 34, 3.1, 1.4, acc, 40 if is_dark else 32),
      (490, 24, 3.8, 2.6, acc, 54 if is_dark else 42),
  ]:
    pts = [(0, h)]
    for k in range(49):
      u = k / 48.0
      yy = base_y - abs(math.sin(u * math.pi * freq + phase)) * amp - math.cos(u * math.pi * 1.3) * 10
      pts.append((u * w, yy))
    pts.append((w, h))
    ridge = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(ridge).polygon(pts, fill=col + (al,))
    canvas = Image.alpha_composite(canvas, ridge.filter(ImageFilter.GaussianBlur(radius=2)))
  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_torn_paper_png(out_path: Path | str, bg_hex: str, acc_hex: str, is_dark: bool) -> str:
  """Deckled torn Xuan-paper collage strip with soft cast shadow along right margin."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  rng = random.Random(117)
  bg = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  paper_c = (min(255, bg[0] + 14), min(255, bg[1] + 12), min(255, bg[2] + 8)) if not is_dark else acc
  pts = [(w, 0)]
  for k in range(36):
    pts.append((w * 0.87 + rng.randint(-10, 10), k * (h / 35.0)))
  pts.append((w, h))
  sh = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  ImageDraw.Draw(sh).polygon([(px0 - 6, py0 + 3) for px0, py0 in pts], fill=(0, 0, 0, 40 if is_dark else 24))
  canvas = Image.alpha_composite(canvas, sh.filter(ImageFilter.GaussianBlur(radius=5)))
  ly = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  ImageDraw.Draw(ly).polygon(pts, fill=paper_c + (48 if is_dark else 132,))
  ImageDraw.Draw(ly).line(pts[1:-1], fill=acc + (82,), width=2)
  canvas = Image.alpha_composite(canvas, ly)
  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_frosted_glass_png(out_path: Path | str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """Subtle diagonal frosted-glass architectural sheen."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  sh = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  sd = ImageDraw.Draw(sh)
  sd.polygon([(620, 40), (920, 40), (760, 490), (460, 490)], fill=(255, 255, 255, 18 if is_dark else 58))
  sd.line([(620, 40), (920, 40)], fill=acc + (78,), width=2)
  sd.line([(460, 490), (760, 490)], fill=sec + (62,), width=2)
  canvas = Image.alpha_composite(canvas, sh.filter(ImageFilter.GaussianBlur(radius=10)))
  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_sculptural_numeral_png(out_path: Path | str, num_txt: str, acc_hex: str, is_dark: bool, font_hint: str = "") -> str:
  """Large semi-transparent display numeral watermark creating depth behind cards."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 420, 280
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  fnt = _load_pil_font(220, font_hint, bold_variation=True)
  ImageDraw.Draw(canvas).text((w - 20, h // 2), num_txt, fill=acc + (28 if is_dark else 24,), font=fnt, anchor="rm")
  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_ink_splash_png(out_path: Path | str, acc_hex: str, is_dark: bool) -> str:
  """Restrained Sumi ink burst & radial droplets at bottom-right margin."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h = 320, 240
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(canvas)
  col = hex_to_tuple(acc_hex) if is_dark else (28, 30, 28)
  rng = random.Random(146)
  cx, cy = 220, 155
  draw.ellipse((cx - 32, cy - 24, cx + 32, cy + 24), fill=col + (50,))
  for k in range(16):
    ang = k * (math.pi * 2 / 16) + rng.uniform(-0.15, 0.15)
    dist = rng.uniform(36, 114)
    rad = rng.uniform(3, 10)
    dx, dy = cx + math.cos(ang) * dist, cy + math.sin(ang) * dist * 0.72
    draw.ellipse((dx - rad, dy - rad, dx + rad, dy + rad), fill=col + (rng.randint(30, 72),))
  dest.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(dest, "PNG")
  return str(dest)


def render_dual_curve_chart(chart: dict[str, Any], out_path: Path | str, tpl: dict[str, Any], dark: bool) -> str:
  """Backward-compatible wrapper: delegates to chart_renderer if available, else renders clean Pillow curve."""
  dest = _as_path(out_path)
  try:
    import chart_renderer as cr  # type: ignore
    if hasattr(cr, "render_dual_curve_chart"):
      return cr.render_dual_curve_chart(chart, dest, tpl, dark)
  except Exception:
    pass
  if not PIL_OK:
    return ""
  w, h = 1600, 820
  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)
  ink = hex_to_tuple(tpl.get("ink_dark", "#F4F3EE") if dark else tpl.get("ink_light", "#141412"))
  muted = hex_to_tuple(tpl.get("muted_dark", "#A8A69E") if dark else tpl.get("muted_light", "#5A5852"))
  acc = hex_to_tuple(tpl.get("accent_dark", "#D97F54") if dark else tpl.get("accent", "#9E3B24"))
  sec = hex_to_tuple(tpl.get("secondary_dark", "#7EC2B4") if dark else tpl.get("secondary", "#2C5E54"))
  grid_col = (ink[0], ink[1], ink[2], 28)

  f_k = _load_pil_font(26, tpl.get("font_body", "Noto Sans SC"))
  f_t = _load_pil_font(40, tpl.get("font_serif", "Noto Serif SC"), bold_variation=True)
  f_ax = _load_pil_font(24, "Consolas")
  f_lbl = _load_pil_font(26, tpl.get("font_body", "Noto Sans SC"))

  draw.text((10, 8), str(chart.get("kicker", "")), fill=acc + (255,), font=f_k)
  draw.text((10, 48), str(chart.get("title", "")), fill=ink + (255,), font=f_t)

  pL, pR, pT, pB = 96, 56, 145, 112
  pw, ph = w - pL - pR, h - pT - pB
  ser_a = [float(v) for v in chart.get("series_a", [10, 30, 60, 90])]
  ser_b = [float(v) for v in chart.get("series_b", [30, 32, 34, 35])]
  max_y = float(chart.get("max_y", max(max(ser_a, default=100), max(ser_b, default=100)) * 1.12)) or 100.0
  x_labels = chart.get("x_labels", [str(i + 1) for i in range(len(ser_a))])

  for k in range(5):
    yy = pT + ph * (k / 4.0)
    draw.line([(pL, yy), (w - pR, yy)], fill=grid_col, width=2)
    draw.text((8, yy - 13), str(int(round(max_y * (1.0 - k / 4.0)))), fill=muted + (255,), font=f_ax)

  n = max(2, len(ser_a))
  pts_a = [(pL + pw * (i / (n - 1)), pT + ph - (ser_a[i] / max_y) * ph) for i in range(len(ser_a))]
  pts_b = [(pL + pw * (i / (n - 1)), pT + ph - (ser_b[i] / max_y) * ph) for i in range(min(len(ser_b), len(ser_a)))]
  for i, xl in enumerate(x_labels[:n]):
    draw.text((pL + pw * (i / max(1, n - 1)) - 26, pT + ph + 18), str(xl), fill=muted + (255,), font=f_ax)

  if len(pts_a) >= 2:
    fill_layer = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(fill_layer).polygon(pts_a + [(pts_a[-1][0], pT + ph), (pts_a[0][0], pT + ph)], fill=acc + (28,))
    img = Image.alpha_composite(img, fill_layer)
    draw = ImageDraw.Draw(img)
  if len(pts_b) >= 2:
    for i in range(len(pts_b) - 1):
      x1, y1 = pts_b[i]
      x2, y2 = pts_b[i + 1]
      for s in range(0, 8, 2):
        draw.line(
            [(x1 + (x2 - x1) * (s / 8), y1 + (y2 - y1) * (s / 8)), (x1 + (x2 - x1) * ((s + 1) / 8), y1 + (y2 - y1) * ((s + 1) / 8))],
            fill=muted + (205,), width=4,
        )
  if len(pts_a) >= 2:
    draw.line(pts_a, fill=acc + (255,), width=7)
    for px0, py0 in pts_a:
      draw.ellipse((px0 - 6, py0 - 6, px0 + 6, py0 + 6), fill=acc + (255,))
  ly = h - 46
  draw.rectangle((pL, ly + 10, pL + 42, ly + 17), fill=acc + (255,))
  draw.text((pL + 54, ly), str(chart.get("series_a_name", "主序列")), fill=ink + (255,), font=f_lbl)
  draw.line([(pL + 320, ly + 13), (pL + 362, ly + 13)], fill=muted + (255,), width=4)
  draw.text((pL + 374, ly), str(chart.get("series_b_name", "对比基准")), fill=muted + (255,), font=f_lbl)
  dest.parent.mkdir(parents=True, exist_ok=True)
  img.save(dest, "PNG")
  return str(dest)


# ==========================================================
# GIF89a Loop Patcher & Animated Asset Renderers
# ==========================================================

def _patch_gif89a_loop(raw_bytes: bytes, delay_cs: int = 8) -> bytes:
  """Strictly parse GIF89a block framing to inject NETSCAPE2.0 infinite loop without corrupting LZW streams."""
  out = io.BytesIO()
  hdr = bytearray(raw_bytes[:13])
  hdr[4] = 0x39  # GIF89a
  out.write(hdr)

  packed = raw_bytes[10]
  gct_size = 3 * (1 << ((packed & 0x07) + 1)) if (packed & 0x80) else 0
  if gct_size:
    out.write(raw_bytes[13 : 13 + gct_size])

  out.write(bytes([0x21, 0xFF, 0x0B, 0x4E, 0x45, 0x54, 0x53, 0x43, 0x41, 0x50, 0x45, 0x32, 0x2E, 0x30, 0x03, 0x01, 0x00, 0x00, 0x00]))

  i = 13 + gct_size
  seen_gce = False
  n = len(raw_bytes)
  while i < n:
    b = raw_bytes[i]
    if b == 0x21:
      label = raw_bytes[i + 1]
      if label == 0xF9:
        out.write(bytes([0x21, 0xF9, 0x04, raw_bytes[i + 3], delay_cs & 0xFF, 0x00, raw_bytes[i + 6], 0x00]))
        i += 8
        seen_gce = True
      else:
        st = i
        i += 2
        while i < n and raw_bytes[i] != 0:
          i += 1 + raw_bytes[i]
        i += 1
        out.write(raw_bytes[st:i])
    elif b == 0x2C:
      if not seen_gce:
        out.write(bytes([0x21, 0xF9, 0x04, 0x04, delay_cs & 0xFF, 0x00, 0x00, 0x00]))
      seen_gce = False
      st = i
      ip = raw_bytes[i + 9]
      i += 10
      if ip & 0x80:
        i += 3 * (1 << ((ip & 0x07) + 1))
      i += 1
      while i < n and raw_bytes[i] != 0:
        i += 1 + raw_bytes[i]
      i += 1
      out.write(raw_bytes[st:i])
    elif b == 0x3B:
      out.write(b"\x3B")
      break
    else:
      raise ValueError(f"Invalid GIF sentinel 0x{b:02X} at offset {i}")
  return out.getvalue()


def render_gif_ending(content: dict[str, Any], out_path: Path | str, tpl: dict[str, Any], image_path: str | None = None) -> str:
  """Render smooth 24-frame infinite-loop cinematic GIF89a ending slide."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h, n_frames = 720, 405, 24
  bg_c = hex_to_tuple(tpl.get("bg_dark", "#141412"))
  acc = hex_to_tuple(tpl.get("accent_dark", "#D98A5F"))
  sec = hex_to_tuple(tpl.get("secondary_dark", "#84C2B2"))
  ink = hex_to_tuple(tpl.get("ink_dark", "#F4F2EC"))
  muted = hex_to_tuple(tpl.get("muted_dark", "#ADA99E"))

  base_photo = None
  if image_path and Path(image_path).exists():
    try:
      base_photo = cover_crop_pil(Image.open(image_path).convert("RGBA"), int(w * 1.1), int(h * 1.1))
    except OSError:
      base_photo = None

  f_eye = _load_pil_font(15, tpl.get("font_body", "Noto Sans SC"))
  f_hero = _load_pil_font(76, tpl.get("font_title", "Noto Serif SC"), bold_variation=True)
  f_sub = _load_pil_font(27, tpl.get("font_serif", "Noto Serif SC"))
  f_foot = _load_pil_font(14, tpl.get("font_body", "Noto Sans SC"))

  rng = random.Random(2026)
  motes = [
      (rng.uniform(0, w), rng.uniform(0, h), rng.uniform(1.0, 2.2), rng.uniform(0.5, 1.1), rng.uniform(0, 6.28), rng.random() > 0.45)
      for _ in range(18)
  ]

  frames: list[Any] = []
  for f in range(n_frames):
    t = f / float(n_frames)
    if base_photo is not None:
      zoom = 1.0 + 0.035 * (0.5 - 0.5 * math.cos(t * math.pi * 2))
      zw, zh = int(w * zoom), int(h * zoom)
      ox = (base_photo.width - zw) // 2
      oy = (base_photo.height - zh) // 2
      bg_crop = base_photo.crop((ox, oy, ox + zw, oy + zh)).resize((w, h), Image.Resampling.BILINEAR)
      frame = Image.alpha_composite(bg_crop, Image.new("RGBA", (w, h), bg_c + (214,)))
    else:
      frame = Image.new("RGBA", (w, h), bg_c + (255,))

    draw = ImageDraw.Draw(frame)
    for mx, my0, mr, mspd, mph, is_sec in motes:
      yy = (my0 - t * h * 0.35 * mspd) % h
      xx = mx + math.sin(t * 6.283 + mph) * 7
      al = int(42 + 88 * (0.5 + 0.5 * math.sin(t * 6.283 + mph)))
      draw.ellipse((xx - mr, yy - mr, xx + mr, yy + mr), fill=(sec if is_sec else acc) + (al,))

    pts = [
        (56 + (k / 24.0) * (w - 112), 330 - ((k / 24.0) ** 1.7) * 90 + math.sin((k / 24.0) * 6.28 - t * 6.28) * 3)
        for k in range(25)
    ]
    draw.line(pts, fill=acc + (195,), width=2)
    bp = pts[int(t * 24) % 25]
    draw.ellipse((bp[0] - 8, bp[1] - 8, bp[0] + 8, bp[1] + 8), fill=sec + (85,))
    draw.ellipse((bp[0] - 3, bp[1] - 3, bp[0] + 3, bp[1] + 3), fill=(255, 248, 232, 250))

    draw.text((w // 2, 86), str(content.get("eyebrow", "")), fill=acc + (230,), font=f_eye, anchor="mm")
    draw.text((w // 2 + 2, 166), str(content.get("hero_title", "")), fill=(0, 0, 0, 120), font=f_hero, anchor="mm")
    draw.text((w // 2, 164), str(content.get("hero_title", "")), fill=sec + (255,), font=f_hero, anchor="mm")
    draw.text((w // 2, 236), str(content.get("subtitle", "")), fill=ink + (245,), font=f_sub, anchor="mm")
    draw.text((w // 2, 366), str(content.get("footer_line", "")), fill=muted + (210,), font=f_foot, anchor="mm")
    frames.append(frame.convert("P", palette=Image.Palette.ADAPTIVE, colors=128))

  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=80, optimize=False)
  dest.parent.mkdir(parents=True, exist_ok=True)
  dest.write_bytes(_patch_gif89a_loop(buf.getvalue(), delay_cs=8))
  return str(dest)


def render_floating_mist_gif(out_path: Path | str, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """Lightweight 640x96 16-frame seamlessly drifting atmospheric mist GIF89a."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h, n_frames = 640, 96, 16
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  puff_col = (242, 240, 235) if is_dark else acc
  puff_sec = sec if is_dark else (255, 255, 255)
  puffs = [
      (40, 56, 118, 34, 1, puff_col, 28 if is_dark else 20),
      (210, 66, 148, 38, 1, puff_sec, 24 if is_dark else 22),
      (390, 58, 134, 34, 1, puff_col, 26 if is_dark else 18),
      (540, 68, 128, 36, 1, puff_sec, 22 if is_dark else 20),
      (120, 74, 108, 28, 2, puff_col, 20 if is_dark else 16),
      (470, 72, 114, 30, 2, puff_sec, 18 if is_dark else 16),
  ]
  frames: list[Any] = []
  for f in range(n_frames):
    t = f / float(n_frames)
    base = Image.new("RGBA", (w, h), bg_c + (255,))
    mist = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    md = ImageDraw.Draw(mist)
    for x0, y0, rx, ry, spd, col, al in puffs:
      cx = (x0 + t * w * spd) % w
      cy = y0 + math.sin(t * math.pi * 2 + x0 * 0.02) * 3.5
      for wrap in (-w, 0, w):
        md.ellipse((cx + wrap - rx, cy - ry, cx + wrap + rx, cy + ry), fill=col + (al,))
    comp = Image.alpha_composite(base, mist.filter(ImageFilter.GaussianBlur(radius=10))).convert("RGB")
    frames.append(comp.convert("P", palette=Image.Palette.ADAPTIVE, colors=64))
  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=110, optimize=False)
  dest.parent.mkdir(parents=True, exist_ok=True)
  dest.write_bytes(_patch_gif89a_loop(buf.getvalue(), delay_cs=11))
  return str(dest)


def render_sunburst_progress_gif(out_path: Path | str, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool, label: str = "") -> str:
  """360x360 (2x HiDPI) 16-frame 48-ray radial sweeping progress dial GIF89a."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  sz, n_frames = 360, 16
  cx = cy = sz // 2
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  dim = _blend_rgb(bg_c, (240, 240, 236) if is_dark else (30, 30, 28), 0.16)
  f_lbl = _load_pil_font(44, "Consolas")

  frames: list[Any] = []
  n_rays = 48
  for f in range(n_frames):
    head = int((f / float(n_frames)) * n_rays)
    img = Image.new("RGBA", (sz, sz), bg_c + (255,))
    draw = ImageDraw.Draw(img)
    for k in range(n_rays):
      ang = -math.pi / 2 + (k / float(n_rays)) * math.pi * 2
      dist = (k - head) % n_rays
      if dist < 14:
        fade = 1.0 - dist / 14.0
        col = sec if dist < 4 else acc
        al = int(115 + 140 * fade)
        r_in, r_out, wd = 100, 156 + int(10 * fade), 6
      else:
        col, al, r_in, r_out, wd = dim, 145, 108, 146, 4
      draw.line(
          [(cx + math.cos(ang) * r_in, cy + math.sin(ang) * r_in), (cx + math.cos(ang) * r_out, cy + math.sin(ang) * r_out)],
          fill=col + (al,), width=wd,
      )
    draw.ellipse((cx - 84, cy - 84, cx + 84, cy + 84), outline=acc + (130,), width=3)
    if label:
      draw.text((cx, cy), str(label)[:5], fill=(244, 242, 238, 235) if is_dark else acc + (245,), font=f_lbl, anchor="mm")
    frames.append(img.convert("RGB").convert("P", palette=Image.Palette.ADAPTIVE, colors=64))
  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=70, optimize=False)
  dest.parent.mkdir(parents=True, exist_ok=True)
  dest.write_bytes(_patch_gif89a_loop(buf.getvalue(), delay_cs=7))
  return str(dest)


def render_curved_filmstrip_gif(out_path: Path | str, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """840x168 (2x HiDPI) 16-frame curved-mask scrolling filmstrip GIF89a."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h, n_frames = 840, 168, 16
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  strip_bg = (22, 24, 26) if is_dark else (38, 40, 42)
  cell_w, gap = 144, 24
  period = cell_w + gap

  mask = Image.new("L", (w, h), 0)
  top_pts = [(x, 12 + int(16 * math.sin((x / float(w)) * math.pi))) for x in range(0, w + 1, 20)]
  bot_pts = [(x, h - 12 - int(16 * math.sin((x / float(w)) * math.pi))) for x in range(w, -1, -20)]
  ImageDraw.Draw(mask).polygon(top_pts + bot_pts, fill=255)

  frames: list[Any] = []
  for f in range(n_frames):
    shift = (f / float(n_frames)) * period
    bg_im = Image.new("RGBA", (w, h), bg_c + (255,))
    strip = Image.new("RGBA", (w, h), strip_bg + (255,))
    sd = ImageDraw.Draw(strip)
    for px_i in range(-period, w + period, 42):
      sx = int(px_i - shift * 0.5)
      sd.rectangle((sx, 10, sx + 18, 20), fill=bg_c + (220,))
      sd.rectangle((sx, h - 20, sx + 18, h - 10), fill=bg_c + (220,))
    for idx_c in range(-1, w // period + 3):
      fx = int(idx_c * period - shift)
      c1 = acc if idx_c % 2 == 0 else sec
      c2 = sec if idx_c % 2 == 0 else acc
      sd.rectangle((fx, 32, fx + cell_w, h - 32), fill=(30, 32, 36, 255), outline=c1 + (165,), width=2)
      sd.polygon([(fx + 8, h - 36), (fx + 48, 68), (fx + 88, 96), (fx + 132, 56), (fx + cell_w - 8, h - 36)], fill=c1 + (92,))
      sd.ellipse((fx + 20, 44, fx + 44, 68), fill=c2 + (175,))
      sd.line([(fx + 16, h - 48), (fx + cell_w - 16, h - 48)], fill=(235, 238, 240, 110), width=2)
    out = Image.composite(strip, bg_im, mask).convert("RGB")
    frames.append(out.convert("P", palette=Image.Palette.ADAPTIVE, colors=64))
  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=75, optimize=False)
  dest.parent.mkdir(parents=True, exist_ok=True)
  dest.write_bytes(_patch_gif89a_loop(buf.getvalue(), delay_cs=8))
  return str(dest)


def render_vinyl_spin_gif(out_path: Path | str, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """360x360 (2x HiDPI) 16-frame seamlessly spinning vinyl/ring disc GIF89a."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  sz, n_frames = 360, 16
  cx = cy = sz // 2
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  disc_col = (24, 24, 26) if is_dark else (32, 33, 35)

  frames: list[Any] = []
  for f in range(n_frames):
    ang0 = (f / float(n_frames)) * math.pi * 2
    img = Image.new("RGBA", (sz, sz), bg_c + (255,))
    draw = ImageDraw.Draw(img)
    draw.ellipse((28, 28, sz - 28, sz - 28), fill=disc_col + (255,), outline=acc + (190,), width=4)
    for r in (132, 116, 100, 84):
      draw.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(92, 94, 98, 108), width=2)
    for offset_ang in (0.0, math.pi):
      a_deg = math.degrees(ang0 + offset_ang)
      draw.pieslice((36, 36, sz - 36, sz - 36), start=a_deg, end=a_deg + 22, fill=(255, 255, 255, 30))
    draw.ellipse((cx - 56, cy - 56, cx + 56, cy + 56), fill=acc + (245,), outline=sec + (255,), width=4)
    draw.ellipse((cx + math.cos(ang0) * 36 - 8, cy + math.sin(ang0) * 36 - 8, cx + math.cos(ang0) * 36 + 8, cy + math.sin(ang0) * 36 + 8), fill=(255, 250, 238, 240))
    draw.ellipse((cx - 12, cy - 12, cx + 12, cy + 12), fill=bg_c + (255,))
    draw.line([(sz - 40, 44), (sz - 68, 136)], fill=sec + (210,), width=6)
    draw.ellipse((sz - 50, 34, sz - 30, 54), fill=sec + (240,))
    frames.append(img.convert("RGB").convert("P", palette=Image.Palette.ADAPTIVE, colors=64))
  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=75, optimize=False)
  dest.parent.mkdir(parents=True, exist_ok=True)
  dest.write_bytes(_patch_gif89a_loop(buf.getvalue(), delay_cs=8))
  return str(dest)


def render_rolling_credits_gif(
    content: dict[str, Any],
    out_path: Path | str,
    tpl: dict[str, Any],
    group_members: list[Any] | None = None,
) -> str:
  """640x360 24-frame film-style smooth vertical rolling credits GIF89a."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  w, h, n_frames = 640, 360, 24
  bg_c = hex_to_tuple(tpl.get("bg_dark", "#141412"))
  acc = hex_to_tuple(tpl.get("accent_dark", "#D98A5F"))
  sec = hex_to_tuple(tpl.get("secondary_dark", "#84C2B2"))
  ink = hex_to_tuple(tpl.get("ink_dark", "#F4F2EC"))
  muted = hex_to_tuple(tpl.get("muted_dark", "#ABA79D"))

  f_eye = _load_pil_font(14, tpl.get("font_body", "Noto Sans SC"))
  f_big = _load_pil_font(42, tpl.get("font_serif", "Noto Serif SC"), bold_variation=True)
  f_sub = _load_pil_font(20, tpl.get("font_serif", "Noto Serif SC"))
  f_item = _load_pil_font(16, tpl.get("font_body", "Noto Sans SC"))

  lines: list[tuple[str, Any, tuple[int, int, int]]] = [
      (str(content.get("eyebrow", "FINALE · 致谢与鸣谢")), f_eye, acc),
      (str(content.get("hero_title", "感谢聆听 · 敬请指正")), f_big, sec),
      (str(content.get("subtitle", "")), f_sub, ink),
      ("—  ·  —", f_eye, muted),
  ]
  extra_lines = list(content.get("credits_lines") or [])
  if not extra_lines and group_members:
    for m in group_members[:6]:
      if isinstance(m, dict):
        nm, rl = str(m.get("name", "")).strip(), str(m.get("role", "")).strip()
        if nm:
          extra_lines.append(f"{nm} · {rl}" if rl else f"汇报成员 · {nm}")
      elif str(m).strip():
        extra_lines.append(f"汇报成员 · {str(m).strip()}")
  if not extra_lines:
    extra_lines = ["内容策划 · 核心研究组", "视觉编排 · PPT — No AI v2.0", "数据核验 · 公开权威公报"]
  for ln in extra_lines:
    lines.append((str(ln), f_item, ink))
  if content.get("footer_line"):
    lines.append((str(content["footer_line"]), f_eye, muted))

  row_h = 44
  strip_h = max(h, len(lines) * row_h + 64)
  strip = Image.new("RGBA", (w, strip_h), (0, 0, 0, 0))
  sd = ImageDraw.Draw(strip)
  cy_cur = 36
  for txt, fnt, col in lines:
    if txt:
      sd.text((w // 2, cy_cur), txt[:34], fill=col + (245,), font=fnt, anchor="mm")
    cy_cur += row_h

  fade_band = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  fd = ImageDraw.Draw(fade_band)
  for band_y in range(68):
    al = int(255 * ((68 - band_y) / 68.0) ** 1.5)
    fd.line([(0, band_y), (w, band_y)], fill=bg_c + (al,))
    fd.line([(0, h - 1 - band_y), (w, h - 1 - band_y)], fill=bg_c + (al,))

  frames: list[Any] = []
  total_travel = strip_h + 64
  for f in range(n_frames):
    t = f / float(n_frames)
    frame = Image.new("RGBA", (w, h), bg_c + (255,))
    ImageDraw.Draw(frame).rectangle((22, 22, w - 22, h - 22), outline=acc + (64,), width=1)
    y_off = int(h * 0.22 - t * total_travel)
    frame.alpha_composite(strip, (0, y_off))
    frame.alpha_composite(strip, (0, y_off + total_travel))
    frame = Image.alpha_composite(frame, fade_band)
    frames.append(frame.convert("RGB").convert("P", palette=Image.Palette.ADAPTIVE, colors=96))
  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=85, optimize=False)
  dest.parent.mkdir(parents=True, exist_ok=True)
  dest.write_bytes(_patch_gif89a_loop(buf.getvalue(), delay_cs=9))
  return str(dest)


# ==========================================================
# Contact-Sheet Gallery Renderers
# ==========================================================

def render_template_gallery(templates: list[dict[str, Any]], out_path: Path | str) -> str:
  """Render 7x10 v2.0 contact sheet showcasing all 70 palettes (10 families x 7) with light/dark/hero swatches."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  cols = 7 if len(templates) > 40 else 5
  rows = max(1, math.ceil(len(templates) / cols))
  cw, ch, pad = 264, 122, 12
  w = cols * cw + (cols + 1) * pad
  h = 78 + rows * ch + (rows + 1) * pad
  img = Image.new("RGB", (w, h), (18, 18, 16))
  draw = ImageDraw.Draw(img)
  f_hdr = _load_pil_font(23, "Noto Sans SC", bold_variation=True)
  f_id = _load_pil_font(12, "Consolas")
  f_nm = _load_pil_font(15, "Noto Sans SC", bold_variation=True)
  f_tag = _load_pil_font(10.5, "Noto Sans SC")
  draw.text(
      (pad, 24),
      f"PPT — No AI v2.0 · {len(templates)} Curated Palettes (10 Families × 7 · Light / Dark / Hero · WCAG Verified)",
      fill=(244, 242, 236), font=f_hdr,
  )

  fam_zh = {
      "editorial-magazine": "杂志",
      "swiss-modernism": "瑞士",
      "architectural-monograph": "建筑",
      "eastern-epigraphy": "金石",
      "keynote-industrial": "工业",
      "academic-prestige": "学术",
      "cinema-documentary": "纪实",
      "bold-poster-studio": "海报",
      "museum-botanical": "博物",
      "executive-consulting": "咨询",
  }
  for idx, t in enumerate(templates):
    c = idx % cols
    r = idx // cols
    x = pad + c * (cw + pad)
    y = 78 + pad + r * (ch + pad)
    is_d = t.get("default_theme") == "dark"
    bg = hex_to_tuple(t.get("bg_dark", "#141412") if is_d else t.get("bg_light", "#F6F4EF"))
    ink = hex_to_tuple(t.get("ink_dark", "#F5F3EE") if is_d else t.get("ink_light", "#161513"))
    acc = hex_to_tuple(t.get("accent_dark", "#D98A5F") if is_d else t.get("accent", "#9E3B24"))
    sec = hex_to_tuple(t.get("secondary_dark", "#84C2B2") if is_d else t.get("secondary", "#2C5E54"))
    hero = hex_to_tuple(t.get("hero_bg", tuple_to_hex(acc)))
    draw.rectangle((x, y, x + cw, y + ch), fill=bg, outline=(72, 72, 68), width=1)
    draw.rectangle((x, y, x + cw, y + 6), fill=hero)
    draw.text((x + 12, y + 16), str(t.get("id", ""))[:26], fill=acc, font=f_id)
    draw.text((x + 12, y + 40), str(t.get("name", ""))[:15], fill=ink, font=f_nm)

    btxt = fam_zh.get(str(t.get("family", "")), str(t.get("family", ""))[:4])
    draw.rounded_rectangle((x + cw - 52, y + 84, x + cw - 12, y + 106), radius=4, fill=hero)
    hero_ink_c = hex_to_tuple(t.get("hero_ink", "#FAF9F6"))
    draw.text((x + cw - 32, y + 95), btxt, fill=hero_ink_c, font=f_tag, anchor="mm")

    # 5 swatches: bg, ink, hero_bg, accent, secondary
    for si, sw in enumerate([bg, ink, hero, acc, sec]):
      sx = x + 12 + si * 28
      draw.rectangle((sx, y + 84, sx + 22, y + 106), fill=sw, outline=(120, 118, 112))

  dest.parent.mkdir(parents=True, exist_ok=True)
  img.save(dest, "PNG")
  return str(dest)


def render_effects_gallery(effects: list[dict[str, Any]], out_path: Path | str) -> str:
  """Render contact sheet for effects catalog."""
  if not PIL_OK:
    return ""
  dest = _as_path(out_path)
  cols = 6
  rows = max(1, math.ceil(len(effects) / cols))
  cw, ch, pad = 278, 108, 11
  w = cols * cw + (cols + 1) * pad
  h = 74 + rows * ch + (rows + 1) * pad
  img = Image.new("RGB", (w, h), (16, 17, 18))
  draw = ImageDraw.Draw(img)
  f_hdr = _load_pil_font(22, "Noto Sans SC", bold_variation=True)
  f_id = _load_pil_font(11.5, "Consolas")
  f_nm = _load_pil_font(15, "Noto Sans SC", bold_variation=True)
  f_sub = _load_pil_font(11, "Noto Sans SC")
  gif_cnt = sum(1 for e in effects if e.get("delivery") == "gif")
  nat_cnt = len(effects) - gif_cnt
  draw.text(
      (pad, 22),
      f"PPT — No AI v2.0 · {len(effects)} Effects Gallery ({nat_cnt} Native + {gif_cnt} GIF · De-AI-ified)",
      fill=(242, 240, 236), font=f_hdr,
  )

  stage_labels = {"opening": "① 开场", "setup": "② 铺垫", "development": "③ 展开", "climax": "④ 高潮", "ending": "⑤ 结尾"}
  for idx, e in enumerate(effects):
    col_i = idx % cols
    row_i = idx // cols
    x = pad + col_i * (cw + pad)
    y = 74 + pad + row_i * (ch + pad)
    acc = hex_to_tuple(e.get("accent", "#9E3B24"))
    is_gif = e.get("delivery") == "gif"
    draw.rectangle((x, y, x + cw, y + ch), fill=(24, 25, 27), outline=(52, 54, 58), width=1)
    draw.rectangle((x, y, x + 5, y + ch), fill=acc)
    badge_bg = (154, 68, 22) if is_gif else (30, 62, 54)
    badge_fg = (254, 243, 199) if is_gif else (196, 236, 218)
    draw.rounded_rectangle((x + cw - 46, y + 10, x + cw - 10, y + 29), radius=4, fill=badge_bg)
    draw.text((x + cw - 28, y + 19), "GIF" if is_gif else "原生", fill=badge_fg, font=f_sub, anchor="mm")

    draw.text((x + 13, y + 12), f"#{int(e.get('num', idx + 1)):02d} {str(e.get('id', ''))[:20]}", fill=acc, font=f_id)
    draw.text((x + 13, y + 36), str(e.get("name_zh", ""))[:13], fill=(244, 242, 238), font=f_nm)
    draw.text((x + 13, y + 63), str(e.get("name_en", ""))[:28], fill=(156, 158, 162), font=f_id)
    st_zh = stage_labels.get(str(e.get("stage", "")), str(e.get("stage", "")))
    tag_art = " · 材质" if e.get("painting") else ""
    draw.text((x + 13, y + 84), f"{st_zh}{tag_art}", fill=(186, 188, 192), font=f_sub)

  dest.parent.mkdir(parents=True, exist_ok=True)
  img.save(dest, "PNG")
  return str(dest)
