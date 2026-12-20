# -*- coding: utf-8 -*-
"""Publication-grade 2x supersampled transparent RGBA chart renderer for PPT — No AI v2.0.

All charts render on transparent RGBA backgrounds at 2x resolution and downsample via LANCZOS
for crisp subpixel anti-aliasing on light, dark, and solid hero surfaces. Fonts resolve through
typography_engine.resolve_font_path so Chinese labels never fall back to missing-glyph tofu boxes.
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

import typography_engine as typo
from slide_primitives import hex_to_tuple

PIL_OK = False
try:
  from PIL import Image, ImageDraw, ImageFont
  PIL_OK = True
except ImportError:
  pass


def _has_cjk(text: str) -> bool:
  return any(ord(ch) > 127 for ch in str(text or ""))


def _blend_rgb(a: tuple[int, int, int], b: tuple[int, int, int], t: float) -> tuple[int, int, int]:
  tt = max(0.0, min(1.0, float(t)))
  return (
      int(round(a[0] + (b[0] - a[0]) * tt)),
      int(round(a[1] + (b[1] - a[1]) * tt)),
      int(round(a[2] + (b[2] - a[2]) * tt)),
  )


def _extract_palette(colors: Any, dark: bool = False) -> dict[str, Any]:
  """Accept ThemeColors dataclass, v1/v2 template dict, or custom color dict seamlessly."""
  if hasattr(colors, "ink_hx") and hasattr(colors, "acc_hx"):
    bg = hex_to_tuple(colors.bg_hx)
    ink = hex_to_tuple(colors.ink_hx)
    muted = hex_to_tuple(colors.muted_hx)
    acc = hex_to_tuple(colors.acc_hx)
    sec = hex_to_tuple(colors.sec_hx)
    line = hex_to_tuple(colors.line_hx)
    is_dark = bool(getattr(colors, "is_dark", dark))
    is_hero = bool(getattr(colors, "is_hero", False))
  elif isinstance(colors, dict):
    if "ink_hx" in colors and "acc_hx" in colors:
      bg = hex_to_tuple(colors.get("bg_hx", "#111210" if dark else "#F6F5F1"))
      ink = hex_to_tuple(colors["ink_hx"])
      muted = hex_to_tuple(colors.get("muted_hx", "#9A9A95" if dark else "#5E5D58"))
      acc = hex_to_tuple(colors["acc_hx"])
      sec = hex_to_tuple(colors.get("sec_hx", "#7BA7D4" if dark else "#1A3A5C"))
      line = hex_to_tuple(colors.get("line_hx", "#2E302B" if dark else "#D6D3C9"))
      is_dark = bool(colors.get("is_dark", dark))
      is_hero = bool(colors.get("is_hero", False))
    else:
      bg = hex_to_tuple(colors.get("bg_dark" if dark else "bg_light", "#111210" if dark else "#F6F5F1"))
      ink = hex_to_tuple(colors.get("ink_dark" if dark else "ink_light", "#F4F3EE" if dark else "#121210"))
      muted = hex_to_tuple(colors.get("muted_dark" if dark else "muted_light", "#A3A096" if dark else "#55534D"))
      acc = hex_to_tuple(colors.get("accent_dark" if dark else "accent", "#F06443" if dark else "#D93F1C"))
      sec = hex_to_tuple(colors.get("secondary_dark" if dark else "secondary", "#7BA7D4" if dark else "#1A3A5C"))
      line_def = _blend_rgb(bg, ink, 0.18 if dark else 0.14)
      raw_line = colors.get("line_dark" if dark else "line_light")
      line = hex_to_tuple(raw_line) if raw_line else line_def
      is_dark = bool(dark)
      is_hero = False
  else:
    bg = (18, 18, 16) if dark else (246, 245, 241)
    ink = (244, 243, 238) if dark else (18, 18, 16)
    muted = (163, 160, 150) if dark else (85, 83, 77)
    acc = (240, 100, 67) if dark else (217, 63, 28)
    sec = (123, 167, 212) if dark else (26, 58, 92)
    line = _blend_rgb(bg, ink, 0.18 if dark else 0.14)
    is_dark = bool(dark)
    is_hero = False

  if is_hero:
    muted = _blend_rgb(ink, bg, 0.25)
    line = _blend_rgb(ink, bg, 0.62)
    acc_draw = ink
    sec_draw = _blend_rgb(ink, bg, 0.32)
  else:
    acc_draw = acc
    sec_draw = sec

  return {
      "bg": bg,
      "ink": ink,
      "muted": muted,
      "acc": acc_draw,
      "sec": sec_draw,
      "line": line,
      "is_dark": is_dark,
      "is_hero": is_hero,
  }


def _load_font(size_px: int, text_sample: str = "", typography: dict[str, str] | None = None, role: str = "body") -> Any:
  if not PIL_OK:
    return None
  t = typography or {}
  need_cjk = _has_cjk(text_sample)
  if need_cjk:
    hint = {
        "title": t.get("cjk_serif") or t.get("cjk_display") or "Noto Serif SC SemiBold",
        "bold": t.get("cjk_display") or "Noto Sans SC Black",
        "body": t.get("cjk_body") or "Noto Sans SC",
    }.get(role, t.get("cjk_body") or "Noto Sans SC")
  else:
    hint = {
        "kpi": t.get("latin_kpi") or "Bahnschrift SemiBold",
        "mono": t.get("latin_mono") or "Consolas",
        "title": t.get("latin_serif") or t.get("latin_display") or "Bahnschrift SemiBold",
        "bold": t.get("latin_kpi") or "Bahnschrift SemiBold",
        "body": t.get("latin_body") or "Segoe UI",
    }.get(role, t.get("latin_kpi") or "Bahnschrift")

  fpath = typo.resolve_font_path(hint)
  if not fpath:
    # Guaranteed CJK fallback if Latin hint didn't match a file
    fpath = typo.resolve_font_path("Noto Sans SC" if need_cjk else "Arial")
  if fpath:
    try:
      fnt = ImageFont.truetype(fpath, size=max(10, int(round(size_px))))
      # Variable fonts (NotoSansSC-VF / NotoSerifSC-VF) open at Thin/ExtraLight by default in FreeType.
      # Pin optical weight cleanly so chart titles and labels read with publication crispness.
      if hasattr(fnt, "get_variation_axes") and hasattr(fnt, "set_variation_by_axes"):
        try:
          axes = fnt.get_variation_axes()
          if axes:
            target_wght = 700 if role in ("bold", "title", "kpi") else 450
            vals = []
            for ax in axes:
              ax_name = str(ax.get("name", b"")).lower()
              lo, hi, default = float(ax["minimum"]), float(ax["maximum"]), float(ax["default"])
              if "wght" in ax_name or "weight" in ax_name:
                vals.append(max(lo, min(hi, float(target_wght))))
              else:
                vals.append(default)
            fnt.set_variation_by_axes(vals)
        except Exception:
          pass
      return fnt
    except OSError:
      pass
  return ImageFont.load_default()


def _text_width(draw: Any, text: str, font: Any) -> float:
  try:
    return float(draw.textlength(text, font=font))
  except Exception:
    bb = draw.textbbox((0, 0), text, font=font)
    return float(bb[2] - bb[0])


def _truncate_px(draw: Any, text: str, font: Any, max_w: float) -> str:
  s = " ".join(str(text or "").split())
  if _text_width(draw, s, font) <= max_w:
    return s
  while len(s) > 2 and _text_width(draw, s + "…", font) > max_w:
    s = s[:-1]
  return s.rstrip() + "…"


def _nice_max_and_step(raw_max: float, segments: int = 4) -> tuple[float, float]:
  """Pick clean publication-grade round Y-axis ceiling and tick step (e.g. 100/25, 120/30, 80/20)."""
  val = max(1e-3, float(raw_max))
  rough_step = val / float(segments)
  mag = 10.0 ** math.floor(math.log10(rough_step))
  norm = rough_step / mag
  for cand in (1.0, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0):
    if norm <= cand:
      step = cand * mag
      return step * segments, step
  step = 10.0 * mag
  return step * segments, step


def _format_tick(val: float, step: float, unit: str) -> str:
  if abs(val) < 1e-6:
    num_s = "0"
  elif step >= 1.0 and abs(val - round(val)) < 1e-4:
    num_s = f"{int(round(val)):,}"
  elif step >= 0.1:
    num_s = f"{val:,.1f}".rstrip("0").rstrip(".")
  else:
    num_s = f"{val:,.2f}".rstrip("0").rstrip(".")
  return f"{num_s}{unit}"


def _format_num(val: float, decimals: int | None = None) -> str:
  if decimals is not None:
    return f"{val:.{decimals}f}"
  if abs(val - round(val)) < 1e-6:
    return f"{int(round(val)):,}"
  if abs(val) >= 100:
    return f"{val:,.1f}"
  return f"{val:.1f}"


def _smooth_curve_points(pts: list[tuple[float, float]], steps_per_seg: int = 18, y_min: float | None = None, y_max: float | None = None) -> list[tuple[float, float]]:
  """Catmull-Rom spline with vertical clamping so curves look silky without false overshoot."""
  if len(pts) < 3:
    return list(pts)
  out: list[tuple[float, float]] = []
  n = len(pts)
  for i in range(n - 1):
    p0 = pts[max(0, i - 1)]
    p1 = pts[i]
    p2 = pts[i + 1]
    p3 = pts[min(n - 1, i + 2)]
    seg_lo = min(p1[1], p2[1])
    seg_hi = max(p1[1], p2[1])
    # Strictly monotone segment clamp prevents ugly bounces on flat plateaus
    for k in range(steps_per_seg):
      u = k / float(steps_per_seg)
      u2 = u * u
      u3 = u2 * u
      x = 0.5 * (
          (2.0 * p1[0])
          + (-p0[0] + p2[0]) * u
          + (2.0 * p0[0] - 5.0 * p1[0] + 4.0 * p2[0] - p3[0]) * u2
          + (-p0[0] + 3.0 * p1[0] - 3.0 * p2[0] + p3[0]) * u3
      )
      y = 0.5 * (
          (2.0 * p1[1])
          + (-p0[1] + p2[1]) * u
          + (2.0 * p0[1] - 5.0 * p1[1] + 4.0 * p2[1] - p3[1]) * u2
          + (-p0[1] + 3.0 * p1[1] - 3.0 * p2[1] + p3[1]) * u3
      )
      y = max(seg_lo, min(seg_hi, y))
      if y_min is not None:
        y = max(y_min, y)
      if y_max is not None:
        y = min(y_max, y)
      out.append((x, y))
  out.append(pts[-1])
  return out


def _draw_vertical_gradient_fill(
    base_img: Any,
    curve_pts: list[tuple[float, float]],
    baseline_y: float,
    color_rgb: tuple[int, int, int],
    top_alpha: int = 58,
) -> Any:
  """Composite a soft vertical linear-fade area fill beneath curve_pts."""
  if len(curve_pts) < 2:
    return base_img
  w, h = base_img.size
  top_y = int(max(0, min(p[1] for p in curve_pts)))
  bot_y = int(min(h, math.ceil(baseline_y)))
  if bot_y <= top_y:
    return base_img

  mask = Image.new("L", (w, h), 0)
  poly = curve_pts + [(curve_pts[-1][0], baseline_y), (curve_pts[0][0], baseline_y)]
  ImageDraw.Draw(mask).polygon(poly, fill=255)

  grad = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  gdraw = ImageDraw.Draw(grad)
  span = max(1.0, float(bot_y - top_y))
  for yy in range(top_y, bot_y + 1):
    t = 1.0 - (yy - top_y) / span
    al = int(round(top_alpha * (t ** 1.35)))
    if al > 0:
      gdraw.line([(0, yy), (w, yy)], fill=color_rgb + (al,))

  # Combine mask and vertical fade alpha via paste
  empty = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  masked_grad = Image.composite(grad, empty, mask)
  return Image.alpha_composite(base_img, masked_grad)


def _draw_dashed_polyline(
    draw: Any,
    pts: list[tuple[float, float]],
    fill: tuple[int, int, int, int],
    width: int = 4,
    dash_len: float = 16.0,
    gap_len: float = 11.0,
) -> None:
  if len(pts) < 2:
    return
  drawing = True
  rem = dash_len
  for i in range(len(pts) - 1):
    x1, y1 = pts[i]
    x2, y2 = pts[i + 1]
    seg_len = math.hypot(x2 - x1, y2 - y1)
    if seg_len < 1e-3:
      continue
    ux, uy = (x2 - x1) / seg_len, (y2 - y1) / seg_len
    pos = 0.0
    while pos < seg_len:
      step = min(rem, seg_len - pos)
      if drawing:
        sx, sy = x1 + ux * pos, y1 + uy * pos
        ex, ey = x1 + ux * (pos + step), y1 + uy * (pos + step)
        draw.line([(sx, sy), (ex, ey)], fill=fill, width=width)
      pos += step
      rem -= step
      if rem <= 1e-3:
        drawing = not drawing
        rem = dash_len if drawing else gap_len


def _save_supersampled(img_2x: Any, out_path: Path, logical_size: tuple[int, int]) -> str:
  final = img_2x.resize(logical_size, Image.Resampling.LANCZOS)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  final.save(out_path, format="PNG", optimize=True)
  return str(out_path)


def render_dual_curve_chart(
    chart: dict[str, Any],
    out_path: Path,
    colors: Any,
    typography: dict[str, str] | None = None,
    dark: bool = False,
) -> str:
  """Render publication-grade 2x supersampled dual-curve comparison chart (transparent RGBA PNG).

  Backward-compatible keys:
    kicker, title, x_labels, series_a_name, series_a, series_b_name, series_b,
    max_y, cross_idx, highlight_label, unit
  """
  if not PIL_OK:
    return ""
  lw, lh = 1040, 520
  w, h = lw * 2, lh * 2
  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)
  pal = _extract_palette(colors, dark=dark)

  kicker = str(chart.get("kicker") or "").strip()
  title = str(chart.get("title") or "").strip()
  unit = str(chart.get("unit") or "").strip()

  f_k = _load_font(26, kicker, typography, role="bold")
  f_t = _load_font(42, title, typography, role="title")
  f_ax = _load_font(26, "0123456789", typography, role="mono")
  f_xl = _load_font(26, " ".join(str(x) for x in chart.get("x_labels", [])), typography, role="body")
  f_lbl = _load_font(28, str(chart.get("series_a_name", "")) + str(chart.get("highlight_label", "")), typography, role="body")

  header_h = 28
  if kicker:
    draw.text((24, 16), kicker.upper(), fill=pal["acc"] + (245,), font=f_k)
    header_h = 60
  if title:
    draw.text((24, header_h), title, fill=pal["ink"] + (255,), font=f_t)
    header_h += 72

  pL, pR, pT, pB = 112, 84, max(64, header_h + 36), 144
  pw, ph = w - pL - pR, h - pT - pB
  baseline_y = pT + ph

  ser_a = [float(v) for v in (chart.get("series_a") or [12, 28, 54, 86])]
  ser_b = [float(v) for v in (chart.get("series_b") or [])]
  all_vals = ser_a + ser_b
  if chart.get("max_y"):
    max_y = max(1e-3, float(chart["max_y"]))
    tick_step = max_y / 4.0
  else:
    max_y, tick_step = _nice_max_and_step(max(all_vals, default=100.0) * 1.12, segments=4)
  x_labels = list(chart.get("x_labels") or [str(i + 1) for i in range(len(ser_a))])

  # Minimal horizontal gridlines ONLY (zero vertical clutter)
  for k in range(5):
    frac = k / 4.0
    yy = pT + ph * frac
    is_base = (k == 4)
    gcol = pal["ink"] + (95,) if is_base else pal["line"] + (130 if not pal["is_dark"] else 92,)
    draw.line([(pL, yy), (w - pR, yy)], fill=gcol, width=3 if is_base else 2)
    val = max_y * (1.0 - frac)
    txt_v = _format_tick(val, tick_step, unit)
    tw_v = _text_width(draw, txt_v, f_ax)
    draw.text((pL - 22 - tw_v, yy - 15), txt_v, fill=pal["muted"] + (235,), font=f_ax)

  n = max(2, len(ser_a), len(ser_b))
  pts_a = [(pL + pw * (i / float(n - 1)), baseline_y - (ser_a[i] / max_y) * ph) for i in range(len(ser_a))]
  pts_b = [(pL + pw * (i / float(n - 1)), baseline_y - (ser_b[i] / max_y) * ph) for i in range(len(ser_b))]

  # X-axis labels centered cleanly under ticks
  for i, xl in enumerate(x_labels[:n]):
    xx = pL + pw * (i / float(max(1, n - 1)))
    s_xl = str(xl)
    tw_x = _text_width(draw, s_xl, f_xl)
    draw.text((xx - tw_x / 2.0, baseline_y + 24), s_xl, fill=pal["muted"] + (240,), font=f_xl)

  use_smooth = bool(chart.get("smooth", True))
  curve_a = _smooth_curve_points(pts_a, y_min=pT - 8, y_max=baseline_y) if use_smooth else pts_a
  curve_b = _smooth_curve_points(pts_b, y_min=pT - 8, y_max=baseline_y) if use_smooth else pts_b

  # Soft vertical-fade gradient under primary series
  if len(curve_a) >= 2:
    img = _draw_vertical_gradient_fill(img, curve_a, baseline_y, pal["acc"], top_alpha=54 if not pal["is_hero"] else 42)
    draw = ImageDraw.Draw(img)

  # Benchmark dashed line
  if len(curve_b) >= 2:
    _draw_dashed_polyline(draw, curve_b, fill=pal["muted"] + (210,), width=5, dash_len=20.0, gap_len=13.0)
    for px0, py0 in pts_b:
      draw.ellipse((px0 - 6, py0 - 6, px0 + 6, py0 + 6), fill=pal["muted"] + (210,))

  # Primary solid stroke & crisp nodes
  if len(curve_a) >= 2:
    draw.line(curve_a, fill=pal["acc"] + (255,), width=9, joint="curve")
    for px0, py0 in pts_a:
      draw.ellipse((px0 - 9, py0 - 9, px0 + 9, py0 + 9), fill=pal["acc"] + (255,))
      draw.ellipse((px0 - 4, py0 - 4, px0 + 4, py0 + 4), fill=pal["bg"] + (240,))

  # Highlight crossover / inflection marker
  if pts_a:
    ci = float(chart.get("cross_idx", len(pts_a) - 1))
    i0 = min(len(pts_a) - 1, max(0, int(math.floor(ci))))
    i1 = min(len(pts_a) - 1, i0 + 1)
    fr = ci - i0
    cx = pts_a[i0][0] + (pts_a[i1][0] - pts_a[i0][0]) * fr
    cy = pts_a[i0][1] + (pts_a[i1][1] - pts_a[i0][1]) * fr
    draw.ellipse((cx - 32, cy - 32, cx + 32, cy + 32), fill=pal["sec"] + (48,), outline=pal["sec"] + (225,), width=4)
    draw.ellipse((cx - 12, cy - 12, cx + 12, cy + 12), fill=pal["sec"] + (255,))

    hl = str(chart.get("highlight_label") or "").strip()
    if hl:
      f_hl = _load_font(28, hl, typography, role="bold")
      hl_w = _text_width(draw, hl, f_hl)
      # Place callout cleanly ABOVE the curve (never crossing rising lines!)
      ly = max(pT + 4, cy - 118)
      lx = cx - hl_w / 2.0
      if lx < pL + 12:
        lx = pL + 12
      elif lx + hl_w > w - pR - 8:
        lx = w - pR - 8 - hl_w
      # Check if label's right edge would crowd rising curve segment; nudge left if ascending
      if i1 > i0 and pts_a[i1][1] < pts_a[i0][1]:
        lx = max(pL + 12, cx - hl_w - 22)
      anchor_x = max(lx + 10, min(lx + hl_w - 10, cx))
      draw.line([(cx, cy - 30), (anchor_x, ly + 42)], fill=pal["sec"] + (195,), width=3)
      draw.text((lx, ly), hl, fill=pal["sec"] + (255,), font=f_hl)

  # Clean bottom inline legend (no borders, no boxes)
  ly = h - 54
  name_a = str(chart.get("series_a_name") or "主序列")
  name_b = str(chart.get("series_b_name") or "对比基准")
  draw.rounded_rectangle((pL, ly + 12, pL + 56, ly + 22), radius=5, fill=pal["acc"] + (255,))
  draw.text((pL + 72, ly), name_a, fill=pal["ink"] + (250,), font=f_lbl)
  if ser_b:
    next_x = pL + 72 + _text_width(draw, name_a, f_lbl) + 72
    _draw_dashed_polyline(draw, [(next_x, ly + 17), (next_x + 56, ly + 17)], fill=pal["muted"] + (225,), width=5, dash_len=14, gap_len=9)
    draw.text((next_x + 72, ly), name_b, fill=pal["muted"] + (240,), font=f_lbl)

  return _save_supersampled(img, out_path, (lw, lh))


def render_bar_ranking_chart(
    chart: dict[str, Any],
    out_path: Path,
    colors: Any,
    typography: dict[str, str] | None = None,
) -> str:
  """Render crisp horizontal ranking bar chart (transparent RGBA, 2x LANCZOS).

  Expected schema:
    chart = {"unit": "%", "title"?: str, "items": [{"label": str, "value": float, "highlight"?: bool}]}
  """
  if not PIL_OK:
    return ""
  lw, lh = 1084, 680
  w, h = lw * 2, lh * 2
  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)
  pal = _extract_palette(colors)

  raw_items = list(chart.get("items") or [])[:9]
  if not raw_items:
    return ""
  items: list[dict[str, Any]] = []
  for it in raw_items:
    try:
      val = float(it.get("value", 0))
    except (TypeError, ValueError):
      val = 0.0
    items.append({
        "label": str(it.get("label") or it.get("name") or ""),
        "value": max(0.0, val),
        "highlight": bool(it.get("highlight", False)),
    })

  # Ensure at least one focal bar (highest value) when none explicitly flagged
  if not any(it["highlight"] for it in items):
    top_idx = max(range(len(items)), key=lambda i: items[i]["value"])
    items[top_idx]["highlight"] = True

  unit = str(chart.get("unit") or "").strip()
  max_val = float(chart.get("max_x") or chart.get("max_val") or max((it["value"] for it in items), default=1.0)) or 1.0
  # Leave visual breathing room at bar tail for direct data label
  scale_max = max_val * 1.04

  n = len(items)
  pL_rank = 28
  f_lbl = _load_font(34 if n <= 6 else 30, "".join(it["label"] for it in items), typography, role="body")
  f_lbl_hi = _load_font(34 if n <= 6 else 30, "".join(it["label"] for it in items), typography, role="bold")
  f_rank = _load_font(28, "01", typography, role="mono")
  f_val = _load_font(34 if n <= 6 else 30, "1234567890.", typography, role="kpi")

  header_y = 24
  chart_title = str(chart.get("title") or "").strip()
  if chart_title:
    ft = _load_font(38, chart_title, typography, role="title")
    draw.text((pL_rank, header_y), chart_title, fill=pal["ink"] + (255,), font=ft)
    header_y += 88

  # Compute clean label column width and bar area
  max_lbl_w = min(490.0, max((_text_width(draw, it["label"], f_lbl_hi) for it in items), default=180.0) + 28.0)
  lbl_x = pL_rank + 78
  bar_x0 = lbl_x + max_lbl_w + 34
  val_col_w = 210.0
  bar_max_w = max(240.0, w - bar_x0 - val_col_w - 24.0)

  avail_h = h - header_y - 44
  row_step = avail_h / float(n)
  bar_h = min(76.0, max(38.0, row_step * 0.44))

  neutral_fill = _blend_rgb(pal["muted"], pal["line"], 0.42) + (165 if not pal["is_hero"] else 115,)

  # Single whisper-clean zero baseline rule (zero vertical gridlines!)
  draw.line([(bar_x0, header_y + 12), (bar_x0, header_y + avail_h - 12)], fill=pal["line"] + (190,), width=3)

  for i, it in enumerate(items):
    cy = header_y + row_step * (i + 0.5)
    is_hi = it["highlight"]
    bw = max(14.0, (it["value"] / scale_max) * bar_max_w)

    # Editorial rank numeral
    draw.text(
        (pL_rank, cy - 16), f"{i + 1:02d}",
        fill=(pal["acc"] if is_hi else pal["muted"]) + (245 if is_hi else 170,),
        font=f_rank,
    )

    # Category label
    lf = f_lbl_hi if is_hi else f_lbl
    ltxt = _truncate_px(draw, it["label"], lf, max_lbl_w)
    draw.text(
        (lbl_x, cy - 20), ltxt,
        fill=(pal["ink"] if is_hi else pal["muted"]) + (255 if is_hi else 235,),
        font=lf,
    )

    # Horizontal bar (flush left at zero baseline, subtly rounded right tip)
    by0 = cy - bar_h / 2.0
    by1 = cy + bar_h / 2.0
    bcol = pal["acc"] + (255,) if is_hi else neutral_fill
    rad = min(bar_h * 0.22, 12.0, bw * 0.4)
    draw.rounded_rectangle((bar_x0, by0, bar_x0 + bw, by1), radius=rad, fill=bcol)
    if bw > rad * 2:
      draw.rectangle((bar_x0, by0, bar_x0 + rad, by1), fill=bcol)

    # Direct tail value label
    vstr = f"{_format_num(it['value'])}{unit}"
    draw.text(
        (bar_x0 + bw + 26, cy - 20), vstr,
        fill=(pal["acc"] if is_hi else pal["ink"]) + (255 if is_hi else 225,),
        font=f_val,
    )

    # Hairline horizontal separation guide between rows (subtle)
    if i < n - 1:
      sep_y = header_y + row_step * (i + 1)
      draw.line([(lbl_x, sep_y), (w - 24, sep_y)], fill=pal["line"] + (48,), width=2)

  return _save_supersampled(img, out_path, (lw, lh))


def _donut_segment_palette(pal: dict[str, Any], count: int) -> list[tuple[int, int, int]]:
  base_colors = [
      pal["acc"],
      pal["sec"],
      _blend_rgb(pal["ink"], pal["bg"], 0.28),
      _blend_rgb(pal["muted"], pal["bg"], 0.16),
      _blend_rgb(pal["acc"], pal["bg"], 0.46),
      _blend_rgb(pal["sec"], pal["bg"], 0.48),
  ]
  if count <= len(base_colors):
    return base_colors[:count]
  out = list(base_colors)
  while len(out) < count:
    out.append(_blend_rgb(pal["line"], pal["muted"], 0.5))
  return out


def render_donut_chart(
    segments: list[dict[str, Any]] | dict[str, Any],
    out_path: Path,
    colors: Any,
    typography: dict[str, str] | None = None,
) -> str:
  """Render ultra-refined thin donut breakdown chart (transparent RGBA, 2.5 deg gaps, hollow center)."""
  if not PIL_OK:
    return ""
  if isinstance(segments, dict):
    seg_list = list(segments.get("segments") or segments.get("items") or [])
  else:
    seg_list = list(segments or [])
  if not seg_list:
    return ""

  lw, lh = 760, 760
  w, h = lw * 2, lh * 2
  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)
  pal = _extract_palette(colors)

  vals = [max(0.0, float(s.get("value", 0) or 0)) for s in seg_list]
  total = sum(vals)
  if total <= 0:
    return ""

  cx, cy = w / 2.0, h / 2.0
  outer_r = 656.0
  ring_w = 88.0  # crisp ~13.4% ring thickness -> airy museum-grade hollow interior
  inner_r = outer_r - ring_w

  # Whisper-fine concentric interior guide ring
  guide_r = inner_r - 48.0
  draw.ellipse(
      (cx - guide_r, cy - guide_r, cx + guide_r, cy + guide_r),
      outline=pal["line"] + (76,), width=3,
  )

  # Subtle track ring behind gaps
  seg_colors = _donut_segment_palette(pal, len(seg_list))
  gap_deg = 2.5 if len(seg_list) > 1 else 0.0
  cur_ang = -90.0

  # Draw arcs on a separate layer then punch exact transparent inner circle for razor-clean edges
  ring_layer = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  rdraw = ImageDraw.Draw(ring_layer)
  bbox = (cx - outer_r, cy - outer_r, cx + outer_r, cy + outer_r)

  for i, (seg, val) in enumerate(zip(seg_list, vals)):
    sweep = (val / total) * 360.0
    if sweep <= 0.1:
      continue
    col_hx = seg.get("color")
    col = hex_to_tuple(str(col_hx)) if col_hx else seg_colors[i]
    start = cur_ang + gap_deg / 2.0
    end = cur_ang + sweep - gap_deg / 2.0
    if end <= start:
      start, end = cur_ang, cur_ang + sweep
    rdraw.pieslice(bbox, start=start, end=end, fill=col + (255,))
    cur_ang += sweep

  # Knock out interior completely transparent (for native editable hero numerals in PPTX)
  punch = Image.new("L", (w, h), 255)
  pdraw = ImageDraw.Draw(punch)
  pdraw.ellipse((cx - inner_r, cy - inner_r, cx + inner_r, cy + inner_r), fill=0)
  empty = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  clean_ring = Image.composite(ring_layer, empty, punch)
  img = Image.alpha_composite(img, clean_ring)

  # Keep typography param referenced intentionally (optional future center hint)
  _ = typography
  return _save_supersampled(img, out_path, (lw, lh))


def render_area_trend_chart(
    chart: dict[str, Any],
    out_path: Path,
    colors: Any,
    typography: dict[str, str] | None = None,
) -> str:
  """Render minimalist publication-grade single-series area trend chart (transparent RGBA, 2x LANCZOS)."""
  if not PIL_OK:
    return ""
  lw, lh = 1080, 540
  w, h = lw * 2, lh * 2
  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)
  pal = _extract_palette(colors)

  vals_raw = chart.get("values") or chart.get("series_a") or chart.get("series") or [18, 29, 44, 62, 79, 95]
  vals = [float(v) for v in vals_raw]
  if len(vals) < 2:
    vals = vals + vals
  x_labels = list(chart.get("x_labels") or [str(i + 1) for i in range(len(vals))])
  unit = str(chart.get("unit") or "").strip()
  kicker = str(chart.get("kicker") or "").strip()
  title = str(chart.get("title") or "").strip()

  f_k = _load_font(26, kicker, typography, role="bold")
  f_t = _load_font(42, title, typography, role="title")
  f_ax = _load_font(26, "0123456789", typography, role="mono")
  f_xl = _load_font(26, " ".join(str(x) for x in x_labels), typography, role="body")
  f_pt = _load_font(28, "0123456789." + unit, typography, role="kpi")

  header_h = 28
  if kicker:
    draw.text((24, 16), kicker.upper(), fill=pal["acc"] + (245,), font=f_k)
    header_h = 58
  if title:
    draw.text((24, header_h), title, fill=pal["ink"] + (255,), font=f_t)
    header_h += 72

  pL, pR, pT, pB = 112, 72, max(66, header_h + 34), 108
  pw, ph = w - pL - pR, h - pT - pB
  baseline_y = pT + ph

  min_v = float(chart.get("min_y", 0.0))
  if chart.get("max_y"):
    max_v = float(chart["max_y"])
    tick_step = max(1e-3, (max_v - min_v) / 4.0)
  else:
    top_span, tick_step = _nice_max_and_step(max(0.0, max(vals, default=100.0) - min_v) * 1.12, segments=4)
    max_v = min_v + top_span
  span = max(1e-3, max_v - min_v)

  for k in range(5):
    frac = k / 4.0
    yy = pT + ph * frac
    is_base = (k == 4)
    gcol = pal["ink"] + (95,) if is_base else pal["line"] + (120 if not pal["is_dark"] else 88,)
    draw.line([(pL, yy), (w - pR, yy)], fill=gcol, width=3 if is_base else 2)
    tick_v = max_v - span * frac
    txt_v = _format_tick(tick_v, tick_step, unit)
    tw_v = _text_width(draw, txt_v, f_ax)
    draw.text((pL - 22 - tw_v, yy - 15), txt_v, fill=pal["muted"] + (235,), font=f_ax)

  n = len(vals)
  pts = [(pL + pw * (i / float(n - 1)), baseline_y - ((vals[i] - min_v) / span) * ph) for i in range(n)]
  curve = _smooth_curve_points(pts, y_min=pT - 8, y_max=baseline_y) if bool(chart.get("smooth", True)) else pts

  # Subtle vertical gradient area fill
  img = _draw_vertical_gradient_fill(img, curve, baseline_y, pal["acc"], top_alpha=76 if not pal["is_hero"] else 48)
  draw = ImageDraw.Draw(img)

  # Crisp curve line
  draw.line(curve, fill=pal["acc"] + (255,), width=9, joint="curve")

  # Key point labels (avoid overcrowding when > 7 points)
  hi_idx = chart.get("highlight_idx")
  if hi_idx is None:
    hi_idx = max(range(n), key=lambda i: vals[i])
  hi_idx = max(0, min(n - 1, int(hi_idx)))

  label_indices = set(range(n)) if n <= 7 else {0, hi_idx, n - 1}
  for i, (px0, py0) in enumerate(pts):
    is_hi = (i == hi_idx)
    if is_hi:
      draw.ellipse((px0 - 24, py0 - 24, px0 + 24, py0 + 24), fill=pal["acc"] + (42,))
      draw.ellipse((px0 - 11, py0 - 11, px0 + 11, py0 + 11), fill=pal["acc"] + (255,))
      draw.ellipse((px0 - 5, py0 - 5, px0 + 5, py0 + 5), fill=pal["bg"] + (245,))
    else:
      draw.ellipse((px0 - 7, py0 - 7, px0 + 7, py0 + 7), fill=pal["acc"] + (235,))

    if i in label_indices:
      lbl_txt = f"{_format_num(vals[i])}{unit}"
      tw_p = _text_width(draw, lbl_txt, f_pt)
      tx = max(pL, min(w - pR - tw_p, px0 - tw_p / 2.0))
      draw.text((tx, max(pT - 42, py0 - 56)), lbl_txt, fill=(pal["acc"] if is_hi else pal["ink"]) + (255,), font=f_pt)

  # Optional callout subtitle positioned cleanly clear of the curve
  hl_lbl = str(chart.get("highlight_label") or "").strip()
  if hl_lbl:
    px_h, py_h = pts[hi_idx]
    f_hl = _load_font(26, hl_lbl, typography, role="bold")
    hl_w = _text_width(draw, hl_lbl, f_hl)
    if px_h + 38 + hl_w < w - 20:
      hx = px_h + 38
      hy = max(pT + 6, py_h - 14)
    else:
      hx = max(pL + 8, px_h - 36 - hl_w)
      hy = max(pT + 4, py_h - 104)
    draw.text((hx, hy), hl_lbl, fill=pal["muted"] + (245,), font=f_hl)

  # Sparse clean X labels
  step_x = 1 if n <= 9 else max(2, int(math.ceil(n / 6.0)))
  for i, xl in enumerate(x_labels[:n]):
    if i % step_x != 0 and i != n - 1:
      continue
    xx = pL + pw * (i / float(max(1, n - 1)))
    s_xl = str(xl)
    tw_x = _text_width(draw, s_xl, f_xl)
    draw.text((xx - tw_x / 2.0, baseline_y + 24), s_xl, fill=pal["muted"] + (240,), font=f_xl)

  return _save_supersampled(img, out_path, (lw, lh))
