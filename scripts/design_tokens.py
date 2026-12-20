# -*- coding: utf-8 -*-
"""De-AI-ified design token engine, WCAG 2.1 contrast guard, 3-surface resolver & rhythm planner.

PPT — No AI v2.0 (Wave 1 · Subagent A)
Dependencies: slide_primitives.py (ThemeColors, hex_to_tuple, tuple_to_hex, rgb)
"""

from __future__ import annotations

import colorsys
from typing import Any

from slide_primitives import ThemeColors, hex_to_tuple, rgb, tuple_to_hex

CANONICAL_FAMILIES: tuple[str, ...] = (
    "editorial-magazine",
    "swiss-modernism",
    "architectural-monograph",
    "eastern-epigraphy",
    "keynote-industrial",
    "academic-prestige",
    "cinema-documentary",
    "bold-poster-studio",
    "museum-botanical",
    "executive-consulting",
)

LEGACY_FAMILY_MAP: dict[str, str] = {
    "eastern-civic": "eastern-epigraphy",
    "hardcore-tech": "keynote-industrial",
    "swiss-consulting": "swiss-modernism",
    "academic-journal": "academic-prestige",
    "documentary-field": "cinema-documentary",
    "avant-youth": "bold-poster-studio",
    "competition-gold": "keynote-industrial",
    "international-academic": "academic-prestige",
    "world-paintings-master": "museum-botanical",
    "world-architecture-art": "architectural-monograph",
    "top300-enterprise-design": "executive-consulting",
}

DEFAULT_CHROME_BY_FAMILY: dict[str, str] = {
    "editorial-magazine": "editorial_minimal",
    "swiss-modernism": "swiss_index",
    "architectural-monograph": "museum_placard",
    "eastern-epigraphy": "vertical_rail",
    "keynote-industrial": "bottom_ticker",
    "academic-prestige": "swiss_index",
    "cinema-documentary": "full_bleed_cinema",
    "bold-poster-studio": "full_bleed_cinema",
    "museum-botanical": "museum_placard",
    "executive-consulting": "bottom_ticker",
}

DEFAULT_TRANSITION_BY_FAMILY: dict[str, str] = {
    "editorial-magazine": "editorial_magazine",
    "swiss-modernism": "kinetic_swiss",
    "architectural-monograph": "spatial_3d_stage",
    "eastern-epigraphy": "liquid_art",
    "keynote-industrial": "cinema_morph",
    "academic-prestige": "restraint_exec",
    "cinema-documentary": "dramatic_theater",
    "bold-poster-studio": "ae_motion_graphics",
    "museum-botanical": "editorial_magazine",
    "executive-consulting": "restraint_exec",
}

# Archetypes that naturally shine on specific surface modes in editorial_wave rhythm
_HERO_NATURAL_ARCHETYPES = frozenset({
    "section_hero",
    "cover_bold_poster",
    "big_statement",
})

_DARK_NATURAL_ARCHETYPES = frozenset({
    "gif_ending",
    "spotlight_steps",
    "fan_chart_relay",
    "timeline_sequence",
})

_LIGHT_PREFERRED_ARCHETYPES = frozenset({
    "references_grid",
    "data_table_clean",
    "scroll_timeline",
})

_DARK_FLEXIBLE_ARCHETYPES = frozenset({
    "kpi_dashboard",
    "versus_matrix",
    "editorial_gallery",
    "bar_ranking_chart",
    "donut_breakdown",
    "polaroid_stack",
    "fan_overview",
    "bento_grid",
})

_SERIES_CONTINUOUS_ARCHETYPES = frozenset({
    "spotlight_steps",
    "fan_chart_relay",
})


def canonical_family(family: str) -> str:
  raw = str(family or "swiss-modernism").strip().lower()
  return LEGACY_FAMILY_MAP.get(raw, raw if raw in CANONICAL_FAMILIES else "swiss-modernism")


def _normalize_hex(hx: str, fallback: str = "#121210") -> str:
  s = str(hx or fallback).strip()
  if not s:
    return fallback
  return tuple_to_hex(hex_to_tuple(s))


def _srgb_channel_to_linear(v: float) -> float:
  x = max(0.0, min(1.0, v))
  if x <= 0.04045:
    return x / 12.92
  return ((x + 0.055) / 1.055) ** 2.4


def _linear_channel_to_srgb(v: float) -> float:
  x = max(0.0, min(1.0, v))
  if x <= 0.0031308:
    return 12.92 * x
  return 1.055 * (x ** (1.0 / 2.4)) - 0.055


def luminance(rgb_t: tuple[int, int, int] | str) -> float:
  """Compute WCAG 2.1 relative luminance for an sRGB tuple or hex string."""
  if isinstance(rgb_t, str):
    r, g, b = hex_to_tuple(rgb_t)
  else:
    r, g, b = int(rgb_t[0]), int(rgb_t[1]), int(rgb_t[2])
  rl = _srgb_channel_to_linear(r / 255.0)
  gl = _srgb_channel_to_linear(g / 255.0)
  bl = _srgb_channel_to_linear(b / 255.0)
  return 0.2126 * rl + 0.7152 * gl + 0.0722 * bl


def contrast_ratio(c1: tuple[int, int, int] | str, c2: tuple[int, int, int] | str) -> float:
  """Compute WCAG 2.1 contrast ratio between two RGB tuples or hex strings (1.0..21.0)."""
  l1 = luminance(c1)
  l2 = luminance(c2)
  hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
  return (hi + 0.05) / (lo + 0.05)


def blend_hex(hx1: str, hx2: str, ratio: float) -> str:
  """Blend hx1 toward hx2 in linear sRGB space (ratio=0.0 returns hx1, ratio=1.0 returns hx2)."""
  t = max(0.0, min(1.0, float(ratio)))
  r1, g1, b1 = hex_to_tuple(hx1)
  r2, g2, b2 = hex_to_tuple(hx2)
  rl = _srgb_channel_to_linear(r1 / 255.0) * (1.0 - t) + _srgb_channel_to_linear(r2 / 255.0) * t
  gl = _srgb_channel_to_linear(g1 / 255.0) * (1.0 - t) + _srgb_channel_to_linear(g2 / 255.0) * t
  bl = _srgb_channel_to_linear(b1 / 255.0) * (1.0 - t) + _srgb_channel_to_linear(b2 / 255.0) * t
  return tuple_to_hex((
      round(_linear_channel_to_srgb(rl) * 255.0),
      round(_linear_channel_to_srgb(gl) * 255.0),
      round(_linear_channel_to_srgb(bl) * 255.0),
  ))


def auto_ink_on(bg_hex: str, dark_ink: str = "#121210", light_ink: str = "#FAF9F6") -> str:
  """Select whichever candidate ink achieves higher WCAG 2.1 contrast on bg_hex."""
  cr_dark = contrast_ratio(bg_hex, dark_ink)
  cr_light = contrast_ratio(bg_hex, light_ink)
  return _normalize_hex(dark_ink if cr_dark >= cr_light else light_ink)


def _nudge_contrast(fg_hex: str, bg_hex: str, min_ratio: float, target_ink: str) -> str:
  """Gently blend fg_hex toward target_ink until WCAG contrast against bg_hex meets min_ratio."""
  cur = _normalize_hex(fg_hex)
  if contrast_ratio(cur, bg_hex) >= min_ratio:
    return cur
  for step in range(1, 21):
    cand = blend_hex(cur, target_ink, step * 0.05)
    if contrast_ratio(cand, bg_hex) >= min_ratio:
      return cand
  return _normalize_hex(target_ink)


def _normalize_mode(mode: str | bool, template: dict[str, Any]) -> str:
  if isinstance(mode, bool):
    return "dark" if mode else "light"
  raw = str(mode or "").strip().lower()
  if raw in ("hero", "accent_hero", "brand", "impact"):
    return "hero"
  if raw in ("dark", "night", "noir"):
    return "dark"
  if raw in ("light", "paper", "day"):
    return "light"
  if raw in ("auto", ""):
    def_m = str(template.get("default_theme", "light")).strip().lower()
    return "dark" if def_m == "dark" else ("hero" if def_m == "hero" else "light")
  return "light"


def resolve_theme_colors(template: dict[str, Any], mode: str | bool = "light") -> ThemeColors:
  """Resolve full ThemeColors contract for 'light' | 'dark' | 'hero' (legacy bool is_dark supported).

  When legacy templates omit line_*/surface_alt_*/hero_* fields, derives harmonious hue-matched
  values strictly from the template's own bg/ink/accent tokens (never hardcoded gray-green lines).
  """
  tpl = template or {}
  resolved_mode = _normalize_mode(mode, tpl)

  bg_light = _normalize_hex(tpl.get("bg_light", "#F6F4EF"))
  ink_light = _normalize_hex(tpl.get("ink_light", "#161513"))
  surf_light = _normalize_hex(tpl.get("surface_light", "#FFFFFF"))
  surf_alt_light = _normalize_hex(tpl.get("surface_alt_light") or blend_hex(bg_light, ink_light, 0.12))
  muted_light = _normalize_hex(tpl.get("muted_light") or _nudge_contrast(blend_hex(bg_light, ink_light, 0.84), bg_light, 4.8, ink_light))
  line_light = _normalize_hex(tpl.get("line_light") or blend_hex(bg_light, ink_light, 0.25))

  bg_dark = _normalize_hex(tpl.get("bg_dark", "#141412"))
  ink_dark = _normalize_hex(tpl.get("ink_dark", "#F5F3EE"))
  surf_dark = _normalize_hex(tpl.get("surface_dark") or blend_hex(bg_dark, ink_dark, 0.006))
  surf_alt_dark = _normalize_hex(tpl.get("surface_alt_dark") or blend_hex(bg_dark, ink_dark, 0.014))
  muted_dark = _normalize_hex(tpl.get("muted_dark") or _nudge_contrast(blend_hex(bg_dark, ink_dark, 0.34), bg_dark, 5.0, ink_dark))
  line_dark = _normalize_hex(tpl.get("line_dark") or blend_hex(bg_dark, ink_dark, 0.032))

  acc_light = _normalize_hex(tpl.get("accent", "#9E3B24"))
  acc_dark = _normalize_hex(tpl.get("accent_dark") or blend_hex(acc_light, "#FFFFFF", 0.35))
  sec_light = _normalize_hex(tpl.get("secondary") or blend_hex(ink_light, acc_light, 0.35))
  sec_dark = _normalize_hex(tpl.get("secondary_dark") or blend_hex(sec_light, "#FFFFFF", 0.38))

  if resolved_mode == "hero":
    bg_hx = _normalize_hex(tpl.get("hero_bg") or acc_light)
    is_dark = luminance(bg_hx) < 0.40
    raw_hero_ink = tpl.get("hero_ink")
    if raw_hero_ink and contrast_ratio(bg_hx, str(raw_hero_ink)) >= 4.5:
      ink_hx = _normalize_hex(str(raw_hero_ink))
    else:
      ink_hx = auto_ink_on(bg_hx, ink_light if luminance(ink_light) < 0.06 else "#121210", "#FAF9F6")

    raw_hero_muted = tpl.get("hero_muted")
    if raw_hero_muted and contrast_ratio(bg_hx, str(raw_hero_muted)) >= 3.2:
      muted_hx = _normalize_hex(str(raw_hero_muted))
    else:
      muted_hx = _nudge_contrast(blend_hex(bg_hx, ink_hx, 0.48 if is_dark else 0.78), bg_hx, 4.2, ink_hx)

    lift_target = "#FFFFFF" if is_dark else "#000000"
    surf_hx = blend_hex(bg_hx, lift_target, 0.018 if is_dark else 0.08)
    surf_alt_hx = blend_hex(bg_hx, lift_target, 0.038 if is_dark else 0.16)
    line_hx = blend_hex(bg_hx, ink_hx, 0.12 if is_dark else 0.24)

    # Pick an accent that stands out cleanly against the full-bleed hero field
    acc_cand = sec_dark if is_dark else sec_light
    if contrast_ratio(bg_hx, acc_cand) >= 3.2:
      acc_hx = acc_cand
    else:
      acc_hx = ink_hx
    sec_cand = acc_dark if is_dark else acc_light
    if contrast_ratio(bg_hx, sec_cand) >= 3.0:
      sec_hx = sec_cand
    else:
      sec_hx = blend_hex(bg_hx, ink_hx, 0.68)

    acc_soft_hx = blend_hex(bg_hx, ink_hx, 0.08 if is_dark else 0.12)
    on_acc_hx = auto_ink_on(acc_hx, "#121210", "#FAF9F6")
    return ThemeColors(
        mode="hero",
        bg=rgb(bg_hx), bg_hx=bg_hx,
        surf=rgb(surf_hx), surf_hx=surf_hx,
        surf_alt=rgb(surf_alt_hx), surf_alt_hx=surf_alt_hx,
        ink=rgb(ink_hx), ink_hx=ink_hx,
        muted=rgb(muted_hx), muted_hx=muted_hx,
        line=rgb(line_hx), line_hx=line_hx,
        acc=rgb(acc_hx), acc_hx=acc_hx,
        acc_soft=rgb(acc_soft_hx), acc_soft_hx=acc_soft_hx,
        sec=rgb(sec_hx), sec_hx=sec_hx,
        on_acc=rgb(on_acc_hx), on_acc_hx=on_acc_hx,
        is_dark=is_dark,
        is_hero=True,
    )

  if resolved_mode == "dark":
    bg_hx, surf_hx, surf_alt_hx = bg_dark, surf_dark, surf_alt_dark
    ink_hx = _nudge_contrast(ink_dark, bg_hx, 7.0, "#F7F6F2")
    muted_hx = _nudge_contrast(muted_dark, bg_hx, 4.2, ink_hx)
    line_hx = line_dark
    acc_hx = acc_dark
    sec_hx = sec_dark
    acc_soft_hx = blend_hex(bg_hx, acc_hx, 0.14)
    on_acc_hx = auto_ink_on(acc_hx, "#121210", "#FAF9F6")
    return ThemeColors(
        mode="dark",
        bg=rgb(bg_hx), bg_hx=bg_hx,
        surf=rgb(surf_hx), surf_hx=surf_hx,
        surf_alt=rgb(surf_alt_hx), surf_alt_hx=surf_alt_hx,
        ink=rgb(ink_hx), ink_hx=ink_hx,
        muted=rgb(muted_hx), muted_hx=muted_hx,
        line=rgb(line_hx), line_hx=line_hx,
        acc=rgb(acc_hx), acc_hx=acc_hx,
        acc_soft=rgb(acc_soft_hx), acc_soft_hx=acc_soft_hx,
        sec=rgb(sec_hx), sec_hx=sec_hx,
        on_acc=rgb(on_acc_hx), on_acc_hx=on_acc_hx,
        is_dark=True,
        is_hero=False,
    )

  # Light mode (editorial paper surface)
  bg_hx, surf_hx, surf_alt_hx = bg_light, surf_light, surf_alt_light
  ink_hx = _nudge_contrast(ink_light, bg_hx, 7.0, "#121210")
  muted_hx = _nudge_contrast(muted_light, bg_hx, 4.2, ink_hx)
  line_hx = line_light
  acc_hx = acc_light
  sec_hx = sec_light
  acc_soft_hx = blend_hex(bg_hx, acc_hx, 0.16)
  on_acc_hx = auto_ink_on(acc_hx, "#121210", "#FAF9F6")
  return ThemeColors(
      mode="light",
      bg=rgb(bg_hx), bg_hx=bg_hx,
      surf=rgb(surf_hx), surf_hx=surf_hx,
      surf_alt=rgb(surf_alt_hx), surf_alt_hx=surf_alt_hx,
      ink=rgb(ink_hx), ink_hx=ink_hx,
      muted=rgb(muted_hx), muted_hx=muted_hx,
      line=rgb(line_hx), line_hx=line_hx,
      acc=rgb(acc_hx), acc_hx=acc_hx,
      acc_soft=rgb(acc_soft_hx), acc_soft_hx=acc_soft_hx,
      sec=rgb(sec_hx), sec_hx=sec_hx,
      on_acc=rgb(on_acc_hx), on_acc_hx=on_acc_hx,
      is_dark=False,
      is_hero=False,
  )


def plan_palette_rhythm(
    slides: list[dict[str, Any]],
    template: dict[str, Any],
    rhythm: str = "editorial_wave",
) -> list[str]:
  """Plan per-slide surface modes ('light' | 'dark' | 'hero') across a full deck.

  Supports:
    - 'editorial_wave' (default): ~60% light, ~25% dark, ~15% hero impact pages
    - 'light_clean': ~85% light + ~15% hero section/statement pages
    - 'dark_keynote': ~85% dark + ~15% hero section/statement pages
    - 'strict_light': 100% light
    - 'strict_dark': 100% dark
  Explicit slide['theme'] ('light' | 'dark' | 'hero') is respected except in strict_* modes.
  """
  n = len(slides or [])
  if n == 0:
    return []

  mode_key = str(rhythm or "editorial_wave").strip().lower()
  if mode_key == "strict_light":
    return ["light"] * n
  if mode_key == "strict_dark":
    return ["dark"] * n

  def _explicit_theme(s: dict[str, Any]) -> str | None:
    raw = str(s.get("theme", "") or "").strip().lower()
    if raw in ("light", "dark", "hero"):
      return raw
    if raw in ("accent_hero", "brand", "impact"):
      return "hero"
    return None

  out: list[str] = []
  def_theme = str((template or {}).get("default_theme", "light")).strip().lower()
  if def_theme not in ("light", "dark"):
    def_theme = "light"

  # Track consecutive run lengths to avoid monotony
  consec_light = 0
  consec_dark = 0
  hero_count = 0
  max_hero = max(1, round(n * 0.22)) if n >= 4 else max(1, n)

  for idx, s in enumerate(slides):
    arch = str(s.get("archetype", "") or "").strip().lower()
    explicit = _explicit_theme(s)
    prev = out[-1] if out else None

    if explicit is not None:
      chosen = explicit
    elif mode_key == "light_clean":
      if arch in _HERO_NATURAL_ARCHETYPES and prev != "hero" and hero_count < max_hero:
        chosen = "hero"
      else:
        chosen = "light"
    elif mode_key == "dark_keynote":
      if arch in _HERO_NATURAL_ARCHETYPES and prev != "hero" and hero_count < max_hero:
        chosen = "hero"
      else:
        chosen = "dark"
    else:
      # editorial_wave: balanced light (60%) / dark (25%) / hero (15%)
      if idx == 0:
        if arch == "cover_bold_poster":
          chosen = "hero"
        elif arch in ("cover_cutout", "cover_editorial_split"):
          chosen = def_theme
        else:
          chosen = def_theme
      elif arch in _HERO_NATURAL_ARCHETYPES:
        if prev != "hero" and hero_count < max_hero:
          chosen = "hero"
        elif prev == "hero":
          chosen = "dark" if arch == "section_hero" else "light"
        else:
          chosen = "dark"
      elif arch == "wave_bridge":
        chosen = "dark" if prev == "light" else "light"
      elif arch in _SERIES_CONTINUOUS_ARCHETYPES and prev is not None and str(slides[idx - 1].get("archetype", "")).lower() == arch:
        chosen = prev
      elif arch in _DARK_NATURAL_ARCHETYPES:
        chosen = "dark"
      elif arch in _LIGHT_PREFERRED_ARCHETYPES:
        chosen = "light"
      elif arch == "summary_takeaways":
        chosen = "light" if consec_dark >= 1 else "dark"
      elif arch in _DARK_FLEXIBLE_ARCHETYPES:
        # Inject dark breathing contrast after 2+ consecutive light/hero slides
        if consec_light >= 2:
          chosen = "dark"
        elif consec_dark >= 2:
          chosen = "light"
        elif def_theme == "dark" and consec_dark < 1 and prev != "dark":
          chosen = "dark"
        else:
          chosen = "light"
      else:
        # Narrative body slides default light, flipping after 3 consecutive lights
        if consec_light >= 3:
          chosen = "dark"
        elif consec_dark >= 2:
          chosen = "light"
        else:
          chosen = "light"

    if chosen == "hero":
      hero_count += 1
      consec_light = 0
      consec_dark = 0
    elif chosen == "dark":
      consec_dark += 1
      consec_light = 0
    else:
      consec_light += 1
      consec_dark = 0
    out.append(chosen)

  return out


def _is_cyber_neon_pair(hex_a: str, hex_b: str) -> bool:
  """Detect cliché high-saturation purple/violet + cyan/electric-blue neon pairings."""
  def _hsl(hx: str) -> tuple[float, float, float]:
    r, g, b = hex_to_tuple(hx)
    h, l, s = colorsys.rgb_to_hls(r / 255.0, g / 255.0, b / 255.0)
    return h * 360.0, s, l

  ha, sa, la = _hsl(hex_a)
  hb, sb, lb = _hsl(hex_b)
  is_purple = lambda h, s, l: (258.0 <= h <= 308.0) and s >= 0.55 and (0.35 <= l <= 0.80)
  is_cyan_blue = lambda h, s, l: (172.0 <= h <= 218.0) and s >= 0.65 and (0.42 <= l <= 0.80)
  return (is_purple(ha, sa, la) and is_cyan_blue(hb, sb, lb)) or (is_purple(hb, sb, lb) and is_cyan_blue(ha, sa, la))


def audit_template_contrast(template: dict[str, Any]) -> dict[str, Any]:
  """Audit a template palette against WCAG 2.1 thresholds and anti-AI-slop rules."""
  tpl = template or {}
  bg_l = _normalize_hex(tpl.get("bg_light", "#F6F4EF"))
  ink_l = _normalize_hex(tpl.get("ink_light", "#161513"))
  muted_l = _normalize_hex(tpl.get("muted_light") or blend_hex(bg_l, ink_l, 0.62))
  acc_l = _normalize_hex(tpl.get("accent", "#9E3B24"))
  sec_l = _normalize_hex(tpl.get("secondary", "#2C5246"))

  bg_d = _normalize_hex(tpl.get("bg_dark", "#141412"))
  ink_d = _normalize_hex(tpl.get("ink_dark", "#F5F3EE"))
  muted_d = _normalize_hex(tpl.get("muted_dark") or blend_hex(bg_d, ink_d, 0.64))
  acc_d = _normalize_hex(tpl.get("accent_dark") or blend_hex(acc_l, "#FFFFFF", 0.35))
  sec_d = _normalize_hex(tpl.get("secondary_dark") or blend_hex(sec_l, "#FFFFFF", 0.38))

  hero_bg = _normalize_hex(tpl.get("hero_bg") or acc_l)
  hero_ink = _normalize_hex(tpl.get("hero_ink") or auto_ink_on(hero_bg))
  hero_muted = _normalize_hex(tpl.get("hero_muted") or blend_hex(hero_bg, hero_ink, 0.72))

  ratios = {
      "light_ink": round(contrast_ratio(bg_l, ink_l), 2),
      "light_muted": round(contrast_ratio(bg_l, muted_l), 2),
      "light_accent": round(contrast_ratio(bg_l, acc_l), 2),
      "dark_ink": round(contrast_ratio(bg_d, ink_d), 2),
      "dark_muted": round(contrast_ratio(bg_d, muted_d), 2),
      "dark_accent": round(contrast_ratio(bg_d, acc_d), 2),
      "hero_ink": round(contrast_ratio(hero_bg, hero_ink), 2),
      "hero_muted": round(contrast_ratio(hero_bg, hero_muted), 2),
  }

  warnings: list[str] = []
  if ratios["light_ink"] < 7.0:
    warnings.append(f"light_ink {ratios['light_ink']} < 7.0")
  if ratios["dark_ink"] < 7.0:
    warnings.append(f"dark_ink {ratios['dark_ink']} < 7.0")
  if ratios["hero_ink"] < 4.5:
    warnings.append(f"hero_ink {ratios['hero_ink']} < 4.5")
  elif ratios["hero_ink"] < 6.0:
    warnings.append(f"hero_ink {ratios['hero_ink']} < 6.0 (acceptable AA, below 6.0 target)")
  if ratios["light_muted"] < 4.5:
    warnings.append(f"light_muted {ratios['light_muted']} < 4.5")
  if ratios["dark_muted"] < 4.5:
    warnings.append(f"dark_muted {ratios['dark_muted']} < 4.5")
  if ratios["hero_muted"] < 3.0:
    warnings.append(f"hero_muted {ratios['hero_muted']} < 3.0")
  if ratios["light_accent"] < 3.0:
    warnings.append(f"light_accent {ratios['light_accent']} < 3.0")
  if ratios["dark_accent"] < 3.0:
    warnings.append(f"dark_accent {ratios['dark_accent']} < 3.0")

  cyber_neon = _is_cyber_neon_pair(acc_l, sec_l) or _is_cyber_neon_pair(acc_d, sec_d)
  if cyber_neon:
    warnings.append("cliche cyber purple-cyan neon pair detected")

  bad_texture = str(tpl.get("bg_texture", "clean")).lower() not in ("clean", "paper_grain", "")
  if bad_texture:
    warnings.append(f"unexpected default bg_texture: {tpl.get('bg_texture')}")

  passed = (
      ratios["light_ink"] >= 7.0
      and ratios["dark_ink"] >= 7.0
      and ratios["hero_ink"] >= 4.5
      and not cyber_neon
  )
  strict_passed = (
      passed
      and ratios["hero_ink"] >= 6.0
      and ratios["light_muted"] >= 4.5
      and ratios["dark_muted"] >= 4.5
      and ratios["hero_muted"] >= 4.0
      and ratios["light_accent"] >= 3.0
      and ratios["dark_accent"] >= 3.0
      and not bad_texture
  )

  return {
      "template_id": str(tpl.get("id", "")),
      "family": str(tpl.get("family", "")),
      "passed": passed,
      "strict_passed": strict_passed,
      "cyber_neon": cyber_neon,
      "ratios": ratios,
      "warnings": warnings,
  }
