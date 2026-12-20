# -*- coding: utf-8 -*-
"""4-Generation native OOXML slide transition & 10-preset director choreography engine for PPT — No AI v2.0.

Supports:
  - L1: p159:morph (byObject / byWord / byChar)
  - L2: p14:* (32 PowerPoint 2010 3D / dynamic-content / cinematic reveal transitions)
  - L3: p15:prstTrans (17 PowerPoint 2013+ physical texture presets with invX mirrors)
  - L4: p:* (13 crisp ECMA-376 standard transitions including pull/uncover, cover, wipe, split, zoom, fade)
  - 24 procedural Morph FX IDs (mapped to morph base transitions + paired anchors in morph_fx.py)
  - 5 zero-pause advTm="0" two-stage cinema bridge recipes
  - 10 director choreography presets with section-axis coherence, frequency caps & serious-register safety
  - Smart WPS fallback mapping (never collapses everything to plain fade)
"""

from __future__ import annotations

import json
import random
from pathlib import Path
from typing import Any

from pptx.oxml import parse_xml

REFS_DIR = Path(__file__).resolve().parent.parent / "references"
CATALOG_PATH = REFS_DIR / "transitions_catalog.json"

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NS_P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

PRESET_ALIASES: dict[str, str] = {
    "spatial_3d": "spatial_3d_stage",
    "dramatic_stage": "dramatic_theater",
    "cinema": "cinema_morph",
    "ae": "ae_motion_graphics",
    "editorial": "editorial_magazine",
    "theater": "dramatic_theater",
    "swiss": "kinetic_swiss",
    "kinetic": "kinetic_swiss",
    "liquid": "liquid_art",
    "scifi": "tech_sci_fi",
    "tech": "tech_sci_fi",
    "exec": "restraint_exec",
    "minimal": "restraint_exec",
    "tunnel": "tunnel_parallax",
}

TRANSITION_ALIASES: dict[str, str] = {
    "morph": "morph_object",
    "morph_by_object": "morph_object",
    "morph_by_word": "morph_word",
    "morph_by_char": "morph_char",
    "fade": "fade_smooth",
    "fade_black": "fade_thru_black",
    "push_left": "push_l",
    "push_right": "push_r",
    "push_up": "push_u",
    "push_down": "push_d",
    "uncover_left": "uncover_l",
    "cover_left": "cover_l",
    "wipe_left": "wipe_l",
    "switch_left": "switch_l",
    "switch_right": "switch_r",
    "flip_left": "flip_l",
    "flip_right": "flip_r",
    "gallery_left": "gallery_l",
    "gallery_right": "gallery_r",
    "reveal_left": "reveal_l",
    "reveal_right": "reveal_r",
    "pan_left": "pan_l",
    "pan_right": "pan_r",
    "doors": "doors_vert",
    "window": "window_vert",
    "ripple": "ripple_center",
    "vortex": "vortex_l",
    "warp": "warp_in",
    "flash": "flash_impact",
    "page_curl": "pageCurlSingle_l",
    "page_curl_double": "pageCurlDouble",
    "peel_off": "peelOff_l",
    "split": "split_vert_out",
    "zoom": "zoom_in",
}

MORPH_LOCKED_ARCHETYPES = {
    "spotlight_steps",
    "fan_overview",
    "fan_chart_relay",
    "timeline_sequence",
}

SECTION_ARCHETYPES = {"section_hero", "wave_bridge"}
CLOSING_ARCHETYPES = {"gif_ending", "summary_takeaways", "references_grid"}
CLIMAX_DATA_ARCHETYPES = {
    "big_statement",
    "versus_matrix",
    "bento_grid",
    "kpi_dashboard",
    "bar_ranking_chart",
    "donut_breakdown",
    "data_table_clean",
    "quadrant_matrix",
    "fan_overview",
    "fan_chart_relay",
    "spotlight_steps",
    "cycle_flywheel",
}

FAMILY_DEFAULT_PRESET: dict[str, str] = {
    "editorial-magazine": "editorial_magazine",
    "swiss-modernism": "kinetic_swiss",
    "architectural-monograph": "spatial_3d_stage",
    "eastern-epigraphy": "liquid_art",
    "keynote-industrial": "cinema_morph",
    "academic-prestige": "restraint_exec",
    "cinema-documentary": "tunnel_parallax",
    "bold-poster-studio": "ae_motion_graphics",
    "museum-botanical": "editorial_magazine",
    "executive-consulting": "restraint_exec",
}

_CATALOG_CACHE: dict[str, Any] | None = None
_NATIVE_MAP_CACHE: dict[str, dict[str, Any]] | None = None
_MORPH_FX_MAP_CACHE: dict[str, dict[str, Any]] | None = None
_BRIDGE_MAP_CACHE: dict[str, dict[str, Any]] | None = None


def load_catalog(force_reload: bool = False) -> dict[str, Any]:
  """Load transitions_catalog.json (cached)."""
  global _CATALOG_CACHE, _NATIVE_MAP_CACHE, _MORPH_FX_MAP_CACHE, _BRIDGE_MAP_CACHE
  if _CATALOG_CACHE is None or force_reload:
    _CATALOG_CACHE = json.loads(CATALOG_PATH.read_text(encoding="utf-8"))
    _NATIVE_MAP_CACHE = {item["id"]: item for item in _CATALOG_CACHE.get("native_transitions", [])}
    _MORPH_FX_MAP_CACHE = {item["id"]: item for item in _CATALOG_CACHE.get("morph_fx", [])}
    _BRIDGE_MAP_CACHE = {item["id"]: item for item in _CATALOG_CACHE.get("cinema_bridges", [])}
  return _CATALOG_CACHE


def get_native_transition(tid: str) -> dict[str, Any] | None:
  load_catalog()
  canon = TRANSITION_ALIASES.get(tid, tid)
  return (_NATIVE_MAP_CACHE or {}).get(canon)


def get_morph_fx_spec(fx_id: str) -> dict[str, Any] | None:
  load_catalog()
  return (_MORPH_FX_MAP_CACHE or {}).get(fx_id)


def get_bridge_spec(bridge_id: str) -> dict[str, Any] | None:
  load_catalog()
  return (_BRIDGE_MAP_CACHE or {}).get(bridge_id)


def resolve_preset_name(preset: str | None, template: dict[str, Any] | None = None) -> str:
  """Resolve director preset name from explicit parameter or template style family."""
  load_catalog()
  presets = (_CATALOG_CACHE or {}).get("director_presets", {})
  raw = str(preset or "auto").strip().lower()
  if raw in ("auto", "default", ""):
    if template:
      tp = str(template.get("transition_preset") or "").strip().lower()
      tp = PRESET_ALIASES.get(tp, tp)
      if tp in presets:
        return tp
      fam = str(template.get("family") or template.get("style_family") or "").strip().lower()
      mapped = FAMILY_DEFAULT_PRESET.get(fam, "")
      if mapped in presets:
        return mapped
    return "cinema_morph"
  canon = PRESET_ALIASES.get(raw, raw)
  return canon if canon in presets else "cinema_morph"


PACE_MULTIPLIERS: dict[str, float] = {
    "cinema": 1.0,
    "grand": 1.35,
    "snappy": 0.72,
}


def resolve_pace(pace: str | None = None) -> tuple[str, float]:
  """Resolve canonical pacing profile ('cinema'|'grand'|'snappy') and duration multiplier."""
  key = str(pace or "cinema").strip().lower()
  if key in ("slow", "epic", "deliberate", "luxury"):
    key = "grand"
  elif key in ("fast", "brisk", "quick", "crisp"):
    key = "snappy"
  elif key not in PACE_MULTIPLIERS:
    key = "cinema"
  return key, PACE_MULTIPLIERS[key]


def scale_dur_ms(dur_ms: int, pace: str = "cinema", lo: int = 350, hi: int = 5000) -> int:
  """Scale a millisecond duration by pacing profile and clamp safely for OOXML p14:dur."""
  _, mult = resolve_pace(pace)
  return max(lo, min(hi, int(round(int(dur_ms) * mult))))


def _spd_from_dur(dur_ms: int) -> str:
  if dur_ms <= 900:
    return "fast"
  if dur_ms <= 1450:
    return "med"
  return "slow"


def _attrs_to_xml(attrs: dict[str, Any]) -> str:
  if not attrs:
    return ""
  parts = [f'{k}="{v}"' for k, v in attrs.items()]
  return " " + " ".join(parts)


def _clear_transitions(slide_obj: Any) -> None:
  """Remove existing slide transitions without deleting unrelated mc:AlternateContent nodes."""
  sld = slide_obj._element
  trans_tag = f"{{{NS_P}}}transition"
  ac_tag = f"{{{NS_MC}}}AlternateContent"
  for child in list(sld):
    if child.tag == trans_tag:
      sld.remove(child)
    elif child.tag == ac_tag:
      has_trans = child.find(f".//{trans_tag}") is not None
      if has_trans:
        sld.remove(child)


def _place_transition(slide_obj: Any, node: Any) -> None:
  """Insert transition node strictly after clrMapOvr and before timing / extLst (ECMA-376 CT_Slide order)."""
  sld = slide_obj._element
  timing_tag = f"{{{NS_P}}}timing"
  ext_tag = f"{{{NS_P}}}extLst"
  clr_tag = f"{{{NS_P}}}clrMapOvr"

  for child in list(sld):
    if child.tag in (timing_tag, ext_tag):
      child.addprevious(node)
      return

  clr = sld.find(clr_tag)
  if clr is not None:
    clr.addnext(node)
    return

  sld.append(node)


def _resolve_transition_entry(trans_id_or_dict: str | dict[str, Any]) -> tuple[dict[str, Any], int | None]:
  """Normalize a transition ID, morph FX ID, or config dict into (native_entry, override_dur_ms)."""
  override_dur: int | None = None
  raw_id: str

  if isinstance(trans_id_or_dict, dict):
    # Support both {"type": "doors_vert", "dur_ms": 1000} and raw catalog entry dicts
    if "xml_kind" in trans_id_or_dict and "tag" in trans_id_or_dict:
      return trans_id_or_dict, trans_id_or_dict.get("dur_ms")
    raw_id = str(
        trans_id_or_dict.get("transition_id")
        or trans_id_or_dict.get("type")
        or trans_id_or_dict.get("id")
        or "pan_l"
    ).strip()
    if trans_id_or_dict.get("dur_ms") is not None:
      try:
        override_dur = int(trans_id_or_dict["dur_ms"])
      except (TypeError, ValueError):
        override_dur = None
    elif trans_id_or_dict.get("transition_dur_ms") is not None:
      try:
        override_dur = int(trans_id_or_dict["transition_dur_ms"])
      except (TypeError, ValueError):
        override_dur = None
  else:
    raw_id = str(trans_id_or_dict or "pan_l").strip()

  canon = TRANSITION_ALIASES.get(raw_id, raw_id)
  native = get_native_transition(canon)
  if native is not None:
    return native, override_dur

  # If it's a morph_fx ID, map to its base native morph transition
  mfx = get_morph_fx_spec(canon)
  if mfx is not None:
    base_tid = mfx.get("base_transition", "morph_object")
    base = get_native_transition(base_tid) or get_native_transition("morph_object")
    if base is not None:
      if override_dur is None:
        override_dur = mfx.get("default_dur_ms")
      return base, override_dur

  # Guard against blacklisted legacy tags
  blacklist = set(load_catalog().get("blacklist_legacy_tags", []))
  if canon.lower() in blacklist:
    return get_native_transition("reveal_l"), override_dur  # type: ignore[return-value]

  # Safe non-fade fallback for unknown strings
  return get_native_transition("pan_l"), override_dur  # type: ignore[return-value]


def _timing_attrs(spd: str, dur_ms: int | None, adv_tm_ms: int | None, adv_click: bool, include_p14_dur: bool) -> str:
  attrs = [f'spd="{spd}"']
  if not adv_click:
    attrs.append('advClick="0"')
  if adv_tm_ms is not None:
    attrs.append(f'advTm="{max(0, int(adv_tm_ms))}"')
  if include_p14_dur and dur_ms is not None:
    attrs.append(f'p14:dur="{max(120, min(5000, int(dur_ms)))}"')
  return " ".join(attrs)


def build_transition_element(
    trans_id_or_dict: str | dict[str, Any],
    dur_ms: int | None = None,
    is_wps: bool = False,
    adv_tm_ms: int | None = None,
    adv_click: bool = True,
) -> Any:
  """Construct a 100% schema-valid OOXML transition XML element (<p:transition> or <mc:AlternateContent>)."""
  entry, dict_dur = _resolve_transition_entry(trans_id_or_dict)
  eff_dur = int(dur_ms) if dur_ms is not None else (int(dict_dur) if dict_dur is not None else int(entry.get("default_dur_ms", 800)))
  eff_dur = max(120, min(5000, eff_dur))
  spd = _spd_from_dur(eff_dur)

  # Smart WPS fallback: map p14/p15/p159 to rich varied native p:* transitions
  if is_wps and entry.get("xml_kind") != "p_std":
    fb_id = entry.get("wps_fallback", "push_l")
    fb_entry = get_native_transition(fb_id) or get_native_transition("push_l")
    assert fb_entry is not None
    entry = fb_entry

  xml_kind = entry["xml_kind"]
  tag = entry["tag"]
  tag_attrs = _attrs_to_xml(entry.get("attrs", {}))
  fb_id = entry.get("wps_fallback", "push_l")
  fb_entry = get_native_transition(fb_id) or get_native_transition("push_l")
  assert fb_entry is not None
  fb_tag = fb_entry["tag"]
  fb_attrs = _attrs_to_xml(fb_entry.get("attrs", {}))

  if xml_kind == "p159_morph":
    choice_attrs = _timing_attrs(spd, eff_dur, adv_tm_ms, adv_click, include_p14_dur=True)
    fb_t_attrs = _timing_attrs(spd, None, adv_tm_ms, adv_click, include_p14_dur=False)
    xml = (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
        f'  <mc:Choice xmlns:p159="{NS_P159}" Requires="p159">'
        f'    <p:transition xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" {choice_attrs}>'
        f'      <{tag}{tag_attrs}/>'
        f'    </p:transition>'
        f'  </mc:Choice>'
        f'  <mc:Fallback>'
        f'    <p:transition xmlns:p="{NS_P}" {fb_t_attrs}>'
        f'      <{fb_tag}{fb_attrs}/>'
        f'    </p:transition>'
        f'  </mc:Fallback>'
        f'</mc:AlternateContent>'
    )
    return parse_xml(xml)

  if xml_kind == "p15_prst":
    choice_attrs = _timing_attrs(spd, eff_dur, adv_tm_ms, adv_click, include_p14_dur=True)
    fb_t_attrs = _timing_attrs(spd, None, adv_tm_ms, adv_click, include_p14_dur=False)
    xml = (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
        f'  <mc:Choice xmlns:p15="{NS_P15}" Requires="p15">'
        f'    <p:transition xmlns:p="{NS_P}" xmlns:p14="{NS_P14}" {choice_attrs}>'
        f'      <{tag}{tag_attrs}/>'
        f'    </p:transition>'
        f'  </mc:Choice>'
        f'  <mc:Fallback>'
        f'    <p:transition xmlns:p="{NS_P}" {fb_t_attrs}>'
        f'      <{fb_tag}{fb_attrs}/>'
        f'    </p:transition>'
        f'  </mc:Fallback>'
        f'</mc:AlternateContent>'
    )
    return parse_xml(xml)

  if xml_kind == "p14":
    choice_attrs = _timing_attrs(spd, eff_dur, adv_tm_ms, adv_click, include_p14_dur=True)
    fb_t_attrs = _timing_attrs(spd, None, adv_tm_ms, adv_click, include_p14_dur=False)
    xml = (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
        f'  <mc:Choice xmlns:p14="{NS_P14}" Requires="p14">'
        f'    <p:transition xmlns:p="{NS_P}" {choice_attrs}>'
        f'      <{tag}{tag_attrs}/>'
        f'    </p:transition>'
        f'  </mc:Choice>'
        f'  <mc:Fallback>'
        f'    <p:transition xmlns:p="{NS_P}" {fb_t_attrs}>'
        f'      <{fb_tag}{fb_attrs}/>'
        f'    </p:transition>'
        f'  </mc:Fallback>'
        f'</mc:AlternateContent>'
    )
    return parse_xml(xml)

  # Standard L4 p:* transition
  if is_wps or dur_ms is None and dict_dur is None:
    std_attrs = _timing_attrs(spd, None, adv_tm_ms, adv_click, include_p14_dur=False)
    xml = f'<p:transition xmlns:p="{NS_P}" {std_attrs}><{tag}{tag_attrs}/></p:transition>'
    return parse_xml(xml)

  choice_attrs = _timing_attrs(spd, eff_dur, adv_tm_ms, adv_click, include_p14_dur=True)
  fb_t_attrs = _timing_attrs(spd, None, adv_tm_ms, adv_click, include_p14_dur=False)
  xml = (
      f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
      f'  <mc:Choice xmlns:p14="{NS_P14}" Requires="p14">'
      f'    <p:transition xmlns:p="{NS_P}" {choice_attrs}>'
      f'      <{tag}{tag_attrs}/>'
      f'    </p:transition>'
      f'  </mc:Choice>'
      f'  <mc:Fallback>'
      f'    <p:transition xmlns:p="{NS_P}" {fb_t_attrs}>'
      f'      <{tag}{tag_attrs}/>'
      f'    </p:transition>'
      f'  </mc:Fallback>'
      f'</mc:AlternateContent>'
  )
  return parse_xml(xml)


def _is_serious_ok(tid: str) -> bool:
  nat = get_native_transition(tid)
  if nat is not None:
    return bool(nat.get("serious_ok", True))
  mfx = get_morph_fx_spec(tid)
  if mfx is not None:
    return bool(mfx.get("serious_ok", True))
  return True


def _max_per_deck(tid: str) -> int:
  nat = get_native_transition(tid)
  if nat is not None:
    return int(nat.get("max_per_deck", 99))
  mfx = get_morph_fx_spec(tid)
  if mfx is not None:
    return int(mfx.get("max_per_deck", 99))
  return 99


def _default_dur_ms(tid: str) -> int:
  nat = get_native_transition(tid)
  if nat is not None:
    return int(nat.get("default_dur_ms", 1450))
  mfx = get_morph_fx_spec(tid)
  if mfx is not None:
    return int(mfx.get("default_dur_ms", 1700))
  return 1450


def _pick_from_pool(
    pool: list[str],
    usage: dict[str, int],
    *,
    serious_register: bool,
    cursor: int,
    avoid_id: str | None = None,
    fallback: str = "pan_l",
) -> str:
  candidates: list[str] = []
  for item in pool:
    canon = TRANSITION_ALIASES.get(item, item)
    if serious_register and not _is_serious_ok(canon):
      continue
    if usage.get(canon, 0) >= _max_per_deck(canon):
      continue
    candidates.append(canon)
  if not candidates:
    return fallback
  chosen = candidates[cursor % len(candidates)]
  if avoid_id and len(candidates) > 1 and chosen == avoid_id:
    chosen = candidates[(cursor + 1) % len(candidates)]
  return chosen


def _anchors_for_id(tid: str | None) -> list[str]:
  if not tid:
    return []
  mfx = get_morph_fx_spec(tid)
  if mfx:
    return list(mfx.get("anchors", []))
  return []


def _morph_option_for_id(tid: str | None) -> str | None:
  if not tid:
    return None
  mfx = get_morph_fx_spec(tid)
  if mfx:
    return str(mfx.get("morph_option", "byObject"))
  nat = get_native_transition(tid)
  if nat and nat.get("xml_kind") == "p159_morph":
    return str(nat.get("attrs", {}).get("option", "byObject"))
  return None


def _parse_explicit_transition(raw: Any) -> tuple[str | None, int | None]:
  if raw is None:
    return None, None
  if isinstance(raw, dict):
    tid = raw.get("transition_id") or raw.get("type") or raw.get("id")
    dur = raw.get("dur_ms")
    if tid is None or str(tid).strip().lower() == "auto":
      return None, (int(dur) if dur is not None else None)
    tid_s = str(tid).strip()
    if tid_s.lower() in ("off", "none"):
      return "__NONE__", None
    return TRANSITION_ALIASES.get(tid_s, tid_s), (int(dur) if dur is not None else None)
  s = str(raw).strip()
  if not s or s.lower() == "auto":
    return None, None
  if s.lower() in ("off", "none"):
    return "__NONE__", None
  return TRANSITION_ALIASES.get(s, s), None


def plan_deck_choreography(
    slides: list[dict[str, Any]],
    template: dict[str, Any] | None = None,
    preset: str = "auto",
    transition_mode: str = "auto",
    is_wps: bool = False,
    cinema_bridges: str = "off",
    serious_register: bool = True,
    seed: int | None = None,
    pace: str = "cinema",
) -> list[dict[str, Any]]:
  """Compute cohesive per-slide transition, Morph FX & two-stage bridge choreography for a full deck.

  Returns a list of dicts (length == len(slides)) containing:
    transition_id, dur_ms, morph_fx, morph_option, outgoing_morph_fx,
    bridge_before, bridge_after, shared_anchors_in, shared_anchors_out,
    section_index, preset, pace, is_wps, adv_tm_ms, adv_click, anim_style_hint
  """
  catalog = load_catalog()
  resolved_preset = resolve_preset_name(preset, template)
  resolved_pace, _ = resolve_pace(pace)
  pcfg = catalog["director_presets"][resolved_preset]
  mode = str(transition_mode or "auto").strip().lower()
  bridge_mode = str(cinema_bridges or "off").strip().lower()
  rng = random.Random(seed) if seed is not None else None

  n = len(slides)
  if n == 0:
    return []

  plans: list[dict[str, Any]] = []
  usage: dict[str, int] = {}
  section_idx = 0
  body_streak = 0
  last_tid: str | None = None
  section_axis_tid: str | None = None
  bridges_used = 0
  max_bridges = 0 if (is_wps or bridge_mode in ("off", "none", "")) else (4 if bridge_mode == "chapters" else 8)

  # Optional subtle deterministic shift for pool starting offsets
  pool_shift = rng.randint(0, 7) if rng is not None else 0

  for i, sdata in enumerate(slides):
    arch = str(sdata.get("archetype") or "").strip().lower()
    explicit_tid, explicit_dur = _parse_explicit_transition(sdata.get("transition"))

    if i == 0 or arch in SECTION_ARCHETYPES or sdata.get("new_section"):
      section_idx += 1
      body_streak = 0
      # Lock one consistent motion axis for consecutive body slides inside each section
      body_pool = pcfg.get("body_flow", ["morph_object", "pan_l"])
      section_axis_tid = _pick_from_pool(
          body_pool, usage, serious_register=serious_register,
          cursor=section_idx - 1 + pool_shift, fallback="pan_l",
      )

    # First slide has no incoming transition unless explicitly configured
    if i == 0 and explicit_tid is None:
      plans.append({
          "slide_index": i,
          "transition_id": None,
          "dur_ms": 0,
          "morph_fx": None,
          "morph_option": None,
          "outgoing_morph_fx": None,
          "bridge_before": None,
          "bridge_after": None,
          "shared_anchors_in": [],
          "shared_anchors_out": [],
          "section_index": section_idx,
          "preset": resolved_preset,
          "is_wps": is_wps,
          "adv_tm_ms": None,
          "adv_click": True,
          "anim_style_hint": pcfg.get("default_anim_style", "anim_stagger_float"),
      })
      continue

    if mode in ("off", "none") and explicit_tid is None:
      plans.append({
          "slide_index": i,
          "transition_id": None,
          "dur_ms": 0,
          "morph_fx": None,
          "morph_option": None,
          "outgoing_morph_fx": None,
          "bridge_before": None,
          "bridge_after": None,
          "shared_anchors_in": [],
          "shared_anchors_out": [],
          "section_index": section_idx,
          "preset": resolved_preset,
          "is_wps": is_wps,
          "adv_tm_ms": None,
          "adv_click": True,
          "anim_style_hint": pcfg.get("default_anim_style", "anim_stagger_float"),
      })
      continue

    chosen_tid: str | None = None
    bridge_before: str | None = None
    is_morph_locked = arch in MORPH_LOCKED_ARCHETYPES
    prev_arch = str(slides[i - 1].get("archetype") or "").strip().lower() if i > 0 else ""

    if explicit_tid == "__NONE__":
      chosen_tid = None
    elif explicit_tid is not None:
      if explicit_tid in catalog.get("director_presets", {}):
        chosen_tid = pcfg.get("cover_exit", "pan_l")
      elif get_bridge_spec(explicit_tid) is not None and not is_wps:
        bridge_before = explicit_tid
        chosen_tid = "morph_object"
      else:
        chosen_tid = explicit_tid
    elif mode == "fade":
      chosen_tid = "fade_smooth"
    elif mode == "morph":
      if is_morph_locked:
        chosen_tid = "morph_object"
      elif arch in SECTION_ARCHETYPES:
        chosen_tid = "morph_giant_num_dock" if arch == "section_hero" else "morph_hero_panel_sweep"
      elif prev_arch in SECTION_ARCHETYPES:
        chosen_tid = "morph_giant_num_dock" if prev_arch == "section_hero" else "morph_hero_panel_sweep"
      else:
        chosen_tid = "morph_object"
    else:
      # Full director choreography ("auto" / "mixed")
      if is_morph_locked:
        # Preserve native Morph choreography on spotlight_steps / fan relay / timeline slides
        if prev_arch == "spotlight_steps" and arch == "spotlight_steps":
          chosen_tid = "morph_focus_spotlight"
        elif prev_arch in ("fan_overview", "fan_chart_relay") and arch == "fan_chart_relay":
          chosen_tid = "morph_object"
        else:
          chosen_tid = "morph_object"
      elif arch in SECTION_ARCHETYPES:
        chosen_tid = _pick_from_pool(
            pcfg.get("section_enter", ["morph_hero_panel_sweep", "doors_vert"]),
            usage, serious_register=serious_register,
            cursor=section_idx + pool_shift, avoid_id=last_tid, fallback="morph_hero_panel_sweep",
        )
        # Optional advTm="0" two-stage cinema bridge at section dividers
        if bridge_mode in ("chapters", "full") and not is_wps and bridges_used < max_bridges:
          bridge_before = pcfg.get("preferred_bridge", "bridge_ae_strips")
          bridges_used += 1
      elif i == 1:
        cand = pcfg.get("cover_exit", "flythrough_in")
        chosen_tid = cand if (not serious_register or _is_serious_ok(cand)) else "reveal_l"
      elif arch in CLOSING_ARCHETYPES and i >= n - 2:
        chosen_tid = _pick_from_pool(
            pcfg.get("closing", ["prestige", "reveal_blk_l"]),
            usage, serious_register=serious_register,
            cursor=i + pool_shift, avoid_id=last_tid, fallback="reveal_blk_l",
        )
      elif prev_arch in SECTION_ARCHETYPES and prev_arch == "section_hero":
        # Seamless docking of giant 220pt section numeral into content slide
        chosen_tid = "morph_giant_num_dock"
      elif arch in CLIMAX_DATA_ARCHETYPES:
        chosen_tid = _pick_from_pool(
            pcfg.get("climax_data", ["switch_l", "morph_bento_explode"]),
            usage, serious_register=serious_register,
            cursor=i + pool_shift, avoid_id=last_tid, fallback="switch_l",
        )
        if bridge_mode == "full" and not is_wps and bridges_used < max_bridges and i % 3 == 0:
          bridge_before = pcfg.get("preferred_bridge", "bridge_ae_strips")
          bridges_used += 1
      else:
        body_streak += 1
        # Keep coherent motion axis for 2-3 slides before introducing subtle variation
        if body_streak <= 2 and section_axis_tid:
          chosen_tid = section_axis_tid
        else:
          body_streak = 0
          chosen_tid = _pick_from_pool(
              pcfg.get("body_flow", ["morph_object", "pan_l"]),
              usage, serious_register=serious_register,
              cursor=section_idx + i + pool_shift, avoid_id=last_tid, fallback="pan_l",
          )

    # Smart archetype-to-morph pairing when semantic morph FX naturally fits
    if chosen_tid == "morph_bento_explode" and prev_arch != "bento_grid" and explicit_tid is None:
      # Bento explode works cleanly either from bento_grid or synthesized anchor; keep crisp
      pass

    # Compute effective duration and WPS safety (scaled by pacing profile unless explicit dur_ms given)
    eff_dur = explicit_dur if explicit_dur is not None else (scale_dur_ms(_default_dur_ms(chosen_tid), resolved_pace) if chosen_tid else 0)
    morph_fx_id: str | None = None
    morph_opt: str | None = None

    if chosen_tid:
      mfx_spec = get_morph_fx_spec(chosen_tid)
      if mfx_spec is not None:
        if is_wps:
          # Degrade morph_fx cleanly to varied native WPS transition, skip !!fx anchors
          chosen_tid = mfx_spec.get("wps_fallback", "push_l")
          eff_dur = explicit_dur if explicit_dur is not None else scale_dur_ms(_default_dur_ms(chosen_tid), resolved_pace)
        else:
          morph_fx_id = chosen_tid
          morph_opt = mfx_spec.get("morph_option", "byObject")
      else:
        morph_opt = _morph_option_for_id(chosen_tid)
        if is_wps:
          nat = get_native_transition(chosen_tid)
          if nat and nat.get("xml_kind") != "p_std":
            chosen_tid = nat.get("wps_fallback", "push_l")
            morph_opt = None
            eff_dur = explicit_dur if explicit_dur is not None else scale_dur_ms(_default_dur_ms(chosen_tid), resolved_pace)

      usage[chosen_tid] = usage.get(chosen_tid, 0) + 1
      last_tid = chosen_tid

    # If a cinema bridge precedes this slide, align its exit timing and anchors
    shared_in = _anchors_for_id(morph_fx_id)
    if bridge_before is not None:
      bspec = get_bridge_spec(bridge_before)
      if bspec is not None:
        shared_in = list(dict.fromkeys(shared_in + list(bspec.get("anchors", []))))
        # Outgoing transition from bridge into this slide uses smooth morph
        if morph_fx_id is None:
          chosen_tid = "morph_object"
          morph_opt = "byObject"
          eff_dur = explicit_dur if explicit_dur is not None else scale_dur_ms(int(bspec.get("out_dur_ms", 1450)), resolved_pace)

    plans.append({
        "slide_index": i,
        "transition_id": chosen_tid,
        "dur_ms": eff_dur,
        "morph_fx": morph_fx_id,
        "morph_option": morph_opt,
        "outgoing_morph_fx": None,
        "bridge_before": bridge_before,
        "bridge_after": None,
        "shared_anchors_in": shared_in,
        "shared_anchors_out": [],
        "section_index": section_idx,
        "preset": resolved_preset,
        "pace": resolved_pace,
        "is_wps": is_wps,
        "adv_tm_ms": None,
        "adv_click": True,
        "anim_style_hint": pcfg.get("default_anim_style", "anim_stagger_float"),
    })

  # Second pass: link outgoing Morph FX / bridge_after / shared_anchors_out to match next slide
  for i in range(n - 1):
    nxt = plans[i + 1]
    if nxt.get("morph_fx"):
      plans[i]["outgoing_morph_fx"] = nxt["morph_fx"]
    if nxt.get("bridge_before"):
      plans[i]["bridge_after"] = nxt["bridge_before"]
    if nxt.get("shared_anchors_in"):
      plans[i]["shared_anchors_out"] = list(nxt["shared_anchors_in"])

  return plans


def apply_slide_transition(
    slide_obj: Any,
    plan_or_id: str | dict[str, Any] | None,
    is_wps: bool = False,
    transition_dur_ms: int | None = None,
) -> dict[str, Any]:
  """Clear old transition and inject the resolved transition XML into slide_obj."""
  _clear_transitions(slide_obj)
  if not plan_or_id:
    return {"applied": False, "transition_id": None}

  adv_tm_ms: int | None = None
  adv_click = True
  eff_wps = is_wps
  eff_dur = transition_dur_ms

  if isinstance(plan_or_id, dict):
    tid = plan_or_id.get("transition_id") or plan_or_id.get("type") or plan_or_id.get("id")
    if not tid:
      return {"applied": False, "transition_id": None}
    if eff_dur is None and plan_or_id.get("dur_ms") is not None:
      eff_dur = int(plan_or_id["dur_ms"])
    if plan_or_id.get("is_wps") is not None:
      eff_wps = bool(plan_or_id["is_wps"]) or is_wps
    if plan_or_id.get("adv_tm_ms") is not None:
      adv_tm_ms = int(plan_or_id["adv_tm_ms"])
    if plan_or_id.get("adv_click") is not None:
      adv_click = bool(plan_or_id["adv_click"])
    node = build_transition_element(
        str(tid),
        dur_ms=eff_dur,
        is_wps=eff_wps,
        adv_tm_ms=adv_tm_ms,
        adv_click=adv_click,
    )
    resolved_id = str(tid)
  else:
    tid = str(plan_or_id).strip()
    if not tid or tid.lower() in ("off", "none"):
      return {"applied": False, "transition_id": None}
    node = build_transition_element(
        tid,
        dur_ms=eff_dur,
        is_wps=eff_wps,
        adv_tm_ms=adv_tm_ms,
        adv_click=adv_click,
    )
    resolved_id = tid

  _place_transition(slide_obj, node)
  return {"applied": True, "transition_id": resolved_id, "dur_ms": eff_dur, "is_wps": eff_wps}
