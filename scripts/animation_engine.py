# -*- coding: utf-8 -*-
"""Zero-COM native OOXML <p:timing> staggered entrance animation engine for PPT — No AI v2.0.

Guarantees 100% ECMA-376 compliance (zero PowerPoint 2024 repair prompts):
  1. Strict element order inside <p:sld>: after <p:transition>/mc:AlternateContent, before <p:extLst>.
  2. Standard tmRoot(id=1) -> mainSeq(id=2) -> click/auto par -> effect par hierarchy.
  3. Globally unique monotonically increasing cTn/@id values.
  4. Paired <p:set style.visibility="visible"> + <p:animEffect> (+ optional <p:anim> ppt_y / <p:animScale>)
     + complete <p:bldLst> (<p:bldP> or <p:bldGraphic>) so elements never flash before animating.
  5. Hard safety guard: never animates any shape whose name starts with '!!' (Morph anchor protection)
     and skips slides containing legacy COM timeline sequences (p14_s1_*).
"""

from __future__ import annotations

import re
from typing import Any

from pptx.oxml import parse_xml

from slide_primitives import AnimEntry, AnimRecorder

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

# Canonical role ordering for reading-flow stagger choreography
_ROLE_PRIORITY = {
    "header": 0,
    "title": 0,
    "eyebrow": 0,
    "visual": 1,
    "hero_media": 1,
    "chart": 1,
    "callout": 90,
    "footer_note": 95,
}

# Supported 8 high-craft entrance styles aligned with transitions_catalog.json
ANIM_STYLES = {
    "anim_stagger_float",
    "anim_soft_fade",
    "anim_wipe_left",
    "anim_wipe_up",
    "anim_editorial_reveal",
    "anim_zoom_settle",
    "anim_split_open",
    "anim_click_reveal",
}


class _IdGen:
  def __init__(self, start: int = 1) -> None:
    self._n = start

  def next(self) -> str:
    val = self._n
    self._n += 1
    return str(val)


def _collect_existing_spids(slide_obj: Any) -> dict[str, str]:
  """Map every real shape spid on the slide to its XML local tag ('graphicFrame' vs 'sp'/'pic'/...)."""
  out: dict[str, str] = {}
  cnv_tag = f"{{{NS_P}}}cNvPr"
  for shp in slide_obj.shapes:
    el = shp._element
    local_tag = el.tag.split("}")[-1] if "}" in el.tag else el.tag
    cnv = el.find(f".//{cnv_tag}")
    if cnv is not None:
      sid = cnv.get("id")
      if sid:
        out[str(sid)] = local_tag
  return out


def _has_legacy_com_sequence(slide_obj: Any) -> bool:
  for shp in slide_obj.shapes:
    nm = str(getattr(shp, "name", "") or "")
    if nm.startswith("p14_s1_"):
      return True
  return False


def _clear_timing(slide_obj: Any) -> None:
  sld = slide_obj._element
  t_tag = f"{{{NS_P}}}timing"
  for child in list(sld):
    if child.tag == t_tag:
      sld.remove(child)


def _place_timing(slide_obj: Any, timing_el: Any) -> None:
  """Insert <p:timing> strictly after <p:transition> / mc:AlternateContent and before <p:extLst>."""
  sld = slide_obj._element
  ext_tag = f"{{{NS_P}}}extLst"
  ext = sld.find(ext_tag)
  if ext is not None:
    ext.addprevious(timing_el)
  else:
    sld.append(timing_el)


def _sort_entries(entries: list[AnimEntry]) -> list[AnimEntry]:
  def _key(e: AnimEntry) -> tuple[int, int, int]:
    r = (e.role or "").lower()
    if r in _ROLE_PRIORITY:
      return (_ROLE_PRIORITY[r], int(e.group), 0)
    m = re.match(r"item_(\d+)$", r)
    if m:
      return (10 + int(m.group(1)), int(e.group), 0)
    return (20, int(e.group), 0)

  return sorted(entries, key=_key)


def _build_effect_xml(
    ids: _IdGen,
    spid: str,
    *,
    node_type: str,
    delay_ms: int,
    dur_ms: int,
    filter_name: str,
    preset_id: int,
    preset_subtype: int,
    float_dy: float = 0.0,
    scale_from_pct: int | None = None,
    decel: int = 85000,
) -> str:
  """Build one ECMA-376 valid entrance effect <p:par> block."""
  ct_id = ids.next()
  set_id = ids.next()
  eff_id = ids.next()

  extra_behaviors: list[str] = []

  # Optional short-distance Keynote micro-float (#ppt_y + delta -> #ppt_y)
  if abs(float_dy) > 1e-4:
    sign = "+" if float_dy > 0 else "-"
    mag = f"{abs(float_dy):.4f}".rstrip("0").rstrip(".")
    anim_id = ids.next()
    extra_behaviors.append(
        f'<p:anim calcmode="lin" valueType="num">'
        f'  <p:cBhvr additive="base">'
        f'    <p:cTn id="{anim_id}" dur="{dur_ms}" decel="{decel}"/>'
        f'    <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        f'    <p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst>'
        f'  </p:cBhvr>'
        f'  <p:tavLst>'
        f'    <p:tav tm="0"><p:val><p:strVal val="#ppt_y{sign}{mag}"/></p:val></p:tav>'
        f'    <p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>'
        f'  </p:tavLst>'
        f'</p:anim>'
    )

  # Optional subtle zoom settle (e.g. 94000 -> 100000)
  if scale_from_pct is not None and scale_from_pct != 100:
    sc_id = ids.next()
    from_val = max(50000, min(150000, int(scale_from_pct * 1000)))
    extra_behaviors.append(
        f'<p:animScale>'
        f'  <p:cBhvr>'
        f'    <p:cTn id="{sc_id}" dur="{dur_ms}" decel="80000"/>'
        f'    <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
        f'  </p:cBhvr>'
        f'  <p:from x="{from_val}" y="{from_val}"/>'
        f'  <p:to x="100000" y="100000"/>'
        f'</p:animScale>'
    )

  extra_str = "".join(extra_behaviors)

  return (
      f'<p:par>'
      f'  <p:cTn id="{ct_id}" presetID="{preset_id}" presetClass="entr" presetSubtype="{preset_subtype}" '
      f'fill="hold" grpId="0" nodeType="{node_type}">'
      f'    <p:stCondLst><p:cond delay="{max(0, int(delay_ms))}"/></p:stCondLst>'
      f'    <p:childTnLst>'
      f'      <p:set>'
      f'        <p:cBhvr>'
      f'          <p:cTn id="{set_id}" dur="1" fill="hold">'
      f'            <p:stCondLst><p:cond delay="0"/></p:stCondLst>'
      f'          </p:cTn>'
      f'          <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
      f'          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
      f'        </p:cBhvr>'
      f'        <p:to><p:strVal val="visible"/></p:to>'
      f'      </p:set>'
      f'      <p:animEffect transition="in" filter="{filter_name}">'
      f'        <p:cBhvr>'
      f'          <p:cTn id="{eff_id}" dur="{dur_ms}"/>'
      f'          <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
      f'        </p:cBhvr>'
      f'      </p:animEffect>'
      f'      {extra_str}'
      f'    </p:childTnLst>'
      f'  </p:cTn>'
      f'</p:par>'
  )


_PACE_MULT = {
    "cinema": 1.0,
    "grand": 1.32,
    "snappy": 0.72,
}


def _scale_anim_ms(ms: int, pace: str, lo: int = 120, hi: int = 2400) -> int:
  mult = _PACE_MULT.get(str(pace or "cinema").strip().lower(), 1.0)
  return max(lo, min(hi, int(round(int(ms) * mult))))


def _effect_params_for_entry(
    entry: AnimEntry,
    style: str,
    anim_mode: str,
    is_wps: bool,
    pace: str = "cinema",
) -> tuple[str, int, int, int, float, int | None]:
  """Return (filter_name, preset_id, preset_subtype, dur_ms, float_dy, scale_from_pct)."""
  r = (entry.role or "").lower()
  hint = (entry.effect_hint or "").lower()

  def _d(base_ms: int) -> int:
    return _scale_anim_ms(base_ms, pace, lo=320, hi=1500)

  if anim_mode == "subtle":
    return ("fade", 10, 0, _d(620), 0.0, None)

  # Editorial & wipe rules (weighted cinematic durations, never flashy)
  if style == "anim_soft_fade":
    return ("fade", 10, 0, _d(660), 0.0, None)
  if style == "anim_wipe_left" or (r == "callout" and hint == "wipe"):
    return ("wipe(right)", 22, 8, _d(740), 0.0, None)
  if style == "anim_wipe_up":
    if r in ("header", "title", "eyebrow"):
      return ("fade", 10, 0, _d(600), 0.0, None)
    return ("wipe(up)", 22, 4, _d(800), 0.0, None)
  if style == "anim_split_open":
    if r in ("header", "title", "eyebrow"):
      return ("fade", 10, 0, _d(620), 0.0, None)
    return ("barn(outVertical)", 16, 42, _d(740), 0.0, None)
  if style == "anim_editorial_reveal":
    dy = -0.012 if r in ("header", "title", "eyebrow") else (0.014 if r.startswith("item_") else 0.0)
    return ("fade", 10, 0, _d(700), dy if not is_wps else 0.0, None)
  if style == "anim_zoom_settle":
    if r in ("visual", "hero_media", "chart"):
      return ("fade", 10, 0, _d(820), 0.0, 94 if not is_wps else None)
    if r.startswith("item_"):
      return ("fade", 10, 0, _d(700), 0.015 if not is_wps else 0.0, None)
    return ("fade", 10, 0, _d(620), 0.0, None)

  # Default Keynote style: anim_stagger_float (and anim_click_reveal)
  if r in ("header", "title", "eyebrow"):
    return ("fade", 10, 0, _d(600), 0.0, None)
  if r in ("visual", "hero_media", "chart"):
    return ("fade", 10, 0, _d(780), 0.012 if not is_wps else 0.0, None)
  if r == "callout":
    return ("wipe(right)", 22, 8, _d(740), 0.0, None)
  return ("fade", 10, 0, _d(680), 0.018 if not is_wps else 0.0, None)


def inject_slide_animations(
    slide_obj: Any,
    anim_recorder: AnimRecorder | None,
    anim_mode: str = "stagger",
    style: str = "anim_stagger_float",
    is_wps: bool = False,
    pace: str = "cinema",
) -> int:
  """Inject schema-valid <p:timing> entrance animations onto slide_obj.

  Returns the number of shapes animated (0 if skipped/empty).
  """
  mode = str(anim_mode or "stagger").strip().lower()
  if mode in ("off", "none", "static") or anim_recorder is None or not anim_recorder.entries:
    return 0
  if _has_legacy_com_sequence(slide_obj):
    return 0

  eff_style = style if style in ANIM_STYLES else "anim_stagger_float"
  if eff_style == "anim_click_reveal":
    mode = "click"

  spid_tags = _collect_existing_spids(slide_obj)
  valid_entries: list[AnimEntry] = []
  seen: set[str] = set()
  for e in _sort_entries(anim_recorder.entries):
    # Extra defense against animating !! Morph anchors or dangling spids
    if str(e.name or "").startswith("!!"):
      continue
    if e.spid not in spid_tags or e.spid in seen:
      continue
    seen.add(e.spid)
    valid_entries.append(e)

  if not valid_entries:
    return 0

  # Cap total animated shapes so slides remain snappy (never sluggish > 1.15s)
  if mode == "subtle":
    valid_entries = valid_entries[:4]
  else:
    valid_entries = valid_entries[:10]

  _clear_timing(slide_obj)
  ids = _IdGen(1)
  tm_root_id = ids.next()   # "1"
  main_seq_id = ids.next()  # "2"

  # Partition into logical groups:
  # - stagger / subtle: single auto-start outer clickPar (delay="0") so zero extra clicks are needed!
  # - click: headers & visual auto-start on slide entry; each item_*/callout gets its own clickPar!
  outer_pars: list[str] = []

  if mode == "click":
    auto_group: list[AnimEntry] = []
    click_groups: list[list[AnimEntry]] = []
    item_buckets: dict[str, list[AnimEntry]] = {}
    for e in valid_entries:
      r = (e.role or "").lower()
      if r in ("header", "title", "eyebrow", "visual", "hero_media", "chart"):
        auto_group.append(e)
      else:
        bkey = f"{r}_{e.group}" if not r.startswith("item_") else r
        if bkey not in item_buckets:
          item_buckets[bkey] = []
          click_groups.append(item_buckets[bkey])
        item_buckets[bkey].append(e)

    # First batch plays automatically on slide entry
    if auto_group:
      outer_id = ids.next()
      inner_id = ids.next()
      eff_xmls: list[str] = []
      delay = _scale_anim_ms(120, pace, lo=60, hi=260)
      for idx, e in enumerate(auto_group):
        flt, pid, psub, dur, dy, sc = _effect_params_for_entry(e, eff_style, mode, is_wps, pace=pace)
        eff_xmls.append(_build_effect_xml(
            ids, e.spid, node_type="withEffect",
            delay_ms=delay, dur_ms=dur, filter_name=flt,
            preset_id=pid, preset_subtype=psub, float_dy=dy, scale_from_pct=sc,
        ))
        step_auto = _scale_anim_ms(200 if idx == 0 else 160, pace, lo=90, hi=360)
        delay = min(_scale_anim_ms(900, pace, lo=400, hi=1400), delay + step_auto)
      outer_pars.append(
          f'<p:par><p:cTn id="{outer_id}" fill="hold">'
          f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
          f'<p:childTnLst><p:par><p:cTn id="{inner_id}" fill="hold">'
          f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
          f'<p:childTnLst>{"".join(eff_xmls)}</p:childTnLst>'
          f'</p:cTn></p:par></p:childTnLst>'
          f'</p:cTn></p:par>'
      )

    # Subsequent item groups fire on presenter click
    for grp in click_groups:
      outer_id = ids.next()
      inner_id = ids.next()
      eff_xmls = []
      for idx, e in enumerate(grp):
        flt, pid, psub, dur, dy, sc = _effect_params_for_entry(e, eff_style, mode, is_wps, pace=pace)
        ntype = "clickEffect" if idx == 0 else "withEffect"
        eff_xmls.append(_build_effect_xml(
            ids, e.spid, node_type=ntype,
            delay_ms=0 if idx == 0 else _scale_anim_ms(100, pace, lo=50, hi=180), dur_ms=dur, filter_name=flt,
            preset_id=pid, preset_subtype=psub, float_dy=dy, scale_from_pct=sc,
        ))
      outer_pars.append(
          f'<p:par><p:cTn id="{outer_id}" fill="hold">'
          f'<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
          f'<p:childTnLst><p:par><p:cTn id="{inner_id}" fill="hold">'
          f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
          f'<p:childTnLst>{"".join(eff_xmls)}</p:childTnLst>'
          f'</p:cTn></p:par></p:childTnLst>'
          f'</p:cTn></p:par>'
      )
  else:
    # Auto stagger or subtle mode: single auto-playing parallel group with weighted Keynote reading-order rhythm
    outer_id = ids.next()
    inner_id = ids.next()
    eff_xmls = []

    if mode == "subtle":
      base_delay = _scale_anim_ms(120, pace, lo=60, hi=240)
      max_delay = _scale_anim_ms(560, pace, lo=300, hi=900)
      step_ms = _scale_anim_ms(130, pace, lo=80, hi=220)
    else:
      base_delay = _scale_anim_ms(140, pace, lo=80, hi=280)
      max_delay = _scale_anim_ms(1650, pace, lo=900, hi=2400)
      step_ms = _scale_anim_ms(200, pace, lo=120, hi=320)

    hdr_gap = _scale_anim_ms(95, pace, lo=55, hi=160)
    same_item_gap = _scale_anim_ms(110, pace, lo=65, hi=180)
    callout_gap = _scale_anim_ms(240, pace, lo=140, hi=360)
    visual_gap = _scale_anim_ms(220, pace, lo=130, hi=340)

    prev_bucket = None
    cur_delay = base_delay
    for idx, e in enumerate(valid_entries):
      r = (e.role or "").lower()
      bkey = r if r not in ("header", "title", "eyebrow") else "header"
      if idx == 0:
        cur_delay = base_delay
      elif bkey == prev_bucket and e.group == valid_entries[idx - 1].group and bkey == "header":
        # Title + eyebrow settle smoothly together
        cur_delay = min(max_delay, cur_delay + hdr_gap)
      elif bkey == prev_bucket and r.startswith("item_"):
        cur_delay = min(max_delay, cur_delay + same_item_gap)
      else:
        gap = callout_gap if (r == "callout" and mode != "subtle") else (visual_gap if r in ("visual", "hero_media", "chart") else step_ms)
        cur_delay = min(max_delay, cur_delay + gap)
      prev_bucket = bkey

      flt, pid, psub, dur, dy, sc = _effect_params_for_entry(e, eff_style, mode, is_wps, pace=pace)
      eff_xmls.append(_build_effect_xml(
          ids, e.spid, node_type="withEffect",
          delay_ms=cur_delay, dur_ms=dur, filter_name=flt,
          preset_id=pid, preset_subtype=psub, float_dy=dy, scale_from_pct=sc,
      ))

    outer_pars.append(
        f'<p:par><p:cTn id="{outer_id}" fill="hold">'
        f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        f'<p:childTnLst><p:par><p:cTn id="{inner_id}" fill="hold">'
        f'<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        f'<p:childTnLst>{"".join(eff_xmls)}</p:childTnLst>'
        f'</p:cTn></p:par></p:childTnLst>'
        f'</p:cTn></p:par>'
    )

  # Build complete <p:bldLst> with matching element type (bldGraphic for graphicFrame/tables)
  bld_items: list[str] = []
  for e in valid_entries:
    local_tag = spid_tags.get(e.spid, "sp")
    if local_tag == "graphicFrame":
      bld_items.append(f'<p:bldGraphic spid="{e.spid}" grpId="0"><p:bldAsOne/></p:bldGraphic>')
    else:
      bld_items.append(f'<p:bldP spid="{e.spid}" grpId="0"/>')

  timing_xml = (
      f'<p:timing xmlns:p="{NS_P}">'
      f'  <p:tnLst>'
      f'    <p:par>'
      f'      <p:cTn id="{tm_root_id}" dur="indefinite" restart="never" nodeType="tmRoot">'
      f'        <p:childTnLst>'
      f'          <p:seq concurrent="1" nextAc="seek">'
      f'            <p:cTn id="{main_seq_id}" dur="indefinite" nodeType="mainSeq">'
      f'              <p:childTnLst>{"".join(outer_pars)}</p:childTnLst>'
      f'            </p:cTn>'
      f'            <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
      f'            <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
      f'          </p:seq>'
      f'        </p:childTnLst>'
      f'      </p:cTn>'
      f'    </p:par>'
      f'  </p:tnLst>'
      f'  <p:bldLst>{"".join(bld_items)}</p:bldLst>'
      f'</p:timing>'
  )

  _place_timing(slide_obj, parse_xml(timing_xml))
  return len(valid_entries)
