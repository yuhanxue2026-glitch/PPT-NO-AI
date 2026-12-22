# -*- coding: utf-8 -*-
"""Deterministic 3-pass PPTX compilation facade & HTML exporter for PPT — No AI v2.0.

Preserves 100% backward compatibility with all v1 public symbols and blueprints while
orchestrating the modular v2 engines:
  - Pass 1 (Director Planning): typography_engine, design_tokens, chrome_styles, transition_choreographer
  - Pass 2 (28-Archetype Rendering + Bridges + Morph FX): archetypes/*, morph_fx, visual_assets, chart_renderer
  - Pass 3 (Native In-Slide Timing): animation_engine (<p:timing> zero-COM staggered entrances)
"""

from __future__ import annotations

import hashlib
import html as html_lib
import json
import random
from pathlib import Path
from typing import Any

import animation_engine
import archetypes
from archetypes import ARCHETYPE_REGISTRY, resolve_archetype
import chart_renderer
import chrome_styles
import design_tokens
import morph_fx
from slide_primitives import (
    CANVAS_H,
    CANVAS_W,
    PX_TO_EMU,
    PIL_OK as _PRIM_PIL_OK,
    MorphContext,
    SafeBox,
    SlideContext,
    autofit_font_pt,
    clamp_text,
    hex_to_tuple,
    px,
    resolve_and_downsample_image,
    rgb,
    tuple_to_hex,
)
import transition_choreographer
import typography_engine
import visual_assets
from visual_assets import (
    render_art_title_png,
    render_bg_atmosphere,
    render_brush_flourish_png,
    render_celadon_mountain_png,
    render_chinese_window_png,
    render_cinnabar_seal_png,
    render_curved_filmstrip_gif,
    render_effects_gallery,
    render_floating_mist_gif,
    render_frosted_glass_png,
    render_gif_ending,
    render_ink_splash_png,
    render_rolling_credits_gif,
    render_sculptural_numeral_png,
    render_spotlight_beam_png,
    render_spotlight_veil,
    render_sunburst_progress_gif,
    render_template_gallery,
    render_torn_paper_png,
    render_vinyl_spin_gif,
    render_wave_papercut_png,
)

PIL_OK = _PRIM_PIL_OK or visual_assets.PIL_OK

# Backward-compatible register definitions
CANONICAL_REGISTERS: dict[str, dict[str, Any]] = {
    "cn-party-civic": {"serious": True, "label": "中国党建/思政规范语体"},
    "cn-academic-group": {"serious": True, "label": "学术课题组会"},
    "cn-thesis-defense": {"serious": True, "label": "开题/毕业答辩"},
    "cn-course-general": {"serious": True, "label": "大学通识与专业课程汇报"},
    "cn-comp-pitch": {"serious": True, "label": "大创/挑战杯竞赛路演"},
    "cn-comp-roadshow": {"serious": True, "label": "大创/挑战杯竞赛路演"},
    "biz-consulting": {"serious": True, "label": "商业金字塔咨询"},
    "cn-biz-consulting": {"serious": True, "label": "商业金字塔咨询"},
    "intl-english-seminar": {"serious": True, "label": "English Academic Seminar"},
    "en-academic-seminar": {"serious": True, "label": "English Academic Seminar"},
    "jp-asia-formal": {"serious": True, "label": "日本东亚学会发表"},
    "jp-academic-gakkai": {"serious": True, "label": "日本东亚学会发表"},
    "casual-creative": {"serious": False, "label": "轻松创意/社团分享"},
}

REGISTER_ALIASES: dict[str, str] = {
    "party": "cn-party-civic", "civic": "cn-party-civic", "gov": "cn-party-civic",
    "academic": "cn-academic-group", "group": "cn-academic-group", "lab": "cn-academic-group",
    "thesis": "cn-thesis-defense", "defense": "cn-thesis-defense",
    "course": "cn-course-general", "general": "cn-course-general", "class": "cn-course-general",
    "roadshow": "cn-comp-roadshow", "pitch": "cn-comp-roadshow", "competition": "cn-comp-roadshow",
    "consulting": "cn-biz-consulting", "business": "cn-biz-consulting",
    "english": "en-academic-seminar", "en-seminar": "en-academic-seminar", "seminar": "en-academic-seminar",
    "japanese": "jp-academic-gakkai", "gakkai": "jp-academic-gakkai",
    "casual": "casual-creative", "club": "casual-creative", "creative": "casual-creative",
}

# Map each zero-pause cinema bridge recipe to its matching Morph FX anchor generator
_BRIDGE_TO_MORPH_FX: dict[str, str] = {
    "bridge_ae_strips": "morph_venetian_strips",
    "bridge_shutter_snap": "morph_shutter_blades",
    "bridge_iris_pulse": "morph_iris_portal",
    "bridge_tunnel_dive": "morph_tunnel_text",
    "bridge_3d_card_turn": "morph_3d_card_flip",
}

_RESTRAINED_GIF_OVERLAYS = {
    "55-sunburst-progress-gif",
    "56-curved-filmstrip-gif",
    "58-rotating-vinyl-disc-gif",
}


def normalize_register(reg_raw: str | None) -> tuple[str, bool]:
  """Return (canonical_register_id, is_recognized). Unknown values default safely to cn-course-general."""
  s = (reg_raw or "").strip().lower()
  if not s:
    return "cn-course-general", True
  if s in CANONICAL_REGISTERS:
    return s, True
  if s in REGISTER_ALIASES:
    return REGISTER_ALIASES[s], True
  for k, target in REGISTER_ALIASES.items():
    if k in s:
      return target, False
  return "cn-course-general", False


def _load_effects_catalog() -> tuple[dict[str, list[str]], set[str], set[str], dict[str, dict[str, Any]]]:
  """Load effects_60.json as the single source of truth for stage pools, wps_safe, and serious_ok."""
  eff_path = Path(__file__).resolve().parent.parent / "references" / "effects_60.json"
  items = json.loads(eff_path.read_text(encoding="utf-8"))
  pools: dict[str, list[str]] = {"opening": [], "setup": [], "development": [], "climax": [], "ending": []}
  wps_unsafe: set[str] = set()
  playful: set[str] = set()
  by_id: dict[str, dict[str, Any]] = {}
  for e in items:
    eid = e["id"]
    by_id[eid] = e
    st = e.get("stage", "development")
    pools.setdefault(st, []).append(eid)
    if not e.get("wps_safe", True):
      wps_unsafe.add(eid)
    if not e.get("serious_ok", True):
      playful.add(eid)
  return pools, wps_unsafe, playful, by_id


STAGE_EFFECT_POOLS, WPS_UNSAFE_IDS, PLAYFUL_IDS, EFFECTS_BY_ID = _load_effects_catalog()

# Backward-compatible helper aliases
_clamp_text = clamp_text
resolve_font_path = typography_engine.resolve_font_path


def has_truetype_cjk_font(style_hint: str = "") -> bool:
  return PIL_OK and (typography_engine.resolve_font_path(style_hint) is not None)


def render_dual_curve_chart(chart: dict[str, Any], out_path: Path, tpl: dict[str, Any], dark: bool) -> str:
  """Backward-compatible wrapper delegating to v2 publication chart_renderer."""
  colors = design_tokens.resolve_theme_colors(tpl, "dark" if dark else "light")
  typo_prof = typography_engine.get_typography_profile(tpl)
  return chart_renderer.render_dual_curve_chart(chart, Path(out_path), colors, typography=typo_prof, dark=dark)


def resolve_effect_seed(
    blueprint: dict[str, Any],
    req_card: dict[str, Any] | None = None,
    cli_seed: int | None = None,
) -> tuple[int, str]:
  """Resolve effect/palette RNG seed: fresh random per run unless pinned via --seed or blueprint effect_seed."""
  if cli_seed is not None:
    return int(cli_seed), "cli"
  for src in (req_card or {}, blueprint):
    if src.get("effect_seed") is not None:
      try:
        return int(src["effect_seed"]), "blueprint"
      except (TypeError, ValueError):
        return int(hashlib.md5(str(src["effect_seed"]).encode("utf-8")).hexdigest()[:8], 16), "blueprint"
  return random.SystemRandom().randint(100000, 999999999), "random"


def derive_deterministic_seed(
    blueprint: dict[str, Any],
    req_card: dict[str, Any] | None = None,
    cli_seed: int | None = None,
) -> int:
  """Backward-compatible wrapper returning only the integer seed."""
  return resolve_effect_seed(blueprint, req_card, cli_seed=cli_seed)[0]


def slide_narrative_stage(idx: int, total: int, arch: str) -> str:
  """Map a slide into one of 5 narrative stages: opening, setup, development, climax, ending."""
  canon = resolve_archetype(arch, default=str(arch or "three_pillars"))
  if idx == 0 or canon in ("cover_cutout", "cover_editorial_split", "cover_bold_poster"):
    return "opening"
  if idx >= max(1, total - 2) or canon in ("gif_ending", "references_grid", "summary_takeaways"):
    return "ending"
  if canon in (
      "fan_overview", "fan_chart_relay", "spotlight_steps", "wave_bridge",
      "timeline_sequence", "section_hero", "big_statement", "versus_matrix", "bento_grid",
  ):
    return "climax"
  if idx <= max(1, int(total * 0.3)):
    return "setup"
  return "development"


def choreograph_slide_effects(
    idx: int,
    total: int,
    arch: str,
    base_effs: set[str],
    rng: random.Random | None = None,
) -> set[str]:
  """Guard bibliography and GIF finale slides while respecting explicit curated selections."""
  canon = resolve_archetype(arch, default=str(arch or "three_pillars"))
  if canon == "references_grid":
    kept = base_effs & {
        "12-progress-ribbon-sync", "10-museum-mat-frame", "15-gongbi-ruled-border",
        "43-morph-number-counter", "49-typewriter-char-reveal",
    }
    return kept or {"12-progress-ribbon-sync"}
  if canon == "gif_ending":
    allowed = base_effs & {
        "41-gif-luminous-finale", "59-rolling-credits-gif", "60-scroll-zoom-reveal",
        "02-cinematic-letterbox", "42-ink-calligraphy-seal", "46-ink-splash-expand",
    }
    return allowed
  return set(base_effs)


def resolve_slide_effects(
    idx: int,
    total: int,
    sdata: dict[str, Any],
    blueprint: dict[str, Any],
    req_card: dict[str, Any] | None = None,
    is_wps: bool = False,
    rng: random.Random | None = None,
    recent_effects: set[str] | None = None,
) -> set[str]:
  """Canonical effect resolver preserved for CLI validation & compatibility."""
  arch = sdata.get("archetype", "three_pillars")
  local_rng = rng if rng is not None else random.Random(resolve_effect_seed(blueprint, req_card)[0] + idx * 97)
  explicit = {str(x) for x in (sdata.get("effects") or []) if str(x) in EFFECTS_BY_ID}
  if explicit:
    base = explicit
  else:
    deck_explicit = {
        str(x) for x in (blueprint.get("effects") or (req_card or {}).get("selected_effects") or [])
        if str(x) in EFFECTS_BY_ID
    }
    if deck_explicit:
      base = deck_explicit
    else:
      stage = slide_narrative_stage(idx, total, arch)
      pool = list(STAGE_EFFECT_POOLS.get(stage, STAGE_EFFECT_POOLS["development"]))
      reg_id, _ = normalize_register((req_card or {}).get("register") or blueprint.get("register"))
      allow_playful = bool((req_card or {}).get("allow_playful") or blueprint.get("allow_playful"))
      serious = CANONICAL_REGISTERS.get(reg_id, {"serious": True})["serious"] and not allow_playful
      if is_wps:
        pool = [e for e in pool if e not in WPS_UNSAFE_IDS]
      if serious:
        pool = [e for e in pool if e not in PLAYFUL_IDS]
      k_pick = 2 if stage in ("opening", "ending") else 3
      fresh = [e for e in pool if not recent_effects or e not in recent_effects]
      if len(fresh) >= k_pick:
        base = set(local_rng.sample(fresh, k=k_pick))
      else:
        picked = list(fresh)
        rem = [e for e in pool if e not in picked]
        picked.extend(local_rng.sample(rem, k=min(max(0, k_pick - len(picked)), len(rem))))
        base = set(picked)
  return choreograph_slide_effects(idx, total, arch, base, rng=local_rng)


def _explicit_slide_effects(
    sdata: dict[str, Any],
    blueprint: dict[str, Any],
    req_card: dict[str, Any] | None,
) -> set[str]:
  """Return ONLY explicitly requested effects so v2 never pollutes slides with random corner stickers."""
  sl_eff = {str(x) for x in (sdata.get("effects") or []) if str(x) in EFFECTS_BY_ID}
  if sl_eff:
    return sl_eff
  deck_eff = {
      str(x) for x in (blueprint.get("effects") or (req_card or {}).get("selected_effects") or [])
      if str(x) in EFFECTS_BY_ID
  }
  return deck_eff


def _render_restrained_gif_overlays(
    ctx: SlideContext,
    effs: set[str],
    serious: bool,
    allow_playful: bool,
) -> None:
  """Render optional restrained animated GIF accents ONLY when explicitly requested in blueprint."""
  active_gifs = effs & _RESTRAINED_GIF_OVERLAYS
  if not active_gifs:
    return
  arch = str(ctx.sdata.get("archetype") or "")
  if arch in ("cover_cutout", "cover_editorial_split", "cover_bold_poster", "spotlight_steps", "gif_ending", "references_grid"):
    return

  pg = ctx.slide_num
  total = max(1, ctx.total)
  c = ctx.c
  asset_dir = ctx.asset_dir

  if "55-sunburst-progress-gif" in active_gifs:
    pct_lbl = f"{int(round((pg / float(total)) * 100))}%"
    sb_gif = render_sunburst_progress_gif(
        asset_dir / f"sunburst_{pg:02d}.gif", c.bg_hx, c.acc_hx, c.sec_hx, c.is_dark, label=pct_lbl,
    )
    if sb_gif and Path(sb_gif).exists():
      gx, gy, gs = (710, 96, 96) if arch in ("split_compare", "wave_bridge") else (1736, 94, 96)
      ctx.slide.shapes.add_picture(sb_gif, px(gx), px(gy), px(gs), px(gs)).name = "!!sunburst_gif"

  if "56-curved-filmstrip-gif" in active_gifs:
    fs_gif = render_curved_filmstrip_gif(
        asset_dir / f"filmstrip_{pg:02d}.gif", c.bg_hx, c.acc_hx, c.sec_hx, c.is_dark,
    )
    if fs_gif and Path(fs_gif).exists():
      if arch == "three_pillars":
        pos = (1278, 108, 428, 72)
      elif arch == "timeline_sequence":
        pos = (1334, 806, 460, 82)
      elif arch == "fan_chart_relay":
        pos = (668, 868, 404, 74)
      else:
        pos = (1376, 908, 456, 80)
      ctx.slide.shapes.add_picture(fs_gif, px(pos[0]), px(pos[1]), px(pos[2]), px(pos[3])).name = "!!filmstrip_gif"

  if "58-rotating-vinyl-disc-gif" in active_gifs and (not serious or allow_playful):
    vn_gif = render_vinyl_spin_gif(
        asset_dir / f"vinyl_{pg:02d}.gif", c.bg_hx, c.acc_hx, c.sec_hx, c.is_dark,
    )
    if vn_gif and Path(vn_gif).exists():
      if arch == "timeline_sequence":
        pos = (1696, 802, 118, 118)
      elif arch in ("three_pillars", "fan_chart_relay"):
        pos = (1734, 94, 102, 102)
      elif arch == "split_compare":
        pos = (700, 94, 100, 100)
      else:
        pos = (1718, 864, 118, 118)
      ctx.slide.shapes.add_picture(vn_gif, px(pos[0]), px(pos[1]), px(pos[2]), px(pos[3])).name = "!!vinyl_gif"


def _write_speaker_notes(sl: Any, sdata: dict[str, Any]) -> None:
  speaker = str(sdata.get("speaker") or "").strip()
  notes = str(sdata.get("notes") or "")
  if speaker or notes:
    clean_notes = notes.strip()
    if clean_notes.startswith(("【主讲：", "主讲：")):
      sl.notes_slide.notes_text_frame.text = clean_notes
    else:
      sl.notes_slide.notes_text_frame.text = f"【主讲：{speaker or '汇报人'}】\n{notes}".strip()


def _extract_hint(sdata: dict[str, Any], sec_num_str: str, bridge_id: str | None = None) -> dict[str, Any]:
  ct = sdata.get("content", {}) or {}
  title = str(ct.get("title") or ct.get("hero_title") or ct.get("art_title") or sdata.get("section") or "").strip()
  hint: dict[str, Any] = {
      "title": title,
      "section_num": str(ct.get("section_num") or sec_num_str),
  }
  if bridge_id == "bridge_tunnel_dive":
    sec_t = str(ct.get("title") or sdata.get("section") or title)
    hint["tunnel_word"] = morph_fx._bridge_word_from_title(sec_t)
  return hint


def _render_slide_v2(
    sl: Any,
    idx: int,
    total: int,
    sdata: dict[str, Any],
    template: dict[str, Any],
    typography: dict[str, str],
    asset_dir: Path,
    *,
    mode: str,
    prev_mode: str,
    next_mode: str,
    plan: dict[str, Any],
    prev_sdata: dict[str, Any] | None,
    next_sdata: dict[str, Any] | None,
    eff_chrome: str,
    eff_transition_preset: str,
    eff_anim_mode: str,
    is_wps: bool,
    serious: bool,
    allow_playful: bool,
    editable_titles: bool,
    active_effs: set[str],
    transition_dur_ms: int | None,
    pace: str = "cinema",
    density: str = "rich",
    wordart_mode: str = "all",
    credits: list[str] | None = None,
    group_members: list[str] | None = None,
    bp_dir: Path | None = None,
    attribution_map: dict[str, str] | None = None,
    downsample_stats: list[dict[str, Any]] | None = None,
    empty_image_slots: list[dict[str, Any]] | None = None,
    spotlight_standalone: bool = False,
) -> dict[str, Any]:
  """Execute Pass 2 (archetype + Morph FX + transition) & Pass 3 (<p:timing> animation) for one slide."""
  colors_resolver = lambda m: design_tokens.resolve_theme_colors(template, m)
  cur_colors = colors_resolver(mode)
  safe_box = chrome_styles.get_safe_box(eff_chrome, density=density)
  arch = resolve_archetype(sdata.get("archetype", "three_pillars"))
  sec_idx = int(plan.get("section_index", 1))
  sec_num_str = f"{sec_idx:02d}"

  sdata_render = dict(sdata)
  sdata_render["archetype"] = arch

  morph_ctx = MorphContext(
      incoming_fx=str(plan.get("morph_fx") or ""),
      outgoing_fx=str(plan.get("outgoing_morph_fx") or ""),
      shared_anchors_in=set(plan.get("shared_anchors_in") or ()),
      shared_anchors_out=set(plan.get("shared_anchors_out") or ()),
      section_index=sec_idx,
      section_num_str=sec_num_str,
      prev_theme_mode=prev_mode,
      next_theme_mode=next_mode,
      transition_preset=eff_transition_preset,
      extra={
          "bridge_before": plan.get("bridge_before"),
          "bridge_after": plan.get("bridge_after"),
      },
  )

  ctx = SlideContext(
      slide=sl,
      slide_idx=idx,
      total=total,
      sdata=sdata_render,
      template=template,
      colors=cur_colors,
      typography=typography,
      asset_dir=asset_dir,
      safe_box=safe_box,
      morph=morph_ctx,
      is_wps=is_wps,
      editable_titles=editable_titles,
      chrome_style=eff_chrome,
      density=density,
      wordart_mode=wordart_mode,
      active_effects=active_effs,
      bp_dir=bp_dir,
      attribution_map=attribution_map,
      downsample_stats=downsample_stats,
      empty_image_slots=empty_image_slots,
      credits=credits,
      group_members=group_members,
      spotlight_standalone=spotlight_standalone,
      colors_resolver=colors_resolver,
  )

  _write_speaker_notes(sl, sdata)

  # Pass 2a: Render canonical v2 archetype (all 28 registered layouts)
  renderer = ARCHETYPE_REGISTRY[arch]
  renderer(ctx)

  # Optional restrained GIF accents (strictly opt-in via explicit effects!)
  _render_restrained_gif_overlays(ctx, active_effs, serious=serious, allow_playful=allow_playful)

  # Pass 2b: Apply AE-grade procedural Morph FX anchors (strictly non-occluding offscreen parking)
  bridge_before = plan.get("bridge_before") if (not is_wps and idx > 0) else None
  bridge_after = plan.get("bridge_after") if (not is_wps and next_sdata is not None) else None

  if not is_wps:
    # Incoming anchors
    if bridge_before:
      b_fx_in = _BRIDGE_TO_MORPH_FX.get(str(bridge_before))
      if b_fx_in:
        in_hint = _extract_hint(sdata, sec_num_str, bridge_id=str(bridge_before))
        morph_fx.apply_morph_fx_incoming(ctx, b_fx_in, prev_ctx_hint=in_hint)
    elif plan.get("morph_fx"):
      prev_hint = _extract_hint(prev_sdata or sdata, sec_num_str)
      morph_fx.apply_morph_fx_incoming(ctx, str(plan["morph_fx"]), prev_ctx_hint=prev_hint)

    # Outgoing anchors
    if bridge_after:
      b_fx_out = _BRIDGE_TO_MORPH_FX.get(str(bridge_after))
      if b_fx_out:
        out_hint = _extract_hint(next_sdata or sdata, sec_num_str, bridge_id=str(bridge_after))
        morph_fx.apply_morph_fx_outgoing(ctx, b_fx_out, next_ctx_hint=out_hint)
    elif plan.get("outgoing_morph_fx"):
      next_hint = _extract_hint(next_sdata or sdata, sec_num_str)
      morph_fx.apply_morph_fx_outgoing(ctx, str(plan["outgoing_morph_fx"]), next_ctx_hint=next_hint)

  # Pass 2c: Apply 4-generation schema-valid OOXML transition
  apply_plan: dict[str, Any] = dict(plan)
  if bridge_before:
    bspec = transition_choreographer.get_bridge_spec(str(bridge_before))
    apply_plan["transition_id"] = "morph_object"
    apply_plan["dur_ms"] = transition_choreographer.scale_dur_ms(
        int((bspec or {}).get("out_dur_ms", 1450)), pace,
    )

  tr_info = transition_choreographer.apply_slide_transition(
      sl, apply_plan, is_wps=is_wps, transition_dur_ms=transition_dur_ms,
  )

  # Pass 3: Native OOXML <p:timing> staggered entrance animation (never animates !! Morph anchors)
  sl_anim_mode = str(sdata.get("anim_mode", eff_anim_mode) or eff_anim_mode).strip().lower()
  sl_anim_style = str(sdata.get("anim_style") or plan.get("anim_style_hint") or "anim_stagger_float").strip()
  anim_count = animation_engine.inject_slide_animations(
      sl, ctx.anim, anim_mode=sl_anim_mode, style=sl_anim_style, is_wps=is_wps, pace=pace,
  )

  return {
      "archetype": arch,
      "theme_mode": mode,
      "transition_id": tr_info.get("transition_id"),
      "dur_ms": int(tr_info.get("dur_ms") or apply_plan.get("dur_ms") or 0),
      "morph_fx": plan.get("morph_fx"),
      "bridge_before": bridge_before,
      "animations": anim_count,
  }


def compile_deck_pptx(
    blueprint: dict[str, Any],
    template: dict[str, Any],
    req_card: dict[str, Any] | None,
    out_pptx: Path,
    media_manifest: dict[str, Any] | None = None,
    workdir: Path | None = None,
    bp_dir: Path | None = None,
    effect_seed: int | None = None,
    transition_mode: str = "auto",
    transition_dur_ms: int | None = None,
    transition_preset: str = "auto",
    cinema_bridges: str = "off",
    chrome_style: str = "auto",
    anim_mode: str = "stagger",
    palette_rhythm: str = "editorial_wave",
    pace: str = "cinema",
    density: str = "rich",
    wordart_mode: str = "all",
    disable_mesh_aura: bool = True,
) -> dict[str, Any]:
  """Compile a complete 1920x1080 OOXML-compliant PPTX deck through the 3-pass v2 pipeline."""
  from pptx import Presentation

  prs = Presentation()
  prs.slide_width = px(CANVAS_W)
  prs.slide_height = px(CANVAS_H)
  blank = prs.slide_layouts[6]

  target_player = str((req_card or {}).get("target_player") or blueprint.get("target_player") or "office")
  is_wps = target_player.lower() == "wps"
  asset_dir = (workdir if workdir is not None else out_pptx.parent / ".ppt-no-ai") / "assets"
  asset_dir.mkdir(parents=True, exist_ok=True)

  credits: list[str] = []
  attribution_map: dict[str, str] = {}
  if media_manifest:
    for item in media_manifest.get("items", []):
      attr = " ".join(str(item.get("attribution") or "").split())
      if attr:
        if attr not in credits:
          credits.append(attr)
        lp = str(item.get("local_path") or "")
        if lp:
          attribution_map[lp] = attr
          attribution_map[Path(lp).name] = attr

  slides_data = list(blueprint.get("slides") or [])
  total = len(slides_data)
  # Default 100% individually editable native titles/WordArt unless explicitly set to False
  raw_edit = (req_card or {}).get("editable_titles")
  if raw_edit is None:
    raw_edit = blueprint.get("editable_titles")
  editable_titles = True if raw_edit is None else bool(raw_edit)
  group_members = list((req_card or {}).get("group_members") or blueprint.get("group_members") or [])
  seed_val, seed_source = resolve_effect_seed(blueprint, req_card, cli_seed=effect_seed)
  reg_raw = (req_card or {}).get("register") or blueprint.get("register")
  reg_id, reg_recognized = normalize_register(reg_raw)
  allow_playful = bool((req_card or {}).get("allow_playful") or blueprint.get("allow_playful"))
  serious = CANONICAL_REGISTERS.get(reg_id, {"serious": True})["serious"] and not allow_playful

  # ------------------------------------------------------------------
  # Pass 1: Global Director Planning
  # ------------------------------------------------------------------
  typography = typography_engine.get_typography_profile(template)

  raw_chrome = chrome_style if (chrome_style and chrome_style != "auto") else str(template.get("chrome_style", "editorial_minimal"))
  eff_chrome = chrome_styles.normalize_chrome_style(raw_chrome, fallback="editorial_minimal")

  eff_palette_rhythm = str(palette_rhythm or "editorial_wave").strip().lower()
  surface_modes = design_tokens.plan_palette_rhythm(slides_data, template, rhythm=eff_palette_rhythm)

  eff_transition_preset = transition_choreographer.resolve_preset_name(transition_preset, template)
  eff_pace, _ = transition_choreographer.resolve_pace(pace)
  eff_density = str(density or "rich").strip().lower()
  if eff_density not in ("rich", "balanced", "minimal"):
    eff_density = "rich"
  eff_wordart = str(wordart_mode or "all").strip().lower()
  if eff_wordart not in ("all", "hero", "off"):
    eff_wordart = "all"
  eff_cinema_bridges = str(cinema_bridges or "off").strip().lower()
  eff_anim_mode = str(anim_mode or "stagger").strip().lower()

  choreo_plans = transition_choreographer.plan_deck_choreography(
      slides_data,
      template,
      preset=eff_transition_preset,
      transition_mode=transition_mode,
      is_wps=is_wps,
      cinema_bridges=eff_cinema_bridges,
      serious_register=serious,
      seed=seed_val,
      pace=eff_pace,
  )

  # Ensure spotlight_steps knows whether it's standalone (avoids permanent dimmed trap)
  spot_count = sum(1 for s in slides_data if resolve_archetype(s.get("archetype", "")) == "spotlight_steps")

  # Respect explicit disable_mesh_aura (default True -> guaranteed zero AI aura blobs)
  tpl_effective = dict(template)
  if disable_mesh_aura and str(tpl_effective.get("bg_texture", "clean")).lower() in ("mesh", "mesh_aura", "bokeh", "watercolor"):
    tpl_effective["bg_texture"] = "clean"

  # ------------------------------------------------------------------
  # Pass 2 & Pass 3: Render 28 Archetypes + Zero-Pause Bridges + Morph FX + <p:timing>
  # ------------------------------------------------------------------
  downsample_stats: list[dict[str, Any]] = []
  empty_image_slots: list[dict[str, Any]] = []
  slide_effects_log: list[dict[str, Any]] = []
  slide_transitions_log: list[dict[str, Any]] = []
  bridge_count = 0

  for idx, sdata in enumerate(slides_data):
    plan = choreo_plans[idx]
    mode = surface_modes[idx]
    prev_mode = surface_modes[idx - 1] if idx > 0 else mode
    next_mode = surface_modes[idx + 1] if idx + 1 < total else mode
    prev_sdata = slides_data[idx - 1] if idx > 0 else None
    next_sdata = slides_data[idx + 1] if idx + 1 < total else None

    arch = resolve_archetype(sdata.get("archetype", "three_pillars"))
    active_effs = choreograph_slide_effects(
        idx, total, arch, _explicit_slide_effects(sdata, blueprint, req_card),
        rng=random.Random(seed_val + idx * 97),
    )

    # Zero-pause two-stage AE cinema bridge inserted right before this slide
    if plan.get("bridge_before") and (not is_wps) and idx > 0:
      prev_colors = design_tokens.resolve_theme_colors(tpl_effective, prev_mode)
      cur_colors = design_tokens.resolve_theme_colors(tpl_effective, mode)
      sec_title = str(sdata.get("content", {}).get("title") or sdata.get("section") or "")
      morph_fx.insert_cinema_bridge_slide(
          prs,
          blank,
          str(plan["bridge_before"]),
          prev_colors,
          cur_colors,
          template=tpl_effective,
          typography=typography,
          asset_dir=asset_dir,
          section_title=sec_title,
          is_wps=is_wps,
          pace=eff_pace,
      )
      bridge_count += 1

    sl = prs.slides.add_slide(blank)
    slide_edit = bool(sdata.get("editable_titles", editable_titles))

    render_meta = _render_slide_v2(
        sl,
        idx,
        total,
        sdata,
        tpl_effective,
        typography,
        asset_dir,
        mode=mode,
        prev_mode=prev_mode,
        next_mode=next_mode,
        plan=plan,
        prev_sdata=prev_sdata,
        next_sdata=next_sdata,
        eff_chrome=eff_chrome,
        eff_transition_preset=eff_transition_preset,
        eff_anim_mode=eff_anim_mode,
        is_wps=is_wps,
        serious=serious,
        allow_playful=allow_playful,
        editable_titles=slide_edit,
        active_effs=active_effs,
        transition_dur_ms=transition_dur_ms,
        pace=eff_pace,
        density=eff_density,
        wordart_mode=eff_wordart,
        credits=(credits if idx == total - 1 else None),
        group_members=group_members,
        bp_dir=bp_dir,
        attribution_map=attribution_map,
        downsample_stats=downsample_stats,
        empty_image_slots=empty_image_slots,
        spotlight_standalone=(spot_count == 1),
    )

    slide_effects_log.append({
        "slide": idx + 1,
        "archetype": render_meta["archetype"],
        "stage": slide_narrative_stage(idx, total, render_meta["archetype"]),
        "effects": sorted(active_effs),
    })
    slide_transitions_log.append({
        "slide": idx + 1,
        "pptx_slide": len(prs.slides),
        **render_meta,
    })

  # Embed provenance metadata in OOXML core_properties safely clamped to <= 255 chars
  prs.core_properties.category = clamp_text(f"PPT-No-AI v2 | {template['id']} | {reg_id}", 255)
  if credits:
    prs.core_properties.comments = clamp_text("Image Credits: " + "; ".join(credits), 255)

  out_pptx.parent.mkdir(parents=True, exist_ok=True)
  prs.save(str(out_pptx))
  return {
      "output": str(out_pptx),
      "slide_count": total,
      "pptx_slide_count": len(prs.slides),
      "template": template["id"],
      "target_player": target_player,
      "best_player": "WPS Office / PowerPoint" if is_wps else "Microsoft PowerPoint 2024 / 365 (Morph + p14/p15)",
      "register": reg_id,
      "register_recognized": reg_recognized,
      "effect_seed": seed_val,
      "seed_source": seed_source,
      "transition_preset": eff_transition_preset,
      "pace": eff_pace,
      "density": eff_density,
      "wordart_mode": eff_wordart,
      "chrome_style": eff_chrome,
      "anim_mode": eff_anim_mode,
      "palette_rhythm": eff_palette_rhythm,
      "cinema_bridges": eff_cinema_bridges,
      "bridge_count": bridge_count,
      "slide_transitions": slide_transitions_log,
      "typography_profile": typography,
      "slide_effects": slide_effects_log,
      "downsampled_images": downsample_stats,
      "empty_image_slots": empty_image_slots,
      "credits_embedded": len(credits),
      "asset_dir": str(asset_dir),
  }


def patch_single_slide_pptx(
    pptx_path: Path,
    blueprint: dict[str, Any],
    template: dict[str, Any],
    req_card: dict[str, Any] | None,
    slide_num: int,
    out_pptx: Path,
    workdir: Path | None = None,
    bp_dir: Path | None = None,
    effect_seed: int | None = None,
    transition_mode: str = "auto",
    transition_dur_ms: int | None = None,
    transition_preset: str = "auto",
    cinema_bridges: str = "off",
    chrome_style: str = "auto",
    anim_mode: str = "stagger",
    palette_rhythm: str = "editorial_wave",
    pace: str = "cinema",
    density: str = "rich",
    wordart_mode: str = "all",
    disable_mesh_aura: bool = True,
) -> dict[str, Any]:
  """Hot-patch slide_num (1-based logical blueprint slide) in-place using the v2 3-pass engine."""
  from pptx import Presentation

  prs = Presentation(str(pptx_path))
  slides_data = list(blueprint.get("slides") or [])

  # Map logical slide numbers cleanly even when [AUTO_BRIDGE] frames exist inside PPTX
  content_slides = []
  for s in prs.slides:
    is_bridge = False
    try:
      if s.has_notes_slide and "[AUTO_BRIDGE]" in (s.notes_slide.notes_text_frame.text or ""):
        is_bridge = True
    except Exception:
      pass
    if not is_bridge:
      content_slides.append(s)
  target_pool = content_slides if len(content_slides) == len(slides_data) else list(prs.slides)

  if slide_num < 1 or slide_num > len(target_pool) or slide_num > len(slides_data):
    raise IndexError(f"Slide {slide_num} out of bounds (pptx_content={len(target_pool)}, blueprint={len(slides_data)})")

  sl = target_pool[slide_num - 1]
  spTree = sl.shapes._spTree
  for child in list(spTree):
    tag = child.tag.split("}")[-1]
    if tag not in ("nvGrpSpPr", "grpSpPr"):
      spTree.remove(child)

  target_player = str((req_card or {}).get("target_player") or blueprint.get("target_player") or "office")
  is_wps = target_player.lower() == "wps"
  asset_dir = (workdir if workdir is not None else out_pptx.parent / ".ppt-no-ai") / "assets"
  asset_dir.mkdir(parents=True, exist_ok=True)

  idx = slide_num - 1
  total = len(slides_data)
  sdata = slides_data[idx]
  seed_val, seed_source = resolve_effect_seed(blueprint, req_card, cli_seed=effect_seed)
  reg_raw = (req_card or {}).get("register") or blueprint.get("register")
  reg_id, _ = normalize_register(reg_raw)
  allow_playful = bool((req_card or {}).get("allow_playful") or blueprint.get("allow_playful"))
  serious = CANONICAL_REGISTERS.get(reg_id, {"serious": True})["serious"] and not allow_playful

  typography = typography_engine.get_typography_profile(template)
  raw_chrome = chrome_style if (chrome_style and chrome_style != "auto") else str(template.get("chrome_style", "editorial_minimal"))
  eff_chrome = chrome_styles.normalize_chrome_style(raw_chrome, fallback="editorial_minimal")
  eff_palette_rhythm = str(palette_rhythm or "editorial_wave").strip().lower()
  surface_modes = design_tokens.plan_palette_rhythm(slides_data, template, rhythm=eff_palette_rhythm)
  eff_transition_preset = transition_choreographer.resolve_preset_name(transition_preset, template)
  eff_pace, _ = transition_choreographer.resolve_pace(pace)
  eff_density = str(density or "rich").strip().lower()
  if eff_density not in ("rich", "balanced", "minimal"):
    eff_density = "rich"
  eff_wordart = str(wordart_mode or "all").strip().lower()
  if eff_wordart not in ("all", "hero", "off"):
    eff_wordart = "all"
  eff_cinema_bridges = str(cinema_bridges or "off").strip().lower()
  eff_anim_mode = str(anim_mode or "stagger").strip().lower()

  choreo_plans = transition_choreographer.plan_deck_choreography(
      slides_data,
      template,
      preset=eff_transition_preset,
      transition_mode=transition_mode,
      is_wps=is_wps,
      cinema_bridges=eff_cinema_bridges,
      serious_register=serious,
      seed=seed_val,
      pace=eff_pace,
  )
  plan = choreo_plans[idx]
  mode = surface_modes[idx]
  prev_mode = surface_modes[idx - 1] if idx > 0 else mode
  next_mode = surface_modes[idx + 1] if idx + 1 < total else mode

  tpl_effective = dict(template)
  if disable_mesh_aura and str(tpl_effective.get("bg_texture", "clean")).lower() in ("mesh", "mesh_aura", "bokeh", "watercolor"):
    tpl_effective["bg_texture"] = "clean"

  raw_edit = sdata.get("editable_titles")
  if raw_edit is None:
    raw_edit = (req_card or {}).get("editable_titles")
  if raw_edit is None:
    raw_edit = blueprint.get("editable_titles")
  editable_titles = True if raw_edit is None else bool(raw_edit)
  group_members = list((req_card or {}).get("group_members") or blueprint.get("group_members") or [])
  spot_count = sum(1 for s in slides_data if resolve_archetype(s.get("archetype", "")) == "spotlight_steps")
  active_effs = choreograph_slide_effects(
      idx, total, sdata.get("archetype", "three_pillars"),
      _explicit_slide_effects(sdata, blueprint, req_card),
      rng=random.Random(seed_val + idx * 97),
  )

  render_meta = _render_slide_v2(
      sl,
      idx,
      total,
      sdata,
      tpl_effective,
      typography,
      asset_dir,
      mode=mode,
      prev_mode=prev_mode,
      next_mode=next_mode,
      plan=plan,
      prev_sdata=(slides_data[idx - 1] if idx > 0 else None),
      next_sdata=(slides_data[idx + 1] if idx + 1 < total else None),
      eff_chrome=eff_chrome,
      eff_transition_preset=eff_transition_preset,
      eff_anim_mode=eff_anim_mode,
      is_wps=is_wps,
      serious=serious,
      allow_playful=allow_playful,
      editable_titles=editable_titles,
      active_effs=active_effs,
      transition_dur_ms=transition_dur_ms,
      pace=eff_pace,
      density=eff_density,
      wordart_mode=eff_wordart,
      group_members=group_members,
      bp_dir=bp_dir,
      spotlight_standalone=(spot_count == 1),
  )

  out_pptx.parent.mkdir(parents=True, exist_ok=True)
  prs.save(str(out_pptx))
  return {
      "patched_slide": slide_num,
      "output": str(out_pptx),
      "effect_seed": seed_val,
      "seed_source": seed_source,
      "effects": sorted(active_effs),
      "transition_preset": eff_transition_preset,
      "pace": eff_pace,
      "density": eff_density,
      "wordart_mode": eff_wordart,
      "chrome_style": eff_chrome,
      "anim_mode": eff_anim_mode,
      "palette_rhythm": eff_palette_rhythm,
      **render_meta,
  }


def build_standalone_html(
    blueprint: dict[str, Any],
    template: dict[str, Any],
    out_html: Path,
    palette_rhythm: str = "editorial_wave",
) -> str:
  """Export a self-contained 1920x1080 keyboard-driven HTML presentation supporting all 28 archetypes."""
  slides = list(blueprint.get("slides") or [])
  surface_modes = design_tokens.plan_palette_rhythm(slides, template, rhythm=palette_rhythm)
  esc = lambda v: html_lib.escape(str(v or ""))

  cards_html: list[str] = []
  for idx, s in enumerate(slides):
    ct = s.get("content", {}) or {}
    mode = surface_modes[idx] if idx < len(surface_modes) else "light"
    cols = design_tokens.resolve_theme_colors(template, mode)
    bg_hx, ink_hx, muted_hx, line_hx, acc_hx, surf_hx = (
        cols.bg_hx, cols.ink_hx, cols.muted_hx, cols.line_hx, cols.acc_hx, cols.surf_alt_hx,
    )

    sec_num = str(ct.get("section_num") or "").strip()
    title = (
        ct.get("hero_title")
        or ct.get("art_title")
        or ct.get("title")
        or ct.get("right_title")
        or ct.get("heading")
        or s.get("section", "")
    )
    eyebrow = ct.get("eyebrow") or ct.get("kicker") or s.get("section", "")
    body_bits: list[str] = []

    if sec_num:
      body_bits.append(f"<div style='font-size:128px;font-weight:700;line-height:1;color:{acc_hx};margin-bottom:12px'>{esc(sec_num)}</div>")
    if ct.get("statement"):
      body_bits.append(f"<blockquote style='font-size:52px;font-weight:700;line-height:1.35;margin:16px 0 24px;max-width:1460px;border-left:6px solid {acc_hx};padding-left:32px'>{esc(ct['statement'])}</blockquote>")
      if ct.get("attribution"):
        body_bits.append(f"<p style='font-size:22px;color:{muted_hx}'>— {esc(ct['attribution'])}</p>")
    if ct.get("subtitle") or ct.get("pill_title"):
      body_bits.append(f"<p style='font-size:28px;color:{muted_hx};margin:0 0 18px'>{esc(ct.get('subtitle') or ct.get('pill_title'))}</p>")
    if ct.get("heading") and ct.get("heading") != title:
      body_bits.append(f"<h2 style='font-size:34px;margin:0 0 14px'>{esc(ct['heading'])}</h2>")
    if ct.get("lead") or ct.get("left_body"):
      body_bits.append(f"<p style='font-size:24px;line-height:1.65;max-width:1360px;color:{muted_hx}'>{esc(ct.get('lead') or ct.get('left_body'))}</p>")
    if ct.get("takeaway"):
      body_bits.append(f"<p style='font-size:22px;line-height:1.6;max-width:1360px;border-left:4px solid {acc_hx};padding-left:18px;margin-top:20px'>{esc(ct['takeaway'])}</p>")

    if ct.get("kpis"):
      khtml = "".join(
          f"<div style='flex:1;padding:24px 0;border-top:2px solid {acc_hx}'>"
          f"<div style='font-size:52px;font-weight:700'>{esc(k.get('value'))} <span style='font-size:24px;color:{muted_hx}'>{esc(k.get('unit'))}</span></div>"
          f"<div style='font-size:18px;color:{acc_hx};margin-top:4px'>{esc(k.get('delta'))}</div>"
          f"<div style='font-size:19px;color:{muted_hx};margin-top:8px'>{esc(k.get('label'))}</div></div>"
          for k in ct["kpis"][:4]
      )
      body_bits.append(f"<div style='display:flex;gap:36px;margin-top:26px'>{khtml}</div>")

    if ct.get("cells"):
      chtml = "".join(
          f"<div style='flex:1;padding:24px;background:{surf_hx};border-top:3px solid {acc_hx}'>"
          f"<div style='font-size:15px;color:{acc_hx};letter-spacing:1px'>{esc(cl.get('tag'))}</div>"
          f"<div style='font-size:40px;font-weight:700;margin:8px 0'>{esc(cl.get('metric'))}</div>"
          f"<h3 style='font-size:24px;margin:6px 0'>{esc(cl.get('heading'))}</h3>"
          f"<p style='font-size:18px;line-height:1.5;color:{muted_hx}'>{esc(cl.get('body'))}</p></div>"
          for cl in ct["cells"][:3]
      )
      body_bits.append(f"<div style='display:flex;gap:24px;margin-top:24px'>{chtml}</div>")

    if ct.get("pillars"):
      cols_h = "".join(
          f"<div style='flex:1;padding:20px 0;border-top:2px solid {line_hx}'>"
          f"<div style='font-size:15px;color:{acc_hx};margin-bottom:6px'>{esc(p.get('kicker'))}</div>"
          f"<h3 style='font-size:25px;margin:0 0 12px'>{esc(p.get('title'))}</h3>"
          f"<p style='font-size:19px;line-height:1.58;color:{muted_hx}'>{esc(p.get('body'))}</p></div>"
          for p in ct["pillars"][:3]
      )
      body_bits.append(f"<div style='display:flex;gap:34px;margin-top:24px'>{cols_h}</div>")

    if ct.get("left_items") or ct.get("right_items"):
      li_l = "".join(f"<li style='margin:10px 0;font-size:19px'><strong>{esc(it.get('title'))}</strong> — {esc(it.get('desc'))}</li>" for it in (ct.get("left_items") or [])[:5])
      li_r = "".join(f"<li style='margin:10px 0;font-size:19px'><strong>{esc(it.get('title'))}</strong> — {esc(it.get('desc'))}</li>" for it in (ct.get("right_items") or [])[:5])
      body_bits.append(
          f"<div style='display:flex;gap:42px;margin-top:22px'>"
          f"<div style='flex:1;padding:24px;border-top:3px solid {line_hx}'><h3 style='font-size:24px;margin:0 0 12px'>{esc(ct.get('left_title','A'))}</h3><ul style='padding-left:20px'>{li_l}</ul></div>"
          f"<div style='flex:1;padding:24px;background:{surf_hx};border-top:3px solid {acc_hx}'><h3 style='font-size:24px;margin:0 0 12px;color:{acc_hx}'>{esc(ct.get('right_title','B'))}</h3><ul style='padding-left:20px'>{li_r}</ul></div>"
          f"</div>"
      )

    if ct.get("steps"):
      sthtml = "".join(
          f"<div style='flex:1;padding:20px 0;border-top:3px solid {acc_hx}'>"
          f"<div style='font-size:32px;font-weight:700;color:{acc_hx}'>{esc(st.get('num') or f'0{i+1}')}</div>"
          f"<h3 style='font-size:22px;margin:8px 0'>{esc(st.get('title'))}</h3>"
          f"<p style='font-size:17px;line-height:1.5;color:{muted_hx}'>{esc(st.get('body'))}</p></div>"
          for i, st in enumerate(ct["steps"][:5])
      )
      body_bits.append(f"<div style='display:flex;gap:24px;margin-top:28px'>{sthtml}</div>")

    if ct.get("quadrants"):
      qhtml = "".join(
          f"<div style='padding:22px;background:{surf_hx};border-left:4px solid {acc_hx}'>"
          f"<div style='font-size:15px;color:{acc_hx}'>{esc(q.get('tag'))}</div>"
          f"<h3 style='font-size:22px;margin:6px 0'>{esc(q.get('name'))}</h3>"
          f"<p style='font-size:17px;color:{muted_hx};line-height:1.5'>{esc(', '.join(str(x) for x in q['items']) if isinstance(q.get('items'), list) else q.get('items',''))}</p></div>"
          for q in ct["quadrants"][:4]
      )
      body_bits.append(f"<div style='display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-top:20px'>{qhtml}</div>")

    if ct.get("layers"):
      lhtml = "".join(
          f"<div style='display:flex;align-items:center;gap:24px;padding:16px 24px;border-bottom:1px solid {line_hx};background:{surf_hx}'>"
          f"<div style='width:220px;font-weight:700;font-size:20px;color:{acc_hx}'>{esc(ly.get('name'))}</div>"
          f"<div style='font-size:18px;color:{muted_hx}'>{esc(' · '.join(str(m) for m in (ly.get('modules') or [])))} {esc(ly.get('subtitle'))}</div></div>"
          for ly in ct["layers"][:5]
      )
      body_bits.append(f"<div style='display:flex;flex-direction:column;gap:8px;margin-top:20px'>{lhtml}</div>")

    if ct.get("nodes"):
      nhtml = "".join(
          f"<div style='flex:1;padding:18px;border-top:2px solid {acc_hx}'>"
          f"<h3 style='font-size:21px;margin:0 0 8px'>{esc(nd.get('title'))}</h3>"
          f"<p style='font-size:17px;color:{muted_hx};line-height:1.48'>{esc(nd.get('desc'))}</p></div>"
          for nd in ct["nodes"][:6]
      )
      body_bits.append(f"<div style='display:flex;gap:18px;margin-top:24px'>{nhtml}</div>")

    if ct.get("headers") and ct.get("rows"):
      th = "".join(f"<th style='text-align:left;padding:12px 14px;border-bottom:2px solid {ink_hx};font-size:18px'>{esc(h)}</th>" for h in ct["headers"])
      trs = "".join(
          "<tr>" + "".join(f"<td style='padding:12px 14px;border-bottom:1px solid {line_hx};font-size:17px;color:{ink_hx if ci==0 else muted_hx}'>{esc(v)}</td>" for ci, v in enumerate(row)) + "</tr>"
          for row in ct["rows"][:8]
      )
      body_bits.append(f"<table style='width:100%;border-collapse:collapse;margin-top:20px'><thead><tr>{th}</tr></thead><tbody>{trs}</tbody></table>")

    if ct.get("segments"):
      sghtml = "".join(
          f"<div style='display:flex;justify-content:space-between;padding:12px 0;border-bottom:1px solid {line_hx};font-size:20px'>"
          f"<span><strong>{esc(sg.get('name'))}</strong> <span style='color:{muted_hx}'>{esc(sg.get('desc'))}</span></span>"
          f"<span style='color:{acc_hx};font-weight:700'>{esc(sg.get('pct_text') or sg.get('value'))}</span></div>"
          for sg in ct["segments"][:6]
      )
      body_bits.append(f"<div style='margin-top:20px;max-width:1100px'>{sghtml}</div>")

    if ct.get("chart") and isinstance(ct["chart"], dict) and ct["chart"].get("items"):
      mx = max((float(x.get("value", 0) or 0) for x in ct["chart"]["items"]), default=1.0) or 1.0
      unit = str(ct["chart"].get("unit") or "")
      bhtml = "".join(
          f"<div style='display:flex;align-items:center;gap:18px;margin:12px 0'>"
          f"<div style='width:240px;font-size:19px'>{esc(it.get('label'))}</div>"
          f"<div style='flex:1;height:18px;background:{surf_hx}'><div style='height:100%;width:{min(100, max(2, float(it.get('value',0))/mx*100)):.1f}%;background:{acc_hx if it.get('highlight') else muted_hx}'></div></div>"
          f"<div style='width:110px;text-align:right;font-size:19px;font-weight:700'>{esc(it.get('value'))}{esc(unit)}</div></div>"
          for it in ct["chart"]["items"][:8]
      )
      body_bits.append(f"<div style='margin-top:20px;max-width:1360px'>{bhtml}</div>")

    if ct.get("takeaways"):
      tkhtml = "".join(
          f"<div style='display:flex;gap:22px;padding:16px 0;border-bottom:1px solid {line_hx}'>"
          f"<div style='font-size:32px;font-weight:700;color:{acc_hx};width:68px'>0{i+1}</div>"
          f"<div><div style='font-size:22px;font-weight:700'>{esc(tk.get('heading') or tk.get('title'))}</div>"
          f"<div style='font-size:18px;color:{muted_hx};margin-top:4px'>{esc(tk.get('body') or tk.get('desc'))}</div></div></div>"
          for i, tk in enumerate(ct["takeaways"][:4])
      )
      body_bits.append(f"<div style='margin-top:16px;max-width:1360px'>{tkhtml}</div>")

    if ct.get("points"):
      phtml = "".join(
          f"<div style='padding:12px 0;border-bottom:1px solid {line_hx}'><strong>{esc(pt.get('heading'))}</strong> "
          f"<span style='color:{muted_hx}'>{esc(pt.get('body'))}</span></div>"
          for pt in ct["points"][:5]
      )
      body_bits.append(f"<div style='margin-top:18px;font-size:20px;max-width:1280px'>{phtml}</div>")

    if ct.get("fans"):
      fhtml = "".join(
          f"<div style='flex:1;padding:24px;border-top:2px solid {acc_hx};background:{surf_hx};text-align:center;font-size:22px;font-weight:600'>{esc(f.get('label'))}</div>"
          for f in ct["fans"][:4]
      )
      body_bits.append(f"<div style='display:flex;gap:20px;margin-top:24px'>{fhtml}</div>")

    if ct.get("cards"):
      chtml = "".join(
          f"<div style='flex:1;padding:20px;background:{surf_hx};border-top:2px solid {acc_hx}'>"
          f"<div style='font-size:15px;color:{acc_hx}'>{esc(cd.get('tag'))}</div>"
          f"<h3 style='font-size:21px;margin:8px 0'>{esc(cd.get('title'))}</h3>"
          f"<p style='font-size:17px;line-height:1.5;color:{muted_hx}'>{esc(cd.get('body') or cd.get('desc'))}</p></div>"
          for cd in ct["cards"][:5]
      )
      body_bits.append(f"<div style='display:flex;gap:18px;margin-top:20px'>{chtml}</div>")

    if ct.get("stages"):
      shtml = "".join(
          f"<div style='flex:1;padding:20px;border-top:2px solid {line_hx};background:{surf_hx}'>"
          f"<div style='font-size:28px;font-weight:700;color:{acc_hx}'>{esc(st.get('dial_big'))}</div>"
          f"<div style='font-size:18px;margin:6px 0'>{esc(st.get('top_title'))}</div>"
          f"<div style='font-size:16px;color:{muted_hx}'>{esc(st.get('bottom_title'))}</div></div>"
          for st in ct["stages"][:6]
      )
      body_bits.append(f"<div style='display:flex;gap:16px;margin-top:24px'>{shtml}</div>")

    if ct.get("items") and isinstance(ct["items"], list):
      lis = "".join(
          f"<li style='margin:12px 0;font-size:21px;line-height:1.5'>"
          f"<strong>{esc(it.get('heading') or it.get('num') or it.get('period'))}</strong> "
          f"<span style='color:{muted_hx}'>{esc(it.get('body') or it.get('citation'))}</span></li>"
          for it in ct["items"][:14]
          if isinstance(it, dict)
      )
      if lis:
        body_bits.append(f"<ul style='padding-left:24px;margin-top:16px'>{lis}</ul>")

    if ct.get("insight_title") or ct.get("insight_body"):
      body_bits.append(
          f"<div style='margin-top:24px;padding-left:18px;border-left:4px solid {acc_hx};max-width:1280px'>"
          f"<strong style='font-size:22px'>{esc(ct.get('insight_title'))}</strong> "
          f"<span style='font-size:20px;color:{muted_hx}'>{esc(ct.get('insight_body'))}</span></div>"
      )
    if ct.get("cta_title") or ct.get("cta_body"):
      body_bits.append(
          f"<div style='margin-top:24px;padding:18px 24px;background:{surf_hx};border-left:4px solid {acc_hx};max-width:920px'>"
          f"<div style='font-size:22px;font-weight:700'>{esc(ct.get('cta_title'))}</div>"
          f"<div style='font-size:18px;color:{muted_hx};margin-top:4px'>{esc(ct.get('cta_body'))}</div></div>"
      )

    active_cls = " active" if idx == 0 else ""
    show_title = bool(title) and not ct.get("statement")
    cards_html.append(
        f"<section class='slide{active_cls}' data-mode='{mode}' style='padding:84px 96px;background:{bg_hx};color:{ink_hx}'>"
        f"<div style='font-size:16px;letter-spacing:2px;color:{acc_hx};margin-bottom:14px;text-transform:uppercase'>"
        f"{esc(eyebrow)}  ·  {idx+1:02d} / {len(slides):02d}</div>"
        + (f"<h1 style='font-size:52px;margin:0 0 20px;line-height:1.18'>{esc(title)}</h1>" if show_title else "")
        + f"{''.join(body_bits)}"
        f"<div style='position:absolute;left:96px;right:96px;bottom:44px;font-size:15px;color:{muted_hx};border-top:1px solid {line_hx};padding-top:12px'>"
        f"{esc(s.get('footnote',''))}</div></section>"
    )

  doc = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8"/><meta http-equiv="Content-Type" content="text/html; charset=utf-8"/><title>{esc(blueprint.get('deck_title','Presentation'))}</title>
<style>
html,body{{margin:0;width:100%;height:100%;overflow:hidden;background:#0a0d0c;font-family:"Noto Sans SC","Microsoft YaHei","PingFang SC","Hiragino Sans GB",system-ui,sans-serif}}
.vp{{position:fixed;inset:0;overflow:hidden}}
.stage{{position:absolute;left:0;top:0;width:1920px;height:1080px;transform-origin:0 0}}
.slide{{position:absolute;inset:0;box-sizing:border-box;visibility:hidden;opacity:0;transition:opacity .45s ease;pointer-events:none}}
.slide.active{{visibility:visible;opacity:1;pointer-events:auto}}
.nav{{position:fixed;right:24px;bottom:20px;z-index:20;display:flex;gap:10px}}
.nav button{{padding:8px 16px;border-radius:99px;border:1px solid rgba(255,255,255,.3);background:rgba(0,0,0,.6);color:#fff;cursor:pointer}}
</style></head>
<body><div class="vp" id="vp"><div class="stage" id="st">{''.join(cards_html)}</div></div>
<div class="nav"><button onclick="go(c-1)">←</button><button onclick="go(c+1)">→</button></div>
<script>
const st=document.getElementById('st'),vp=document.getElementById('vp'),sl=Array.from(document.querySelectorAll('.slide'));
let c=0;function fit(){{const s=Math.min(vp.clientWidth/1920,vp.clientHeight/1080);st.style.transform=`translate(${{(vp.clientWidth-1920*s)/2}}px,${{(vp.clientHeight-1080*s)/2}}px) scale(${{s}})`}}
window.addEventListener('resize',fit);fit();
function go(n){{if(n<0||n>=sl.length)return;sl[c].classList.remove('active');c=n;sl[c].classList.add('active')}}
window.addEventListener('keydown',e=>{{if(e.key==='ArrowRight'||e.key===' ')go(c+1);if(e.key==='ArrowLeft')go(c-1)}});
</script></body></html>"""
  out_html.parent.mkdir(parents=True, exist_ok=True)
  out_html.write_text(doc, encoding="utf-8")
  return str(out_html)
