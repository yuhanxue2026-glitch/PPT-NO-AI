# -*- coding: utf-8 -*-
"""Deterministic visual asset renderer, 12-archetype PPTX compiler, and HTML exporter for PPT — No AI."""

from __future__ import annotations

import hashlib
import html as html_lib
import io
import json
import math
import os
import random
import re
from pathlib import Path
from typing import Any

# Lazy-imported third-party packages so stdlib-only subcommands stay lightweight
PIL_OK = False
try:
  from PIL import Image, ImageDraw, ImageFilter, ImageFont
  PIL_OK = True
except ImportError:
  pass


PX_TO_EMU = 6350  # 1920 * 6350 = 12,192,000 EMU (13.333 in wide)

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


def normalize_register(reg_raw: str | None) -> tuple[str, bool]:
  """Return (canonical_register_id, is_recognized). Unrecognized values default safely to cn-course-general (serious=True)."""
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
  """Load effects_60.json as the SINGLE source of truth for stage pools, wps_safe, and serious_ok."""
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


def _clamp_text(text: Any, limit: int) -> str:
  """Collapse linebreaks/extra spaces cleanly and clamp within OOXML/slot char limits."""
  s = " ".join(str(text or "").split())
  if len(s) <= limit:
    return s
  return s[: max(0, limit - 3)].rstrip() + "..."


def resolve_effect_seed(
    blueprint: dict[str, Any],
    req_card: dict[str, Any] | None = None,
    cli_seed: int | None = None,
) -> tuple[int, str]:
  """Resolve effect/palette RNG seed: fresh true-random per run unless pinned via CLI --seed or blueprint effect_seed."""
  if cli_seed is not None:
    return int(cli_seed), "cli"
  for src in (req_card or {}, blueprint):
    if src.get("effect_seed") is not None:
      try:
        return int(src["effect_seed"]), "blueprint"
      except (TypeError, ValueError):
        return int(hashlib.md5(str(src["effect_seed"]).encode("utf-8")).hexdigest()[:8], 16), "blueprint"
  return random.SystemRandom().randint(100000, 999999999), "random"


def derive_deterministic_seed(blueprint: dict[str, Any], req_card: dict[str, Any] | None = None, cli_seed: int | None = None) -> int:
  """Backward-compatible wrapper returning only the integer seed."""
  return resolve_effect_seed(blueprint, req_card, cli_seed=cli_seed)[0]


def slide_narrative_stage(idx: int, total: int, arch: str) -> str:
  """Map a slide into one of 5 narrative stages: opening, setup, development, climax, ending."""
  if idx == 0 or arch == "cover_cutout":
    return "opening"
  if idx >= max(1, total - 2) or arch in ("gif_ending", "references_grid"):
    return "ending"
  if arch in ("fan_overview", "fan_chart_relay", "spotlight_steps", "wave_bridge", "timeline_sequence"):
    return "climax"
  if idx <= max(1, int(total * 0.3)):
    return "setup"
  return "development"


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
  """Single canonical effect resolver: picks diverse, non-repeating real effects per slide stage."""
  arch = sdata.get("archetype", "three_pillars")
  local_rng = rng if rng is not None else random.Random(resolve_effect_seed(blueprint, req_card)[0] + idx * 97)
  explicit = {str(x) for x in (sdata.get("effects") or []) if str(x) in EFFECTS_BY_ID}
  if explicit:
    base = explicit
  else:
    deck_explicit = {str(x) for x in (blueprint.get("effects") or (req_card or {}).get("selected_effects") or []) if str(x) in EFFECTS_BY_ID}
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


def choreograph_slide_effects(
    idx: int,
    total: int,
    arch: str,
    base_effs: set[str],
    rng: random.Random | None = None,
) -> set[str]:
  """Symmetrically guard bibliography and GIF finale slides while still varying clean border/finale styles."""
  if arch == "references_grid":
    kept = base_effs & {
        "12-progress-ribbon-sync", "10-museum-mat-frame", "15-gongbi-ruled-border",
        "43-morph-number-counter", "49-typewriter-char-reveal",
    }
    return kept or {"12-progress-ribbon-sync"}
  if arch == "gif_ending":
    allowed = base_effs & {
        "41-gif-luminous-finale", "59-rolling-credits-gif", "60-scroll-zoom-reveal",
        "02-cinematic-letterbox", "42-ink-calligraphy-seal", "46-ink-splash-expand",
    }
    if not (allowed & {"41-gif-luminous-finale", "59-rolling-credits-gif"}):
      local_rng = rng if rng is not None else random.Random(idx + total * 31)
      allowed.add(local_rng.choice(["41-gif-luminous-finale", "59-rolling-credits-gif"]))
    return allowed
  return set(base_effs)


def px(v: float) -> int:
  return int(round(v * PX_TO_EMU))


def hex_to_tuple(hx: str) -> tuple[int, int, int]:
  s = hx.strip().lstrip("#")
  return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def resolve_font_path(preferred_name: str = "") -> str | None:
  """Locate a clean CJK/Latin font file cross-platform without hardcoded user paths."""
  pref = preferred_name.lower()
  search_dirs: list[Path] = []
  if os.name == "nt":
    win_dir = Path(os.environ.get("WINDIR", r"C:\Windows"))
    search_dirs.append(win_dir / "Fonts")
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
      search_dirs.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
  elif os.uname().sysname == "Darwin":
    search_dirs.extend([Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library/Fonts"])
  else:
    search_dirs.extend([Path("/usr/share/fonts"), Path.home() / ".local/share/fonts"])

  # Bundled fonts folder if user adds TTF/OTF files to repo/fonts/
  repo_fonts = Path(__file__).resolve().parent.parent / "fonts"
  if repo_fonts.exists():
    search_dirs.insert(0, repo_fonts)

  candidates: list[tuple[int, str]] = []
  want_serif = any(k in pref for k in ("serif", "song", "kai", "ming", "wenkai", "zhimang", "mashanzheng"))
  font_priority = [
      ("zhimang", 1 if "zhimang" in pref else 20),
      ("mashanzheng", 1 if "mashanzheng" in pref else 22),
      ("wenkai", 2 if "wenkai" in pref else 18),
      ("smileysans", 2 if "smiley" in pref else 16),
      ("notoserifsc-bold", 4 if want_serif else 12),
      ("notoserifsc-semibold", 5 if want_serif else 12),
      ("notoserifsc", 6 if want_serif else 14),
      ("notosanssc-bold", 8),
      ("notosanssc-regular", 9),
      ("notosanssc", 10),
      ("stsong", 15 if want_serif else 30),
      ("simsun", 19 if want_serif else 32),
      ("msyhbd", 24),
      ("msyh", 25),
      ("pingfang", 12),
      ("hiragino", 16),
      ("wqy-zenhei", 18),
  ]

  for sdir in search_dirs:
    if not sdir.exists():
      continue
    try:
      for root, _, files in os.walk(sdir):
        for fn in files:
          low = fn.lower()
          if not low.endswith((".ttf", ".otf", ".ttc")):
            continue
          clean = low.replace(" ", "").replace("_", "")
          score = 99
          for key, sc in font_priority:
            if key in clean:
              score = min(score, sc)
          if score < 99:
            candidates.append((score, str(Path(root) / fn)))
    except OSError:
      continue

  if not candidates:
    return None
  candidates.sort(key=lambda x: x[0])
  return candidates[0][1]


def _load_pil_font(size_px: int, style_hint: str = ""):
  if not PIL_OK:
    return None
  fpath = resolve_font_path(style_hint)
  if fpath:
    try:
      return ImageFont.truetype(fpath, size=max(8, int(round(size_px))))
    except OSError:
      pass
  return ImageFont.load_default()


def has_truetype_cjk_font(style_hint: str = "") -> bool:
  return PIL_OK and (resolve_font_path(style_hint) is not None)


def autofit_font_pt(text: str, w_px: float, h_px: float, base_pt: float, ls: float = 1.38, font_hint: str = "", min_pt: float = 10.5) -> float:
  """Measure real glyph line-wrapping on our 1920x1080 (1pt=2px) grid and step pt down gently if tight."""
  s = str(text or "").strip()
  if not s or w_px <= 16 or h_px <= 12:
    return base_pt
  usable_w_px = max(12.0, w_px - 10.0)
  usable_h_px = max(12.0, (h_px - 6.0) * 0.88)
  pt = float(base_pt)
  floor = min(pt, max(9.5, min_pt))
  use_pil = has_truetype_cjk_font(font_hint)
  while pt > floor:
    px_size = pt * 2.0  # 1920 px == 960 pt -> 1 pt == 2 px
    total_lines = 0
    if use_pil:
      fnt = _load_pil_font(int(round(px_size)), font_hint)
      for para in s.split("\n"):
        if not para:
          total_lines += 1
          continue
        line_w = fnt.getlength(para)
        total_lines += max(1, math.ceil(line_w / usable_w_px))
    else:
      eff_units = max(1.0, usable_w_px / px_size)
      for para in s.split("\n"):
        u = sum(1.02 if ord(ch) > 127 else 0.56 for ch in para)
        total_lines += max(1, math.ceil(u / eff_units))
    needed_h_px = total_lines * px_size * max(1.05, ls * 0.96)
    if needed_h_px <= usable_h_px:
      break
    pt = round(pt - 0.5, 1)
  return pt


def resolve_and_downsample_image(
    raw_path: str | None,
    asset_dir: Path,
    bp_dir: Path | None = None,
    max_dim: int = 1600,
    quality: int = 85,
    stats_sink: list[dict[str, Any]] | None = None,
) -> str | None:
  """Resolve relative/absolute image path and downsample large (>1600px or >550KB) photos to prevent 100MB+ PPTX bloat."""
  if not raw_path:
    return None
  p = Path(raw_path)
  if not p.is_absolute() and bp_dir is not None:
    cand = (bp_dir / p).resolve()
    if cand.exists():
      p = cand
  if not p.exists():
    return None
  if p.suffix.lower() == ".gif" or not PIL_OK:
    return str(p)
  try:
    orig_bytes = p.stat().st_size
    with Image.open(p) as im:
      w0, h0 = im.size
      if max(w0, h0) <= max_dim and orig_bytes <= 560_000:
        return str(p)
      scale = min(1.0, max_dim / float(max(w0, h0)))
      nw, nh = max(1, int(round(w0 * scale))), max(1, int(round(h0 * scale)))
      has_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
      key = hashlib.md5(f"{p.resolve()}:{orig_bytes}:{max_dim}".encode("utf-8")).hexdigest()[:12]
      ext = ".png" if has_alpha else ".jpg"
      dest = asset_dir / f"opt_{key}{ext}"
      if not dest.exists():
        asset_dir.mkdir(parents=True, exist_ok=True)
        resized = im.resize((nw, nh), Image.Resampling.LANCZOS) if scale < 1.0 else im.copy()
        if has_alpha:
          resized.save(dest, format="PNG", optimize=True)
        else:
          resized.convert("RGB").save(dest, format="JPEG", quality=quality, optimize=True)
      if stats_sink is not None:
        stats_sink.append({
            "source": p.name,
            "orig_size": [w0, h0],
            "new_size": [nw, nh],
            "orig_kb": round(orig_bytes / 1024, 1),
            "new_kb": round(dest.stat().st_size / 1024, 1),
        })
      return str(dest)
  except Exception:
    return str(p)


def _cover_crop(img: Any, tw: int, th: int) -> Any:
  iw, ih = img.size
  src_ar = iw / max(1, ih)
  dst_ar = tw / max(1, th)
  if src_ar > dst_ar:
    nh = ih
    nw = int(round(nh * dst_ar))
    x0 = (iw - nw) // 2
    y0 = 0
  else:
    nw = iw
    nh = int(round(nw / dst_ar))
    x0 = 0
    y0 = (ih - nh) // 2
  cropped = img.crop((x0, y0, x0 + nw, y0 + nh))
  return cropped.resize((tw, th), Image.Resampling.LANCZOS)


_GRAIN_TILE_CACHE: Any = None


def _get_grain_tile():
  """Build & cache a seamless 256x256 analog film grain RGBA tile in pure Pillow."""
  global _GRAIN_TILE_CACHE
  if _GRAIN_TILE_CACHE is not None or not PIL_OK:
    return _GRAIN_TILE_CACHE
  rng = random.Random(2026)
  raw = bytearray(256 * 256 * 4)
  for i in range(0, len(raw), 4):
    v = rng.randint(-1, 2)
    if v == 1:
      raw[i : i + 4] = b"\xff\xff\xff\x0c"
    elif v == 2:
      raw[i : i + 4] = b"\x00\x00\x00\x0e"
    else:
      raw[i : i + 4] = b"\x00\x00\x00\x00"
  _GRAIN_TILE_CACHE = Image.frombytes("RGBA", (256, 256), bytes(raw))
  return _GRAIN_TILE_CACHE


def render_bg_atmosphere(
    image_path: str | None,
    out_path: Path,
    bg_hex: str,
    is_dark: bool,
    mesh_aura: bool = False,
    film_grain: bool = False,
    acc_hex: str = "",
    sec_hex: str = "",
    art_style: str = "",
    active_effects: set[str] | None = None,
) -> str:
  """Render veiled 1920x1080 background JPEG composing all active fine-art textures, gradients, washes & halos."""
  if not PIL_OK:
    return ""
  w, h = 1920, 1080
  effs = set(active_effects or ())
  if art_style:
    style_alias = {
        "xuan-paper": "04-xuan-paper-fiber", "ink-wash": "05-ink-wash-vignette",
        "watercolor": "14-watercolor-wash", "oil-canvas": "20-oil-canvas-weave",
        "impressionist": "08-impressionist-bokeh", "dunhuang-halo": "36-dunhuang-mineral-halo",
        "chiaroscuro": "37-chiaroscuro-spotlight",
    }
    if art_style in style_alias:
      effs.add(style_alias[art_style])
  if mesh_aura:
    effs.add("06-fluid-mesh-gradient")
  if film_grain:
    effs.add("13-film-noir-grain")

  r, g, b = hex_to_tuple(bg_hex)
  base = Image.new("RGBA", (w, h), (r, g, b, 255))
  if image_path and Path(image_path).exists():
    try:
      src = Image.open(image_path).convert("RGBA")
      fitted = _cover_crop(src, w, h)
      veil_alpha = 228 if is_dark else 218
      veil = Image.new("RGBA", (w, h), (r, g, b, veil_alpha))
      base = Image.alpha_composite(fitted, veil)
    except OSError:
      pass

  ar, ag, ab = hex_to_tuple(acc_hex) if acc_hex else (64, 128, 128)
  sr, sg, sb = hex_to_tuple(sec_hex) if sec_hex else (180, 130, 70)

  if "06-fluid-mesh-gradient" in effs:
    aura = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
    ad = ImageDraw.Draw(aura)
    al = 62 if is_dark else 46
    ad.ellipse((-120, -100, 440, 380), fill=(ar, ag, ab, al))
    ad.ellipse((540, 150, 1080, 620), fill=(sr, sg, sb, al))
    ad.ellipse((190, 250, 640, 640), fill=(ar, ag, ab, int(al * 0.65)))
    aura = aura.filter(ImageFilter.GaussianBlur(radius=82)).resize((w, h), Image.Resampling.BILINEAR)
    base = Image.alpha_composite(base, aura)

  if "27-duotone-palette-shift" in effs:
    duo = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
    dd = ImageDraw.Draw(duo)
    dd.polygon([(0, 0), (w // 2, 0), (0, h // 2)], fill=(ar, ag, ab, 42 if is_dark else 34))
    dd.polygon([(w // 2, 0), (w // 2, h // 2), (0, h // 2)], fill=(sr, sg, sb, 36 if is_dark else 28))
    duo = duo.filter(ImageFilter.GaussianBlur(radius=54)).resize((w, h), Image.Resampling.BILINEAR)
    base = Image.alpha_composite(base, duo)

  art = Image.new("RGBA", (w // 2, h // 2), (0, 0, 0, 0))
  dr = ImageDraw.Draw(art)
  need_blur = 0
  if "04-xuan-paper-fiber" in effs:
    rng_xp = random.Random(104)
    warm_tint = (232, 222, 198, 22 if not is_dark else 10)
    dr.rectangle((0, 0, w // 2, h // 2), fill=warm_tint)
    for _ in range(360):
      x0, y0 = rng_xp.randint(0, w // 2), rng_xp.randint(0, h // 2)
      dr.line([(x0, y0), (x0 + rng_xp.randint(16, 72), y0 + rng_xp.randint(-5, 5))], fill=(ar, ag, ab, 24), width=1)
  if "20-oil-canvas-weave" in effs:
    col_w = (255, 255, 255, 16) if is_dark else (80, 70, 55, 18)
    for x0 in range(0, w // 2, 9):
      dr.line([(x0, 0), (x0, h // 2)], fill=col_w, width=1)
    for y0 in range(0, h // 2, 9):
      dr.line([(0, y0), (w // 2, y0)], fill=col_w, width=1)
  if "05-ink-wash-vignette" in effs or "37-chiaroscuro-spotlight" in effs:
    ink_c = (8, 12, 10, 48) if not is_dark else (0, 0, 0, 88)
    dr.ellipse((-220, -160, 380, 280), fill=ink_c)
    dr.ellipse((600, 260, 1180, 700), fill=ink_c)
    if "37-chiaroscuro-spotlight" in effs:
      dr.ellipse((240, 80, 740, 460), fill=(sr, sg, sb, 44 if is_dark else 26))
    need_blur = max(need_blur, 68)
  if "33-moving-spotlight-veil" in effs:
    dr.polygon([(780, -40), (980, -40), (540, 580), (140, 580)], fill=(sr, sg, sb, 42 if is_dark else 28))
    need_blur = max(need_blur, 48)
  if "14-watercolor-wash" in effs or "08-impressionist-bokeh" in effs:
    rng_wc = random.Random(214 if "14-watercolor-wash" in effs else 108)
    cnt = 14 if "08-impressionist-bokeh" in effs else 9
    for idx_p in range(cnt):
      px0, py0, rad = rng_wc.randint(40, w // 2 - 40), rng_wc.randint(30, h // 2 - 30), rng_wc.randint(45, 175)
      col = (ar, ag, ab, 36 if is_dark else 30) if idx_p % 2 == 0 else (sr, sg, sb, 32 if is_dark else 26)
      dr.ellipse((px0 - rad, py0 - rad, px0 + rad, py0 + rad), fill=col, outline=(ar, ag, ab, 44) if "14-watercolor-wash" in effs else None, width=2)
    need_blur = max(need_blur, 38 if "08-impressionist-bokeh" in effs else 56)
  if "36-dunhuang-mineral-halo" in effs:
    hcx, hcy = int(w * 0.38), int(h * 0.25)
    for rr, ring_c in [(260, (ar, ag, ab, 44)), (200, (sr, sg, sb, 54)), (140, (217, 119, 6, 48))]:
      dr.ellipse((hcx - rr, hcy - rr, hcx + rr, hcy + rr), outline=ring_c, width=10)
    need_blur = max(need_blur, 34)
  if "45-double-exposure-silhouette" in effs:
    dr.ellipse((520, 40, 920, 440), fill=(ar, ag, ab, 46 if is_dark else 36))
    dr.ellipse((620, 110, 980, 470), fill=(sr, sg, sb, 42 if is_dark else 34))
    need_blur = max(need_blur, 28)

  if need_blur > 0:
    art = art.filter(ImageFilter.GaussianBlur(radius=need_blur))
  base = Image.alpha_composite(base, art.resize((w, h), Image.Resampling.BILINEAR))

  if "13-film-noir-grain" in effs or "04-xuan-paper-fiber" in effs:
    tile = _get_grain_tile()
    if tile is not None:
      grain = Image.new("RGBA", (w, h), (0, 0, 0, 0))
      for gx in range(0, w, 256):
        for gy in range(0, h, 256):
          grain.paste(tile, (gx, gy))
      base = Image.alpha_composite(base, grain)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  base.convert("RGB").save(out_path, "JPEG", quality=88)
  return str(out_path)


def render_art_title_png(text: str, out_path: Path, col_a: str, col_b: str, font_hint: str = "ZhiMangXing") -> str:
  """Render crisp 2x gradient PNG title; if no TrueType CJK font exists on OS, return '' to fall back to native editable textbox."""
  if not PIL_OK or not text.strip() or not has_truetype_cjk_font(font_hint):
    return ""
  font = _load_pil_font(112, font_hint)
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
    cr = int(c1[0] + (c2[0] - c1[0]) * t)
    cg = int(c1[1] + (c2[1] - c1[1]) * t)
    cb = int(c1[2] + (c2[2] - c1[2]) * t)
    gdraw.line([(x, 0), (x, h)], fill=(cr, cg, cb, 255))

  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  img.paste(grad, (0, 0), mask)
  bbox = img.getbbox()
  if bbox:
    pad = 12
    img = img.crop((max(0, bbox[0] - pad), max(0, bbox[1] - pad), min(w, bbox[2] + pad), min(h, bbox[3] + pad)))
  out_path.parent.mkdir(parents=True, exist_ok=True)
  img.save(out_path, "PNG")
  return str(out_path)


def render_spotlight_veil(out_path: Path, bg_hex: str, ring_hex: str) -> str:
  """Render soft feathered transparent circular spotlight hole inside dark veil."""
  if not PIL_OK:
    return ""
  w, h = 1920, 1080
  cx, cy, radius = w // 2, h // 2, 165
  r, g, b = hex_to_tuple(bg_hex)

  mask = Image.new("L", (w, h), 232)
  mdraw = ImageDraw.Draw(mask)
  mdraw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=0)
  mask = mask.filter(ImageFilter.GaussianBlur(radius=24))

  veil = Image.new("RGBA", (w, h), (r, g, b, 255))
  veil.putalpha(mask)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  veil.save(out_path, "PNG")
  return str(out_path)


def render_dual_curve_chart(chart: dict[str, Any], out_path: Path, tpl: dict[str, Any], dark: bool) -> str:
  """Render crisp 2x dark/light dual-series comparison trend curve PNG."""
  if not PIL_OK:
    return ""
  w, h = 1600, 820
  img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(img)

  ink = hex_to_tuple(tpl["ink_dark"] if dark else tpl["ink_light"])
  muted = hex_to_tuple(tpl["muted_dark"] if dark else tpl["muted_light"])
  acc = hex_to_tuple(tpl["accent_dark"] if dark else tpl["accent"])
  sec = hex_to_tuple(tpl["secondary_dark"] if dark else tpl["secondary"])
  grid_col = (ink[0], ink[1], ink[2], 34)

  f_k = _load_pil_font(28, tpl["font_body"])
  f_t = _load_pil_font(42, tpl["font_serif"])
  f_ax = _load_pil_font(26, "Consolas")
  f_lbl = _load_pil_font(28, tpl["font_body"])

  draw.text((10, 8), chart.get("kicker", ""), fill=acc + (255,), font=f_k)
  draw.text((10, 48), chart.get("title", ""), fill=ink + (255,), font=f_t)

  pL, pR, pT, pB = 100, 60, 145, 115
  pw, ph = w - pL - pR, h - pT - pB

  ser_a = [float(v) for v in chart.get("series_a", [10, 30, 60, 90])]
  ser_b = [float(v) for v in chart.get("series_b", [30, 32, 34, 35])]
  max_y = float(chart.get("max_y", max(max(ser_a, default=100), max(ser_b, default=100)) * 1.12)) or 100.0
  x_labels = chart.get("x_labels", [str(i + 1) for i in range(len(ser_a))])

  for k in range(5):
    yy = pT + ph * (k / 4.0)
    draw.line([(pL, yy), (w - pR, yy)], fill=grid_col, width=2)
    val = int(round(max_y * (1.0 - k / 4.0)))
    draw.text((8, yy - 14), str(val), fill=muted + (255,), font=f_ax)

  n = max(2, len(ser_a))
  pts_a = [(pL + pw * (i / (n - 1)), pT + ph - (ser_a[i] / max_y) * ph) for i in range(len(ser_a))]
  pts_b = [(pL + pw * (i / (n - 1)), pT + ph - (ser_b[i] / max_y) * ph) for i in range(min(len(ser_b), len(ser_a)))]

  for i, xl in enumerate(x_labels[:n]):
    xx = pL + pw * (i / max(1, n - 1))
    draw.text((xx - 28, pT + ph + 18), str(xl), fill=muted + (255,), font=f_ax)

  # Subtle translucent area fill under primary series
  if len(pts_a) >= 2:
    poly = pts_a + [(pts_a[-1][0], pT + ph), (pts_a[0][0], pT + ph)]
    fill_layer = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(fill_layer).polygon(poly, fill=acc + (38,))
    img = Image.alpha_composite(img, fill_layer)
    draw = ImageDraw.Draw(img)

  if len(pts_b) >= 2:
    for i in range(len(pts_b) - 1):
      x1, y1 = pts_b[i]
      x2, y2 = pts_b[i + 1]
      segs = 8
      for s in range(0, segs, 2):
        sx = x1 + (x2 - x1) * (s / segs)
        sy = y1 + (y2 - y1) * (s / segs)
        ex = x1 + (x2 - x1) * ((s + 1) / segs)
        ey = y1 + (y2 - y1) * ((s + 1) / segs)
        draw.line([(sx, sy), (ex, ey)], fill=muted + (210,), width=5)

  if len(pts_a) >= 2:
    draw.line(pts_a, fill=acc + (255,), width=8)
    for px0, py0 in pts_a:
      draw.ellipse((px0 - 7, py0 - 7, px0 + 7, py0 + 7), fill=acc + (255,))

  ci = float(chart.get("cross_idx", len(pts_a) // 2))
  i0 = min(len(pts_a) - 1, max(0, int(math.floor(ci))))
  i1 = min(len(pts_a) - 1, i0 + 1)
  fr = ci - i0
  cx = pts_a[i0][0] + (pts_a[i1][0] - pts_a[i0][0]) * fr
  cy = pts_a[i0][1] + (pts_a[i1][1] - pts_a[i0][1]) * fr
  draw.ellipse((cx - 24, cy - 24, cx + 24, cy + 24), fill=sec + (72,), outline=sec + (235,), width=3)
  draw.ellipse((cx - 9, cy - 9, cx + 9, cy + 9), fill=sec + (255,))
  hl = chart.get("highlight_label", "")
  if hl:
    draw.text((min(cx + 30, w - 320), max(cy - 48, pT + 6)), f"● {hl}", fill=sec + (255,), font=f_lbl)

  # Bottom legend
  ly = h - 46
  draw.rectangle((pL, ly + 10, pL + 42, ly + 18), fill=acc + (255,))
  draw.text((pL + 54, ly), chart.get("series_a_name", "主序列"), fill=ink + (255,), font=f_lbl)
  draw.line([(pL + 330, ly + 14), (pL + 372, ly + 14)], fill=muted + (255,), width=5)
  draw.text((pL + 384, ly), chart.get("series_b_name", "对比基准"), fill=muted + (255,), font=f_lbl)

  out_path.parent.mkdir(parents=True, exist_ok=True)
  img.save(out_path, "PNG")
  return str(out_path)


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
        gce = bytes([0x21, 0xF9, 0x04, raw_bytes[i + 3], delay_cs & 0xFF, 0x00, raw_bytes[i + 6], 0x00])
        out.write(gce)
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


def render_gif_ending(content: dict[str, Any], out_path: Path, tpl: dict[str, Any], image_path: str | None = None) -> str:
  """Render a smooth 24-frame infinite-loop GIF89a ending slide."""
  if not PIL_OK:
    return ""
  w, h, n_frames = 720, 405, 24
  bg_c = hex_to_tuple(tpl["bg_dark"])
  acc = hex_to_tuple(tpl["accent_dark"])
  sec = hex_to_tuple(tpl["secondary_dark"])
  ink = hex_to_tuple(tpl["ink_dark"])
  muted = hex_to_tuple(tpl["muted_dark"])

  base_photo = None
  if image_path and Path(image_path).exists():
    try:
      base_photo = _cover_crop(Image.open(image_path).convert("RGBA"), int(w * 1.1), int(h * 1.1))
    except OSError:
      base_photo = None

  f_eye = _load_pil_font(15, tpl["font_body"])
  f_hero = _load_pil_font(78, tpl["font_title"])
  f_sub = _load_pil_font(28, tpl["font_serif"])
  f_foot = _load_pil_font(14, tpl["font_body"])

  rng = random.Random(2026)
  motes = [
      (rng.uniform(0, w), rng.uniform(0, h), rng.uniform(1.2, 2.8), rng.uniform(0.6, 1.3), rng.uniform(0, 6.28), rng.random() > 0.45)
      for _ in range(26)
  ]

  frames: list[Any] = []
  for f in range(n_frames):
    t = f / float(n_frames)
    if base_photo is not None:
      zoom = 1.0 + 0.04 * (0.5 - 0.5 * math.cos(t * math.pi * 2))
      zw, zh = int(w * zoom), int(h * zoom)
      ox = (base_photo.width - zw) // 2
      oy = (base_photo.height - zh) // 2
      bg_crop = base_photo.crop((ox, oy, ox + zw, oy + zh)).resize((w, h), Image.Resampling.BILINEAR)
      veil = Image.new("RGBA", (w, h), (bg_c[0], bg_c[1], bg_c[2], 212))
      frame = Image.alpha_composite(bg_crop, veil)
    else:
      frame = Image.new("RGBA", (w, h), bg_c + (255,))

    draw = ImageDraw.Draw(frame)
    for mx, my0, mr, mspd, mph, is_gold in motes:
      yy = (my0 - t * h * 0.4 * mspd) % h
      xx = mx + math.sin(t * 6.283 + mph) * 9
      al = int(80 + 125 * (0.5 + 0.5 * math.sin(t * 6.283 + mph)))
      mc = (sec if is_gold else acc) + (al,)
      draw.ellipse((xx - mr, yy - mr, xx + mr, yy + mr), fill=mc)

    # Sweeping curve + moving beacon
    pts = []
    for k in range(25):
      u = k / 24.0
      cx = 56 + u * (w - 112)
      cy = 330 - (u ** 1.8) * 100 + math.sin(u * 6.28 - t * 6.28) * 4
      pts.append((cx, cy))
    draw.line(pts, fill=acc + (215,), width=3)
    bp = pts[int(t * 24) % 25]
    draw.ellipse((bp[0] - 10, bp[1] - 10, bp[0] + 10, bp[1] + 10), fill=sec + (95,))
    draw.ellipse((bp[0] - 4, bp[1] - 4, bp[0] + 4, bp[1] + 4), fill=(255, 245, 220, 255))

    draw.text((w // 2, 86), content.get("eyebrow", ""), fill=acc + (235,), font=f_eye, anchor="mm")
    draw.text((w // 2 + 2, 166), content.get("hero_title", ""), fill=(0, 0, 0, 150), font=f_hero, anchor="mm")
    draw.text((w // 2, 164), content.get("hero_title", ""), fill=sec + (255,), font=f_hero, anchor="mm")
    draw.text((w // 2, 236), content.get("subtitle", ""), fill=ink + (245,), font=f_sub, anchor="mm")
    draw.text((w // 2, 366), content.get("footer_line", ""), fill=muted + (210,), font=f_foot, anchor="mm")
    frames.append(frame.convert("P", palette=Image.Palette.ADAPTIVE, colors=128))

  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=80, optimize=False)
  fixed = _patch_gif89a_loop(buf.getvalue(), delay_cs=8)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out_path.write_bytes(fixed)
  return str(out_path)


def render_wave_papercut_png(out_path: Path, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """51-layered-wave-papercut: 3 organic curved paper-cut wave layers with soft drop shadows along right margin."""
  if not PIL_OK:
    return ""
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)

  def _blend(a: tuple[int, int, int], b: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    return (int(a[0] + (b[0] - a[0]) * t), int(a[1] + (b[1] - a[1]) * t), int(a[2] + (b[2] - a[2]) * t))

  layers = [
      (0.70, 52, 0.25, _blend(bg_c, acc, 0.22 if is_dark else 0.16), 195),
      (0.79, 44, 1.35, _blend(bg_c, sec, 0.28 if is_dark else 0.20), 215),
      (0.87, 36, 2.40, _blend(bg_c, acc, 0.42 if is_dark else 0.30), 235),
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
    sh_pts = [(px_v - 10, py_v + 4) for px_v, py_v in pts]
    ImageDraw.Draw(sh).polygon(sh_pts, fill=(0, 0, 0, 72 if is_dark else 42))
    sh = sh.filter(ImageFilter.GaussianBlur(radius=9))
    canvas = Image.alpha_composite(canvas, sh)

    ly = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(ly).polygon(pts, fill=col + (al,))
    # Subtle highlight ridge on the curved paper edge
    edge_pts = pts[1:-1]
    ImageDraw.Draw(ly).line(edge_pts, fill=(255, 255, 255, 48 if is_dark else 95), width=2)
    canvas = Image.alpha_composite(canvas, ly)

  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_chinese_window_png(out_path: Path, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """53-chinese-lattice-window: Delicate multi-layer octagonal & quatrefoil lattice frame watermark."""
  if not PIL_OK:
    return ""
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(canvas)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  a_main = 62 if is_dark else 52
  a_sub = 38 if is_dark else 32

  # Subtle outer architectural lattice border
  draw.rectangle((26, 44, w - 26, h - 44), outline=acc + (a_main,), width=2)
  draw.rectangle((34, 52, w - 34, h - 52), outline=sec + (a_sub,), width=1)

  # Four-corner Chinese Hui-wen (key-fret) brackets
  for cx, cy, sx, sy in [(34, 52, 1, 1), (w - 34, 52, -1, 1), (34, h - 52, 1, -1), (w - 34, h - 52, -1, -1)]:
    pts = [
        (cx, cy + sy * 34),
        (cx + sx * 12, cy + sy * 34),
        (cx + sx * 12, cy + sy * 12),
        (cx + sx * 34, cy + sy * 12),
        (cx + sx * 34, cy),
    ]
    draw.line(pts, fill=acc + (a_main + 24,), width=2)

  # Right-side octagonal moon-window lattice watermark
  ocx, ocy, rad = w - 120, h // 2, 168
  for r_mul, col, al, wd in [(1.0, acc, a_main, 2), (0.86, sec, a_sub, 1), (0.62, acc, a_sub, 1)]:
    rr = rad * r_mul
    oct_pts = [
        (ocx + rr * math.cos(math.pi / 8 + k * math.pi / 4), ocy + rr * math.sin(math.pi / 8 + k * math.pi / 4))
        for k in range(8)
    ]
    draw.polygon(oct_pts, outline=col + (al,), width=wd)
  # Inner quatrefoil petals
  for k in range(4):
    ang = k * math.pi / 2
    px_c = ocx + math.cos(ang) * 44
    py_c = ocy + math.sin(ang) * 44
    draw.ellipse((px_c - 42, py_c - 42, px_c + 42, py_c + 42), outline=sec + (a_sub,), width=1)

  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_spotlight_beam_png(out_path: Path, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """57-letter-o-spotlight-beam: Glowing circular aperture casting a soft feathered triangular light cone."""
  if not PIL_OK:
    return ""
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  warm = (250, 204, 21) if is_dark else sec

  # Soft triangular light beam originating from top-right glowing O aperture
  ox, oy = 804, 102
  beam = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  bdraw = ImageDraw.Draw(beam)
  cone_outer = [(ox - 12, oy - 16), (ox + 16, oy + 14), (490, 520), (220, 310)]
  cone_inner = [(ox - 6, oy - 8), (ox + 8, oy + 6), (510, 470), (320, 320)]
  bdraw.polygon(cone_outer, fill=warm + (42 if is_dark else 26,))
  bdraw.polygon(cone_inner, fill=acc + (38 if is_dark else 22,))
  beam = beam.filter(ImageFilter.GaussianBlur(radius=22))
  canvas = Image.alpha_composite(canvas, beam)

  # Crisp glowing "O" ring beacon at top-right origin
  ring = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  rdraw = ImageDraw.Draw(ring)
  rdraw.ellipse((ox - 34, oy - 34, ox + 34, oy + 34), fill=warm + (46 if is_dark else 30,))
  ring = ring.filter(ImageFilter.GaussianBlur(radius=10))
  canvas = Image.alpha_composite(canvas, ring)

  cdraw = ImageDraw.Draw(canvas)
  cdraw.ellipse((ox - 20, oy - 20, ox + 20, oy + 20), outline=warm + (215 if is_dark else 185,), width=4)
  cdraw.ellipse((ox - 11, oy - 11, ox + 11, oy + 11), outline=(255, 252, 232, 180), width=2)

  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_brush_flourish_png(out_path: Path, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """03-brush-calligraphy-mask: Expressive swept Sumi brush flourish PNG behind hero/heading zone."""
  if not PIL_OK:
    return ""
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(canvas)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  pts = [(110 + k * 24, int(196 + math.sin(k * 0.25) * 18 - k * 1.4)) for k in range(30)]
  for off_y, wd, col in [(0, 26, acc + (42 if is_dark else 34)), (8, 12, sec + (52 if is_dark else 40))]:
    spts = [(x, y + off_y) for x, y in pts]
    draw.line(spts, fill=col, width=wd)
  canvas = canvas.filter(ImageFilter.GaussianBlur(radius=3))
  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_celadon_mountain_png(out_path: Path, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """09-celadon-mountain-ridge: Layered misty Song-style celadon mountain horizon along lower canvas."""
  if not PIL_OK:
    return ""
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  for base_y, amp, freq, phase, col, al in [
      (452, 46, 2.3, 0.2, sec, 34 if is_dark else 28),
      (472, 34, 3.1, 1.4, acc, 44 if is_dark else 36),
      (490, 24, 3.8, 2.6, acc, 58 if is_dark else 48),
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
  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_torn_paper_png(out_path: Path, bg_hex: str, acc_hex: str, is_dark: bool) -> str:
  """17-torn-paper-collage: Deckled torn Xuan-paper collage strip with cast shadow along right margin."""
  if not PIL_OK:
    return ""
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  rng = random.Random(117)
  bg = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  paper_c = (min(255, bg[0] + 18), min(255, bg[1] + 16), min(255, bg[2] + 10)) if not is_dark else acc
  pts = [(w, 0)]
  for k in range(36):
    pts.append((w * 0.86 + rng.randint(-12, 12), k * (h / 35.0)))
  pts.append((w, h))
  sh = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  ImageDraw.Draw(sh).polygon([(px0 - 7, py0 + 3) for px0, py0 in pts], fill=(0, 0, 0, 48 if is_dark else 28))
  canvas = Image.alpha_composite(canvas, sh.filter(ImageFilter.GaussianBlur(radius=5)))
  ly = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  ImageDraw.Draw(ly).polygon(pts, fill=paper_c + (54 if is_dark else 140,))
  ImageDraw.Draw(ly).line(pts[1:-1], fill=acc + (90,), width=2)
  canvas = Image.alpha_composite(canvas, ly)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_frosted_glass_png(out_path: Path, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """21-frosted-glassmorphism: Luminous diagonal refractive frosted-glass sheen in background."""
  if not PIL_OK:
    return ""
  w, h = 960, 540
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  sh = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  sd = ImageDraw.Draw(sh)
  sd.polygon([(620, 40), (920, 40), (760, 490), (460, 490)], fill=(255, 255, 255, 22 if is_dark else 75))
  sd.line([(620, 40), (920, 40)], fill=acc + (95,), width=2)
  sd.line([(460, 490), (760, 490)], fill=sec + (75,), width=2)
  canvas = Image.alpha_composite(canvas, sh.filter(ImageFilter.GaussianBlur(radius=12)))
  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_sculptural_numeral_png(out_path: Path, num_txt: str, acc_hex: str, is_dark: bool, font_hint: str) -> str:
  """28-text-subject-interweave: Large semi-transparent display numeral watermark creating depth behind cards."""
  if not PIL_OK:
    return ""
  w, h = 420, 280
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  acc = hex_to_tuple(acc_hex)
  fnt = _load_pil_font(220, font_hint)
  ImageDraw.Draw(canvas).text((w - 20, h // 2), num_txt, fill=acc + (30 if is_dark else 26,), font=fnt, anchor="rm")
  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_ink_splash_png(out_path: Path, acc_hex: str, is_dark: bool) -> str:
  """46-ink-splash-expand: Expressive Sumi ink burst & radial droplets at bottom-right margin."""
  if not PIL_OK:
    return ""
  w, h = 320, 240
  canvas = Image.new("RGBA", (w, h), (0, 0, 0, 0))
  draw = ImageDraw.Draw(canvas)
  col = hex_to_tuple(acc_hex) if is_dark else (28, 32, 30)
  rng = random.Random(146)
  cx, cy = 220, 155
  draw.ellipse((cx - 34, cy - 26, cx + 34, cy + 26), fill=col + (56,))
  for k in range(18):
    ang = k * (math.pi * 2 / 18) + rng.uniform(-0.15, 0.15)
    dist = rng.uniform(36, 118)
    rad = rng.uniform(3, 11)
    dx, dy = cx + math.cos(ang) * dist, cy + math.sin(ang) * dist * 0.72
    draw.ellipse((dx - rad, dy - rad, dx + rad, dy + rad), fill=col + (rng.randint(36, 82),))
  out_path.parent.mkdir(parents=True, exist_ok=True)
  canvas.save(out_path, "PNG")
  return str(out_path)


def render_cinnabar_seal_png(out_path: Path, glyph: str = "印", intaglio: bool = False) -> str:
  """25/42: Carved traditional vermilion cinnabar seal stamp PNG (relief or intaglio)."""
  if not PIL_OK:
    return ""
  sz = 128
  img = Image.new("RGBA", (sz, sz), (0, 0, 0, 0))
  d = ImageDraw.Draw(img)
  red = (185, 28, 28, 225)
  ivory = (252, 248, 242, 235)
  if intaglio:
    d.rounded_rectangle((8, 8, sz - 8, sz - 8), radius=14, fill=red)
    d.rounded_rectangle((16, 16, sz - 16, sz - 16), radius=10, outline=ivory, width=3)
    fnt = _load_pil_font(56, "Noto Serif SC")
    d.text((sz // 2, sz // 2), glyph[:2], fill=ivory, font=fnt, anchor="mm")
  else:
    d.rounded_rectangle((8, 8, sz - 8, sz - 8), radius=10, outline=red, width=6)
    d.rounded_rectangle((18, 18, sz - 18, sz - 18), radius=6, outline=red, width=2)
    fnt = _load_pil_font(52, "Noto Serif SC")
    d.text((sz // 2, sz // 2), glyph[:2], fill=red, font=fnt, anchor="mm")
  out_path.parent.mkdir(parents=True, exist_ok=True)
  img.save(out_path, "PNG")
  return str(out_path)


def render_floating_mist_gif(out_path: Path, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """52-floating-cloud-mist-gif: Lightweight 640x96 16-frame seamlessly drifting atmospheric mist GIF89a."""
  if not PIL_OK:
    return ""
  w, h, n_frames = 640, 96, 16
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  puff_col = (242, 246, 244) if is_dark else acc
  puff_sec = sec if is_dark else (255, 255, 255)

  puffs = [
      (40, 56, 118, 34, 1, puff_col, 34 if is_dark else 24),
      (210, 66, 148, 38, 1, puff_sec, 28 if is_dark else 26),
      (390, 58, 134, 34, 1, puff_col, 32 if is_dark else 22),
      (540, 68, 128, 36, 1, puff_sec, 26 if is_dark else 24),
      (120, 74, 108, 28, 2, puff_col, 24 if is_dark else 18),
      (470, 72, 114, 30, 2, puff_sec, 22 if is_dark else 18),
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
    mist = mist.filter(ImageFilter.GaussianBlur(radius=10))
    comp = Image.alpha_composite(base, mist).convert("RGB")
    frames.append(comp.convert("P", palette=Image.Palette.ADAPTIVE, colors=64))

  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=110, optimize=False)
  fixed = _patch_gif89a_loop(buf.getvalue(), delay_cs=11)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out_path.write_bytes(fixed)
  return str(out_path)


def render_sunburst_progress_gif(out_path: Path, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool, label: str = "") -> str:
  """55-sunburst-progress-gif: 360x360 (2x HiDPI) 16-frame 48-ray radial sweeping progress dial GIF89a."""
  if not PIL_OK:
    return ""
  sz, n_frames = 360, 16
  cx = cy = sz // 2
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  dim = (66, 76, 82) if is_dark else (206, 212, 214)
  f_lbl = _load_pil_font(44, "Consolas")

  frames: list[Any] = []
  n_rays = 48
  for f in range(n_frames):
    t = f / float(n_frames)
    head = int(t * n_rays)
    img = Image.new("RGBA", (sz, sz), bg_c + (255,))
    draw = ImageDraw.Draw(img)
    for k in range(n_rays):
      ang = -math.pi / 2 + (k / float(n_rays)) * math.pi * 2
      dist = (k - head) % n_rays
      if dist < 14:
        fade = 1.0 - dist / 14.0
        col = sec if dist < 4 else acc
        al = int(115 + 140 * fade)
        r_in, r_out, wd = 100, 156 + int(12 * fade), 6
      else:
        col, al, r_in, r_out, wd = dim, 120, 108, 148, 4
      x1 = cx + math.cos(ang) * r_in
      y1 = cy + math.sin(ang) * r_in
      x2 = cx + math.cos(ang) * r_out
      y2 = cy + math.sin(ang) * r_out
      draw.line([(x1, y1), (x2, y2)], fill=col + (al,), width=wd)
    draw.ellipse((cx - 84, cy - 84, cx + 84, cy + 84), outline=acc + (135,), width=4)
    if label:
      draw.text((cx, cy), label[:5], fill=(242, 246, 244, 235) if is_dark else acc + (245,), font=f_lbl, anchor="mm")
    frames.append(img.convert("RGB").convert("P", palette=Image.Palette.ADAPTIVE, colors=64))

  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=70, optimize=False)
  fixed = _patch_gif89a_loop(buf.getvalue(), delay_cs=7)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out_path.write_bytes(fixed)
  return str(out_path)


def render_curved_filmstrip_gif(out_path: Path, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """56-curved-filmstrip-gif: 840x168 (2x HiDPI) 16-frame curved-mask scrolling filmstrip GIF89a."""
  if not PIL_OK:
    return ""
  w, h, n_frames = 840, 168, 16
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  strip_bg = (22, 27, 31) if is_dark else (40, 46, 52)
  cell_w, gap = 144, 24
  period = cell_w + gap

  mask = Image.new("L", (w, h), 0)
  md = ImageDraw.Draw(mask)
  top_pts = [(x, 12 + int(16 * math.sin((x / float(w)) * math.pi))) for x in range(0, w + 1, 20)]
  bot_pts = [(x, h - 12 - int(16 * math.sin((x / float(w)) * math.pi))) for x in range(w, -1, -20)]
  md.polygon(top_pts + bot_pts, fill=255)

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
      sd.rectangle((fx, 32, fx + cell_w, h - 32), fill=(32, 38, 44, 255), outline=c1 + (165,), width=2)
      sd.polygon([(fx + 8, h - 36), (fx + 48, 68), (fx + 88, 96), (fx + 132, 56), (fx + cell_w - 8, h - 36)], fill=c1 + (92,))
      sd.ellipse((fx + 20, 44, fx + 44, 68), fill=c2 + (175,))
      sd.line([(fx + 16, h - 48), (fx + cell_w - 16, h - 48)], fill=(235, 240, 244, 110), width=2)

    out = Image.composite(strip, bg_im, mask).convert("RGB")
    frames.append(out.convert("P", palette=Image.Palette.ADAPTIVE, colors=64))

  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=75, optimize=False)
  fixed = _patch_gif89a_loop(buf.getvalue(), delay_cs=8)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out_path.write_bytes(fixed)
  return str(out_path)


def render_vinyl_spin_gif(out_path: Path, bg_hex: str, acc_hex: str, sec_hex: str, is_dark: bool) -> str:
  """58-rotating-vinyl-disc-gif: 360x360 (2x HiDPI) 16-frame seamlessly spinning vinyl/ring disc GIF89a."""
  if not PIL_OK:
    return ""
  sz, n_frames = 360, 16
  cx = cy = sz // 2
  bg_c = hex_to_tuple(bg_hex)
  acc = hex_to_tuple(acc_hex)
  sec = hex_to_tuple(sec_hex)
  disc_col = (24, 26, 30) if is_dark else (32, 35, 40)

  frames: list[Any] = []
  for f in range(n_frames):
    ang0 = (f / float(n_frames)) * math.pi * 2
    img = Image.new("RGBA", (sz, sz), bg_c + (255,))
    draw = ImageDraw.Draw(img)
    draw.ellipse((28, 28, sz - 28, sz - 28), fill=disc_col + (255,), outline=acc + (190,), width=4)
    for r in (132, 116, 100, 84):
      draw.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(88, 94, 102, 110), width=2)
    for offset_ang in (0.0, math.pi):
      a_deg = math.degrees(ang0 + offset_ang)
      draw.pieslice((36, 36, sz - 36, sz - 36), start=a_deg, end=a_deg + 24, fill=(255, 255, 255, 34))
    draw.ellipse((cx - 56, cy - 56, cx + 56, cy + 56), fill=acc + (245,), outline=sec + (255,), width=4)
    mx = cx + math.cos(ang0) * 36
    my = cy + math.sin(ang0) * 36
    draw.ellipse((mx - 8, my - 8, mx + 8, my + 8), fill=(255, 252, 240, 240))
    draw.ellipse((cx - 12, cy - 12, cx + 12, cy + 12), fill=bg_c + (255,))
    draw.line([(sz - 40, 44), (sz - 68, 136)], fill=sec + (210,), width=6)
    draw.ellipse((sz - 50, 34, sz - 30, 54), fill=sec + (240,))
    frames.append(img.convert("RGB").convert("P", palette=Image.Palette.ADAPTIVE, colors=64))

  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=75, optimize=False)
  fixed = _patch_gif89a_loop(buf.getvalue(), delay_cs=8)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out_path.write_bytes(fixed)
  return str(out_path)


def render_rolling_credits_gif(content: dict[str, Any], out_path: Path, tpl: dict[str, Any], group_members: list[str] | None = None) -> str:
  """59-rolling-credits-gif: 640x360 24-frame film-style smooth vertical rolling credits GIF89a."""
  if not PIL_OK:
    return ""
  w, h, n_frames = 640, 360, 24
  bg_c = hex_to_tuple(tpl["bg_dark"])
  acc = hex_to_tuple(tpl["accent_dark"])
  sec = hex_to_tuple(tpl["secondary_dark"])
  ink = hex_to_tuple(tpl["ink_dark"])
  muted = hex_to_tuple(tpl["muted_dark"])

  f_eye = _load_pil_font(14, tpl["font_body"])
  f_big = _load_pil_font(44, tpl["font_serif"])
  f_sub = _load_pil_font(20, tpl["font_serif"])
  f_item = _load_pil_font(16, tpl["font_body"])

  lines: list[tuple[str, Any, tuple[int, int, int]]] = [
      (content.get("eyebrow", "FINALE · 致谢与鸣谢"), f_eye, acc),
      (content.get("hero_title", "感谢聆听 · 敬请指正"), f_big, sec),
      (content.get("subtitle", ""), f_sub, ink),
      ("—  ·  —", f_eye, muted),
  ]
  extra_lines = list(content.get("credits_lines") or [])
  if not extra_lines and group_members:
    for m in group_members[:6]:
      if isinstance(m, dict):
        nm = str(m.get("name", "")).strip()
        rl = str(m.get("role", "")).strip()
        if nm:
          extra_lines.append(f"{nm} · {rl}" if rl else f"汇报成员 · {nm}")
      elif str(m).strip():
        extra_lines.append(f"汇报成员 · {str(m).strip()}")
  if not extra_lines:
    extra_lines = ["内容策划 · 核心研究组", "视觉编排 · PPT — No AI", "数据核验 · 公开权威公报"]
  for ln in extra_lines:
    lines.append((str(ln), f_item, ink))
  if content.get("footer_line"):
    lines.append((str(content["footer_line"]), f_eye, muted))

  # Render scrolling content strip once
  row_h = 44
  strip_h = max(h, len(lines) * row_h + 64)
  strip = Image.new("RGBA", (w, strip_h), (0, 0, 0, 0))
  sd = ImageDraw.Draw(strip)
  cy_cur = 36
  for txt, fnt, col in lines:
    if txt:
      sd.text((w // 2, cy_cur), txt[:34], fill=col + (245,), font=fnt, anchor="mm")
    cy_cur += row_h

  # Prebuild top/bottom cinematic fade bands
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
    # Subtle ambient frame border
    fdraw = ImageDraw.Draw(frame)
    fdraw.rectangle((22, 22, w - 22, h - 22), outline=acc + (70,), width=1)
    y_off = int(h * 0.22 - t * total_travel)
    frame.alpha_composite(strip, (0, y_off))
    # Wrap-around second pass for seamless loop
    frame.alpha_composite(strip, (0, y_off + total_travel))
    frame = Image.alpha_composite(frame, fade_band)
    frames.append(frame.convert("RGB").convert("P", palette=Image.Palette.ADAPTIVE, colors=96))

  buf = io.BytesIO()
  frames[0].save(buf, format="GIF", save_all=True, append_images=frames[1:], loop=0, duration=85, optimize=False)
  fixed = _patch_gif89a_loop(buf.getvalue(), delay_cs=9)
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out_path.write_bytes(fixed)
  return str(out_path)


def render_template_gallery(templates: list[dict[str, Any]], out_path: Path) -> str:
  """Render compact 7-column contact sheet showing all 70 parameterized palettes (40 base + 30 Global Atlas curated)."""
  if not PIL_OK:
    return ""
  cols = 7 if len(templates) > 40 else 5
  rows = math.ceil(len(templates) / cols)
  cw, ch, pad = 252, 110, 11
  w = cols * cw + (cols + 1) * pad
  h = 72 + rows * ch + (rows + 1) * pad
  img = Image.new("RGB", (w, h), (18, 22, 20))
  draw = ImageDraw.Draw(img)
  f_hdr = _load_pil_font(22, "Noto Sans SC")
  f_id = _load_pil_font(11.5, "Consolas")
  f_nm = _load_pil_font(14, "Noto Sans SC")
  f_tag = _load_pil_font(10.5, "Noto Sans SC")
  draw.text((pad, 20), f"PPT — No AI · {len(templates)} Parameterized Templates Gallery (40 Base + 30 World Art / Arch / Top 300 Curated)", fill=(241, 245, 243), font=f_hdr)

  fam_badges = {
      "world-paintings-master": ("名画", (146, 64, 14), (254, 243, 199)),
      "world-architecture-art": ("建筑", (15, 118, 110), (204, 251, 241)),
      "top300-enterprise-design": ("企业", (67, 56, 202), (224, 231, 255)),
  }
  for idx, t in enumerate(templates):
    c = idx % cols
    r = idx // cols
    x = pad + c * (cw + pad)
    y = 72 + pad + r * (ch + pad)
    is_d = t.get("default_theme") == "dark"
    bg = hex_to_tuple(t["bg_dark"] if is_d else t["bg_light"])
    ink = hex_to_tuple(t["ink_dark"] if is_d else t["ink_light"])
    acc = hex_to_tuple(t["accent_dark"] if is_d else t["accent"])
    sec = hex_to_tuple(t["secondary_dark"] if is_d else t["secondary"])
    draw.rectangle((x, y, x + cw, y + ch), fill=bg, outline=(90, 96, 94), width=1)
    draw.rectangle((x, y, x + cw, y + 6), fill=acc)
    draw.text((x + 11, y + 15), t["id"][:24], fill=acc, font=f_id)
    draw.text((x + 11, y + 38), t["name"][:14], fill=ink, font=f_nm)
    badge = fam_badges.get(t.get("family", ""))
    if badge:
      btxt, bbg, bfg = badge
      draw.rounded_rectangle((x + cw - 42, y + 74, x + cw - 10, y + 94), radius=4, fill=bbg)
      draw.text((x + cw - 26, y + 84), btxt, fill=bfg, font=f_tag, anchor="mm")
    # 4 swatch chips
    for si, sw in enumerate([bg, ink, acc, sec]):
      sx = x + 11 + si * 28
      draw.rectangle((sx, y + 74, sx + 22, y + 94), fill=sw, outline=(120, 120, 120))
  out_path.parent.mkdir(parents=True, exist_ok=True)
  img.save(out_path, "PNG")
  return str(out_path)


def render_effects_gallery(effects: list[dict[str, Any]], out_path: Path) -> str:
  """Render 6x10 showcase contact sheet for the 60 5-stage artistic, GIF & native motion effects."""
  if not PIL_OK:
    return ""
  cols = 6
  rows = math.ceil(len(effects) / cols)
  cw, ch, pad = 278, 108, 11
  w = cols * cw + (cols + 1) * pad
  h = 74 + rows * ch + (rows + 1) * pad
  img = Image.new("RGB", (w, h), (16, 19, 22))
  draw = ImageDraw.Draw(img)
  f_hdr = _load_pil_font(22, "Noto Sans SC")
  f_id = _load_pil_font(11.5, "Consolas")
  f_nm = _load_pil_font(15, "Noto Sans SC")
  f_sub = _load_pil_font(11, "Noto Sans SC")
  gif_cnt = sum(1 for e in effects if e.get("delivery") == "gif")
  nat_cnt = len(effects) - gif_cnt
  draw.text((pad, 22), f"PPT — No AI · {len(effects)} 5-Stage Effects Gallery ({nat_cnt} Native + {gif_cnt} GIF · Art Enhanced · 0 RGB)", fill=(242, 244, 243), font=f_hdr)

  stage_labels = {"opening": "① 开场", "setup": "② 铺垫", "development": "③ 展开", "climax": "④ 高潮", "ending": "⑤ 结尾"}
  for idx, e in enumerate(effects):
    col_i = idx % cols
    row_i = idx // cols
    x = pad + col_i * (cw + pad)
    y = 74 + pad + row_i * (ch + pad)
    acc = hex_to_tuple(e.get("accent", "#38BDF8"))
    is_gif = e.get("delivery") == "gif"
    draw.rectangle((x, y, x + cw, y + ch), fill=(24, 29, 34), outline=(52, 58, 66), width=1)
    draw.rectangle((x, y, x + 5, y + ch), fill=acc)
    # Delivery pill badge in top-right corner: [GIF] vs [原生]
    badge_bg = (180, 83, 9) if is_gif else (30, 58, 52)
    badge_fg = (254, 243, 199) if is_gif else (167, 243, 208)
    badge_txt = "GIF" if is_gif else "原生"
    draw.rounded_rectangle((x + cw - 46, y + 10, x + cw - 10, y + 29), radius=4, fill=badge_bg)
    draw.text((x + cw - 28, y + 19), badge_txt, fill=badge_fg, font=f_sub, anchor="mm")

    draw.text((x + 13, y + 12), f"#{int(e.get('num', idx + 1)):02d} {e.get('id', '')[:20]}", fill=acc, font=f_id)
    draw.text((x + 13, y + 36), str(e.get("name_zh", ""))[:13], fill=(244, 245, 244), font=f_nm)
    draw.text((x + 13, y + 63), str(e.get("name_en", ""))[:28], fill=(148, 156, 166), font=f_id)
    st_zh = stage_labels.get(e.get("stage", ""), e.get("stage", ""))
    tag_art = " · 绘画艺术" if e.get("painting") else ""
    draw.text((x + 13, y + 84), f"{st_zh}{tag_art}", fill=(182, 190, 198), font=f_sub)

  out_path.parent.mkdir(parents=True, exist_ok=True)
  img.save(out_path, "PNG")
  return str(out_path)


# ==========================================================
# Deterministic 12-Archetype PowerPoint Slide Compiler
# ==========================================================
def _render_slide_into(
    sl,
    idx: int,
    total: int,
    sdata: dict[str, Any],
    template: dict[str, Any],
    asset_dir: Path,
    is_wps: bool,
    credits: list[str] | None = None,
    active_effects: set[str] | None = None,
    editable_titles: bool = False,
    group_members: list[str] | None = None,
    transition_mode: str = "auto",
    transition_dur_ms: int | None = None,
    bp_dir: Path | None = None,
    downsample_stats: list[dict[str, Any]] | None = None,
    empty_image_slots: list[dict[str, Any]] | None = None,
    spotlight_standalone: bool = False,
    show_placeholder_label: bool = False,
    attribution_map: dict[str, str] | None = None,
) -> None:
  """Compile one blueprint slide dict deterministically into a python-pptx slide object."""
  from pptx.dml.color import RGBColor
  from pptx.enum.shapes import MSO_SHAPE
  from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
  from pptx.oxml import parse_xml
  from pptx.oxml.ns import nsdecls
  from pptx.util import Pt

  pg = idx + 1
  credits = credits or []
  effs = active_effects or set()

  def rgb(hx: str) -> RGBColor:
    return RGBColor(*hex_to_tuple(hx))

  def _clear_transitions(slide_obj):
    for tag in (
        "{http://schemas.openxmlformats.org/presentationml/2006/main}transition",
        "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent",
    ):
      for old in list(slide_obj._element.findall(tag)):
        slide_obj._element.remove(old)

  def _place_transition(slide_obj, node):
    clr = slide_obj._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}clrMapOvr")
    if clr is not None:
      clr.addnext(node)
    else:
      slide_obj._element.append(node)

  def set_std_transition(slide_obj, inner_xml: str, spd: str = "med"):
    _clear_transitions(slide_obj)
    dur_attr = f' xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" p14:dur="{int(transition_dur_ms)}"' if transition_dur_ms else ""
    xml_str = f'<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="{spd}"{dur_attr}>{inner_xml}</p:transition>'
    _place_transition(slide_obj, parse_xml(xml_str))

  def set_morph(slide_obj, dur_ms=800):
    _clear_transitions(slide_obj)
    eff_dur = int(transition_dur_ms or dur_ms)
    tmode = (transition_mode or "auto").lower()
    if tmode == "fade" or is_wps:
      set_std_transition(slide_obj, "<p:fade/>")
      return
    xml = (
        f'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        f'  <mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
        f'    <p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" spd="med" p14:dur="{eff_dur}"><p159:morph option="byObject"/></p:transition>'
        f'  </mc:Choice>'
        f'  <mc:Fallback><p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:fade/></p:transition></mc:Fallback>'
        f'</mc:AlternateContent>'
    )
    _place_transition(slide_obj, parse_xml(xml))

  def set_fade(slide_obj):
    if (transition_mode or "auto").lower() == "morph" and not is_wps:
      set_morph(slide_obj, 760)
      return
    set_std_transition(slide_obj, "<p:fade/>")

  def add_rect(slide_obj, x, y, w, h, fill=None, alpha=100, border=None, border_pt=1.2, rounded=False, name=None):
    shp = slide_obj.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    if rounded:
      shp.adjustments[0] = 0.45 if h <= 64 else 0.06
    if fill is not None:
      shp.fill.solid()
      shp.fill.fore_color.rgb = fill
      if alpha < 100:
        srgb = shp._element.spPr.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
        if srgb is not None:
          srgb.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{int(alpha * 1000)}"/>'))
    else:
      shp.fill.background()
    if border is not None:
      shp.line.color.rgb = border
      shp.line.width = Pt(border_pt)
    else:
      shp.line.fill.background()
    if name:
      shp.name = name
    return shp

  def add_gradient_fade_rect(slide_obj, x, y, w, h, hx: str, a_start: int = 86000, a_mid: int = 38000, name: str | None = None):
    """54-gradient-fade-veil: Schema-valid native OOXML horizontal gradient veil (opaque/tinted left -> transparent right)."""
    shp = slide_obj.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(hx)
    shp.line.fill.background()
    # Strip default theme <p:style> so PowerPoint never applies blue Accent1 fallback or drop-shadow
    style_el = shp._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
    if style_el is not None:
      shp._element.remove(style_el)
    clean_hex = hx.strip().lstrip("#").upper()
    spPr = shp._element.spPr
    grad_xml = (
        f'<a:gradFill {nsdecls("a")} flip="none" rotWithShape="1">'
        f'  <a:gsLst>'
        f'    <a:gs pos="0"><a:srgbClr val="{clean_hex}"><a:alpha val="{a_start}"/></a:srgbClr></a:gs>'
        f'    <a:gs pos="55000"><a:srgbClr val="{clean_hex}"><a:alpha val="{a_mid}"/></a:srgbClr></a:gs>'
        f'    <a:gs pos="100000"><a:srgbClr val="{clean_hex}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        f'  </a:gsLst>'
        f'  <a:lin ang="0" scaled="1"/>'
        f'</a:gradFill>'
    )
    grad_el = parse_xml(grad_xml)
    solid_el = spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")
    if solid_el is not None:
      solid_el.addprevious(grad_el)
      spPr.remove(solid_el)
    else:
      ln_el = spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}ln")
      if ln_el is not None:
        ln_el.addprevious(grad_el)
      else:
        spPr.append(grad_el)
    if name:
      shp.name = name
    return shp

  def add_tb(slide_obj, x, y, w, h, text, pt=15, col=None, font=None, bold=False, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, ls=1.38, name=None, autofit=True, min_pt=10.5):
    tb = slide_obj.shapes.add_textbox(px(x), px(y), px(w), px(h))
    if name:
      tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = px(4); tf.margin_right = px(4); tf.margin_top = px(2); tf.margin_bottom = px(2)
    fname = font or template["font_body"]
    eff_pt = autofit_font_pt(str(text), w, h, pt, ls=ls, font_hint=fname, min_pt=min_pt) if autofit else pt
    lines = str(text).split("\n")
    for li, ln in enumerate(lines):
      p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
      p.alignment = align
      p.line_spacing = ls
      r = p.add_run()
      r.text = ln
      r.font.name = fname
      r.font.size = Pt(eff_pt)
      r.font.bold = bold
      r.font.color.rgb = col or rgb(template["ink_light"])
      # Lock East-Asian (<a:ea>) and Complex-Script (<a:cs>) typefaces explicitly so
      # cross-platform editing or system switches never garble or reset Chinese fonts
      rPr = r._r.get_or_add_rPr()
      rPr.set("lang", "zh-CN")
      rPr.set("altLang", "en-US")
      latin_el = rPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}latin")
      ea_el = parse_xml(f'<a:ea {nsdecls("a")} typeface="{html_lib.escape(fname)}"/>')
      cs_el = parse_xml(f'<a:cs {nsdecls("a")} typeface="{html_lib.escape(fname)}"/>')
      if latin_el is not None:
        latin_el.addnext(cs_el)
        latin_el.addnext(ea_el)
      else:
        rPr.append(ea_el)
        rPr.append(cs_el)
    return tb

  def colors_for(is_d: bool) -> dict[str, Any]:
    return {
        "bg": rgb(template["bg_dark"] if is_d else template["bg_light"]),
        "bg_hx": template["bg_dark"] if is_d else template["bg_light"],
        "surf": rgb(template["surface_dark"] if is_d else template["surface_light"]),
        "ink": rgb(template["ink_dark"] if is_d else template["ink_light"]),
        "ink_hx": template["ink_dark"] if is_d else template["ink_light"],
        "muted": rgb(template["muted_dark"] if is_d else template["muted_light"]),
        "acc": rgb(template["accent_dark"] if is_d else template["accent"]),
        "acc_hx": template["accent_dark"] if is_d else template["accent"],
        "sec": rgb(template["secondary_dark"] if is_d else template["secondary"]),
        "sec_hx": template["secondary_dark"] if is_d else template["secondary"],
        "line": RGBColor(0x2B, 0x3A, 0x35) if is_d else RGBColor(0xD2, 0xDA, 0xD6),
    }

  def render_chrome(slide_obj, c: dict[str, Any], sec_txt: str, foot: str, bg_img: str | None, is_d: bool, draw_bg: bool = True):
    arch_cur = sdata.get("archetype", "three_pillars")
    if draw_bg:
      norm_bg = resolve_and_downsample_image(bg_img, asset_dir, bp_dir=bp_dir, stats_sink=downsample_stats) if bg_img else None
      bg_out = asset_dir / f"bg_{pg:02d}_{'d' if is_d else 'l'}.jpg"
      made_bg = render_bg_atmosphere(
          norm_bg,
          bg_out,
          c["bg_hx"],
          is_d,
          acc_hex=c["acc_hx"],
          sec_hex=c["sec_hx"],
          active_effects=effs,
      )
      if made_bg and Path(made_bg).exists():
        slide_obj.shapes.add_picture(made_bg, px(0), px(0), px(1920), px(1080))
      else:
        add_rect(slide_obj, 0, 0, 1920, 1080, fill=c["bg"])
      if "54-gradient-fade-veil" in effs:
        if bg_img and Path(bg_img).exists():
          add_gradient_fade_rect(slide_obj, 0, 80, 1260, 916, c["bg_hx"], a_start=86000, a_mid=38000, name="!!grad_fade_veil")
        else:
          add_gradient_fade_rect(slide_obj, 0, 80, 1260, 916, c["acc_hx"], a_start=11000, a_mid=3500, name="!!grad_fade_veil")
      bg_layers = [
          ("52-floating-cloud-mist-gif", lambda: render_floating_mist_gif(asset_dir / f"mist_{pg:02d}.gif", c["bg_hx"], c["acc_hx"], c["sec_hx"], is_d), (0, 884, 1920, 112), "!!cloud_mist_gif"),
          ("51-layered-wave-papercut", lambda: render_wave_papercut_png(asset_dir / f"wave_pc_{pg:02d}.png", c["bg_hx"], c["acc_hx"], c["sec_hx"], is_d), (0, 0, 1920, 1080), "!!wave_papercut"),
          ("53-chinese-lattice-window", lambda: render_chinese_window_png(asset_dir / f"lattice_{pg:02d}.png", c["acc_hx"], c["sec_hx"], is_d), (0, 0, 1920, 1080), "!!lattice_window"),
          ("57-letter-o-spotlight-beam", lambda: render_spotlight_beam_png(asset_dir / f"spotbeam_{pg:02d}.png", c["acc_hx"], c["sec_hx"], is_d), (0, 0, 1920, 1080), "!!spot_beam"),
          ("03-brush-calligraphy-mask", lambda: render_brush_flourish_png(asset_dir / f"brush_{pg:02d}.png", c["acc_hx"], c["sec_hx"], is_d), (0, 0, 1920, 1080), "!!brush_flourish"),
          ("17-torn-paper-collage", lambda: render_torn_paper_png(asset_dir / f"torn_{pg:02d}.png", c["bg_hx"], c["acc_hx"], is_d), (0, 0, 1920, 1080), "!!torn_paper"),
          ("21-frosted-glassmorphism", lambda: render_frosted_glass_png(asset_dir / f"glass_{pg:02d}.png", c["acc_hx"], c["sec_hx"], is_d), (0, 0, 1920, 1080), "!!frosted_glass"),
          ("28-text-subject-interweave", lambda: render_sculptural_numeral_png(asset_dir / f"num_{pg:02d}.png", f"{pg:02d}", c["acc_hx"], is_d, template["font_serif"]), (1440, 110, 420, 280), "!!interweave_num"),
          ("46-ink-splash-expand", lambda: render_ink_splash_png(asset_dir / f"splash_{pg:02d}.png", c["acc_hx"], is_d), (1560, 760, 320, 240), "!!ink_splash"),
      ]
      if arch_cur not in ("gif_ending", "references_grid"):
        bg_layers.append(("09-celadon-mountain-ridge", lambda: render_celadon_mountain_png(asset_dir / f"ridge_{pg:02d}.png", c["bg_hx"], c["acc_hx"], c["sec_hx"], is_d), (0, 0, 1920, 1080), "!!celadon_ridge"))
      for eid, builder, (lx, ly, lw, lh), lname in bg_layers:
        if eid in effs:
          out_art = builder()
          if out_art and Path(out_art).exists():
            pic_ly = slide_obj.shapes.add_picture(out_art, px(lx), px(ly), px(lw), px(lh))
            pic_ly.name = lname
    else:
      # Mask only top/bottom header & footer strips so full-bleed spotlight veils stay crisp inside 80..996
      add_rect(slide_obj, 0, 0, 1920, 80, fill=c["bg"])
      add_rect(slide_obj, 0, 996, 1920, 84, fill=c["bg"])
    dot = slide_obj.shapes.add_shape(MSO_SHAPE.OVAL, px(80), px(35), px(12), px(12))
    dot.fill.solid(); dot.fill.fore_color.rgb = c["acc"]; dot.line.fill.background()
    add_tb(slide_obj, 104, 18, 1340, 48, sec_txt, pt=12, col=c["muted"], valign=MSO_ANCHOR.MIDDLE)
    if "31-dark-light-toggle" in effs:
      add_rect(slide_obj, 1554, 29, 78, 26, fill=c["surf"], border=c["line"], border_pt=1.0, rounded=True, name="!!theme_toggle_track")
      knob = slide_obj.shapes.add_shape(MSO_SHAPE.OVAL, px(1599 if is_d else 1561), px(33), px(18), px(18))
      knob.fill.solid(); knob.fill.fore_color.rgb = c["acc"]; knob.line.fill.background(); knob.name = "!!theme_toggle_knob"
    add_tb(slide_obj, 1660, 18, 180, 48, f"{pg:02d} / {total:02d}", pt=12, col=c["muted"], font=template["font_mono"], bold=True, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE)
    add_rect(slide_obj, 80, 78, 1760, 1.5, fill=c["line"])
    ribbon_w = max(120, int(1760 * (pg / max(1, total)))) if "12-progress-ribbon-sync" in effs else 260
    add_rect(slide_obj, 80, 77, ribbon_w, 3, fill=c["acc"], name="!!progress_ribbon")
    if "12-progress-ribbon-sync" in effs:
      pdot = slide_obj.shapes.add_shape(MSO_SHAPE.OVAL, px(80 + ribbon_w - 6), px(73), px(12), px(12))
      pdot.fill.solid(); pdot.fill.fore_color.rgb = c["sec"]; pdot.line.fill.background(); pdot.name = "!!progress_ribbon_dot"
    add_rect(slide_obj, 80, 996, 1760, 1.5, fill=c["line"])
    add_tb(slide_obj, 80, 1006, 1760, 62, foot, pt=10.5, col=c["muted"], valign=MSO_ANCHOR.MIDDLE)

  def add_art_header(slide_obj, title_text: str, x: float, y: float, w: float, h: float, c: dict[str, Any]):
    if editable_titles:
      add_tb(slide_obj, x, y - 4, max(w, 600), max(h + 24, 138), title_text, pt=38, col=c["ink"], font=template["font_serif"], bold=True, valign=MSO_ANCHOR.MIDDLE)
      return
    png = render_art_title_png(title_text, asset_dir / f"art_{pg:02d}.png", c["ink_hx"], c["sec_hx"], template["font_title"])
    if png and Path(png).exists():
      im = Image.open(png)
      aspect = im.width / max(1, im.height)
      target_w = min(w, h * aspect)
      target_h = target_w / aspect
      pic = slide_obj.shapes.add_picture(png, px(x), px(y), px(target_w), px(target_h))
      cnv = pic._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
      if cnv is not None:
        cnv.set("descr", title_text)
    else:
      add_tb(slide_obj, x, y, w, h, title_text, pt=36, col=c["ink"], font=template["font_serif"], bold=True)

  def add_pic_or_placeholder(slide_obj, path: str | None, x: float, y: float, w: float, h: float, c: dict[str, Any], label: str = "", rot: float = 0.0, name: str | None = None, is_chart: bool = False):
    resolved = resolve_and_downsample_image(path, asset_dir, bp_dir=bp_dir, stats_sink=downsample_stats) if path else None
    if resolved and Path(resolved).exists():
      p = slide_obj.shapes.add_picture(resolved, px(x), px(y), px(w), px(h))
      if rot:
        p.rotation = rot
      if name:
        p.name = name
      attr_txt = (attribution_map or {}).get(str(path)) or (attribution_map or {}).get(Path(str(path)).name)
      if attr_txt or label:
        cnv = p._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
        if cnv is not None:
          raw_desc = f"{label} | {attr_txt}".strip(" |") if attr_txt else str(label)
          cnv.set("descr", _clamp_text(raw_desc, 255))
      return p
    if not is_chart and empty_image_slots is not None:
      empty_image_slots.append({"slide": pg, "archetype": sdata.get("archetype", ""), "slot": name or label or "image"})
    # Clean framed surface with NO ghost text bleeding under transparent cards (#20)
    box = add_rect(slide_obj, x, y, w, h, fill=c["surf"], border=c["line"], border_pt=1.2, name=name)
    if rot:
      box.rotation = rot
    # Subtle corner accent bar instead of intrusive placeholder caption
    if w >= 260 and h >= 180 and rot == 0.0:
      add_rect(slide_obj, x + 20, y + 20, 48, 4, fill=c["acc"], alpha=45)
    if label and show_placeholder_label:
      pad = 8 if w < 240 else 20
      lbl_pt = 11.0 if w < 240 else 14.5
      lbl_h = max(72, h - 16)
      lbl_tb = add_tb(slide_obj, x + pad, y + (h - lbl_h) / 2, w - pad * 2, lbl_h, label, pt=lbl_pt, col=c["muted"], font=template["font_serif"], bold=False, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
      if rot:
        lbl_tb.rotation = rot
    return box

  arch = sdata.get("archetype", "three_pillars")
  dark = (sdata.get("theme") or template.get("default_theme", "light")) == "dark"
  c = colors_for(dark)
  ct = sdata.get("content", {})

  speaker = sdata.get("speaker", "")
  notes = str(sdata.get("notes") or "")
  if speaker or notes:
    clean_notes = notes.strip()
    if clean_notes.startswith(("【主讲：", "主讲：")):
      sl.notes_slide.notes_text_frame.text = clean_notes
    else:
      sl.notes_slide.notes_text_frame.text = f"【主讲：{speaker or '汇报人'}】\n{notes}".strip()

  if arch == "cover_cutout":
    set_fade(sl)
    render_chrome(sl, c, sdata.get("section", "序章"), sdata.get("footnote", ""), ct.get("image_path"), dark)
    seal = ct.get("seal_text", "")
    if seal:
      add_rect(sl, 1716, 136, 74, 212, fill=None, border=c["acc"], border_pt=2.5)
      add_tb(sl, 1718, 144, 70, 196, "\n".join(list(seal[:4])), pt=16, col=c["acc"], font=template["font_serif"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.08)
    hero_png = "" if editable_titles else render_art_title_png(ct.get("hero_title", "主题汇报"), asset_dir / f"hero_{pg:02d}.png", c["ink_hx"], c["sec_hx"], template["font_title"])
    if hero_png and Path(hero_png).exists():
      im = Image.open(hero_png)
      ar = im.width / max(1, im.height)
      th = min(330.0, 1440.0 / ar)
      tw = th * ar
      hpic = sl.shapes.add_picture(hero_png, px((1920 - tw) / 2), px(250 + (330 - th) / 2), px(tw), px(th))
      hcnv = hpic._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
      if hcnv is not None:
        hcnv.set("descr", ct.get("hero_title", ""))
    else:
      add_tb(sl, 160, 250, 1600, 340, ct.get("hero_title", ""), pt=72, col=c["ink"], font=template["font_serif"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_tb(sl, 180, 682, 1560, 60, ct.get("eyebrow", ""), pt=14.5, col=c["acc"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_tb(sl, 120, 748, 1680, 114, ct.get("subtitle", ""), pt=30, col=c["ink"], font=template["font_serif"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    add_tb(sl, 200, 864, 1520, 66, ct.get("tagline", ""), pt=13.5, col=c["muted"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

  elif arch == "scroll_timeline":
    set_fade(sl)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), ct.get("image_path"), dark)
    add_art_header(sl, ct.get("art_title", ""), 88, 98, 400, 116, c)
    add_tb(sl, 514, 108, 1260, 56, ct.get("eyebrow", ""), pt=13, col=c["acc"], bold=True)
    add_tb(sl, 514, 158, 1280, 64, ct.get("subtitle", ""), pt=17, col=c["muted"])
    add_rect(sl, 130, 266, 1660, 636, fill=c["surf"], border=c["acc"], border_pt=2.5)
    add_rect(sl, 92, 240, 38, 688, fill=c["ink"], rounded=True)
    add_rect(sl, 1790, 240, 38, 688, fill=c["ink"], rounded=True)
    for k, it in enumerate(ct.get("items", [])[:3]):
      cx = 188 + k * 526
      if k > 0:
        add_rect(sl, cx - 30, 326, 1.5, 516, fill=c["line"])
      add_tb(sl, cx, 314, 468, 58, it.get("period", ""), pt=15, col=c["acc"], font=template["font_mono"], bold=True)
      add_tb(sl, cx, 374, 468, 152, it.get("heading", ""), pt=20, col=c["ink"], font=template["font_serif"], bold=True, ls=1.32)
      add_rect(sl, cx, 534, 76, 4, fill=c["sec"])
      add_tb(sl, cx, 558, 468, 320, it.get("body", ""), pt=14.5, col=c["muted"], ls=1.58)

  elif arch == "split_compare":
    set_fade(sl)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), None, dark)
    add_tb(sl, 96, 108, 720, 56, ct.get("eyebrow", ""), pt=13, col=c["acc"], bold=True)
    add_art_header(sl, ct.get("art_title", ""), 80, 154, 410, 118, c)
    add_tb(sl, 96, 282, 720, 186, ct.get("heading", ""), pt=25, col=c["ink"], font=template["font_serif"], bold=True, ls=1.32)
    add_tb(sl, 96, 474, 704, 170, ct.get("lead", ""), pt=15, col=c["muted"], ls=1.60)
    add_rect(sl, 96, 650, 696, 2, fill=c["line"])
    for k, kpi in enumerate(ct.get("kpis", [])[:2]):
      kx = 96 + k * 376
      add_tb(sl, kx, 666, 360, 128, f"{kpi.get('value', '')} {kpi.get('unit', '')}", pt=36, col=c["ink"], bold=True, valign=MSO_ANCHOR.MIDDLE)
      add_tb(sl, kx, 800, 360, 92, kpi.get("label", ""), pt=13.5, col=c["muted"], ls=1.45)
    add_pic_or_placeholder(sl, ct.get("image_after") or ct.get("image_path"), 846, 126, 1010, 780, c, ct.get("caption_after", "实拍对比视觉区"))
    if ct.get("caption_before"):
      add_rect(sl, 908, 842, 326, 50, fill=c["ink"], alpha=86, rounded=True)
      add_tb(sl, 908, 844, 326, 46, ct["caption_before"], pt=12, col=c["bg"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    if ct.get("caption_after"):
      add_rect(sl, 1366, 842, 434, 50, fill=c["acc"], alpha=92, rounded=True)
      add_tb(sl, 1366, 844, 434, 46, ct["caption_after"], pt=12, col=c["bg"], align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

  elif arch == "spotlight_steps":
    set_morph(sl, 760)
    c_dark = colors_for(True)
    add_rect(sl, 0, 0, 1920, 1080, fill=c_dark["bg"])
    add_pic_or_placeholder(sl, ct.get("image_path"), 0, 80, 1920, 916, c_dark, "全景底图")
    coords = [(165, 462, 480, 246), (716, 310, 596, 256), (1148, 636, 616, 240)]
    centers = [(405, 585), (1014, 438), (1456, 756)]
    for ci, card in enumerate(ct.get("cards", [])[:3]):
      cx0, cy0, cw0, ch0 = coords[ci]
      add_rect(sl, cx0, cy0, cw0, ch0, fill=c_dark["bg"], alpha=86, border=c_dark["line"], border_pt=1.0)
      add_rect(sl, cx0, cy0, 6, ch0, fill=(c_dark["sec"] if ci == 1 else c_dark["acc"]))
      add_tb(sl, cx0 + 28, cy0 + 16, cw0 - 52, 50, card.get("tag", ""), pt=12, col=c_dark["acc"], bold=True)
      add_tb(sl, cx0 + 28, cy0 + 60, cw0 - 52, 60, card.get("title", ""), pt=18, col=c_dark["ink"], font=template["font_serif"], bold=True)
      add_tb(sl, cx0 + 28, cy0 + 122, cw0 - 52, ch0 - 134, card.get("body", ""), pt=13.5, col=c_dark["muted"], ls=1.48)
    fidx = int(ct.get("focus_index", 0))
    # Prevent single-slide permanent dimming trap (#24): if standalone slide, show all cards lit unless explicitly spotlight_full=False with multi-slide sequence
    is_full = ct["spotlight_full"] if "spotlight_full" in ct else bool(spotlight_standalone)
    if not bool(is_full) and 0 <= fidx < 3:
      veil = render_spotlight_veil(asset_dir / "spot_veil.png", c_dark["bg_hx"], c_dark["acc_hx"])
      scx, scy = centers[fidx]
      if veil and Path(veil).exists():
        vp = sl.shapes.add_picture(veil, px(scx - 1920), px(scy - 1080), px(3840), px(2160))
        vp.name = "!!spot_veil"
      ring = sl.shapes.add_shape(MSO_SHAPE.OVAL, px(scx - 325), px(scy - 325), px(650), px(650))
      ring.fill.background(); ring.line.color.rgb = c_dark["acc"]; ring.line.width = Pt(3.0); ring.name = "!!spot_ring"
    render_chrome(sl, c_dark, sdata.get("section", ""), sdata.get("footnote", ""), None, True, draw_bg=False)
    add_tb(sl, 88, 96, 1280, 56, ct.get("eyebrow", ""), pt=12.5, col=c_dark["acc"], bold=True)
    add_art_header(sl, ct.get("art_title", ""), 72, 140, 390, 112, c_dark)

  elif arch == "wave_bridge":
    set_morph(sl, 820)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), ct.get("image_path"), dark)
    add_rect(sl, 1080, 80, 840, 916, fill=colors_for(not dark)["bg"], name="!!wave_bridge")
    cd = colors_for(not dark)
    add_tb(sl, 1140, 310, 680, 56, ct.get("right_eyebrow", ""), pt=13.5, col=cd["acc"], bold=True, align=PP_ALIGN.RIGHT)
    add_tb(sl, 1120, 368, 700, 146, ct.get("right_title", ""), pt=42, col=cd["ink"], font=template["font_serif"], bold=True, align=PP_ALIGN.RIGHT)
    add_tb(sl, 1140, 520, 680, 144, ct.get("right_body", ""), pt=15.5, col=cd["muted"], align=PP_ALIGN.RIGHT, ls=1.55)
    add_tb(sl, 96, 134, 760, 56, ct.get("left_eyebrow", ""), pt=13.5, col=c["acc"], bold=True)
    add_art_header(sl, ct.get("art_title", ""), 80, 182, 410, 118, c)
    add_tb(sl, 96, 330, 900, 176, ct.get("left_heading", ""), pt=23, col=c["ink"], font=template["font_serif"], bold=True, ls=1.38)
    add_tb(sl, 96, 518, 750, 232, ct.get("left_body", ""), pt=16, col=c["muted"], ls=1.65)
    add_rect(sl, 96, 760, 160, 4, fill=c["sec"])

  elif arch == "fan_overview":
    set_morph(sl, 820)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), ct.get("image_path"), dark)
    add_tb(sl, 96, 102, 1400, 56, ct.get("eyebrow", ""), pt=13.5, col=c["acc"], bold=True)
    add_art_header(sl, ct.get("art_title", ""), 76, 152, 1480, 120, c)
    add_tb(sl, 96, 286, 1280, 132, ct.get("lead", ""), pt=15, col=c["muted"], ls=1.52)
    slots = [(320, 496, 405, 348, -20.0), (618, 450, 405, 348, -7.0), (916, 450, 405, 348, 7.0), (1214, 496, 405, 348, 20.0)]
    for fi, fan in enumerate(ct.get("fans", [])[:4]):
      fx, fy, fw, fh, frot = slots[fi]
      add_pic_or_placeholder(sl, fan.get("image_path"), fx, fy, fw, fh, c, fan.get("label", ""), rot=frot, name=f"!!fan{fi+1}")

  elif arch == "fan_chart_relay":
    set_morph(sl, 820)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), None, dark)
    add_tb(sl, 88, 92, 1300, 54, ct.get("eyebrow", ""), pt=13, col=c["acc"], bold=True)
    add_tb(sl, 88, 138, 1740, 112, ct.get("title", ""), pt=28, col=c["ink"], font=template["font_serif"], bold=True)
    chart_png = render_dual_curve_chart(ct.get("chart", {}), asset_dir / f"chart_{pg:02d}.png", template, dark)
    add_pic_or_placeholder(sl, chart_png, 88, 256, 960, 472, c, "趋势对比图表", is_chart=True)
    active_i = int(ct.get("active_fan_index", 0))
    fans = ct.get("fans", [])
    tucks = [(96, 796, 204, 150, -16.0), (260, 808, 204, 150, -5.0), (424, 820, 204, 150, 6.0)]
    ti = 0
    for fi, fan in enumerate(fans[:4]):
      if fi != active_i and ti < 3:
        tx, ty, tw, th, tr = tucks[ti]
        add_pic_or_placeholder(sl, fan.get("image_path"), tx, ty, tw, th, c, fan.get("label", ""), rot=tr, name=f"!!fan{fi+1}")
        ti += 1
    if 0 <= active_i < len(fans):
      add_pic_or_placeholder(sl, fans[active_i].get("image_path"), 1176, 224, 576, 496, c, fans[active_i].get("label", ""), rot=0.0, name=f"!!fan{active_i+1}")
    add_rect(sl, 1106, 742, 718, 214, fill=c["surf"], alpha=90, border=c["line"], border_pt=1.2)
    add_rect(sl, 1106, 742, 6, 214, fill=c["acc"])
    add_tb(sl, 1140, 756, 658, 186, ct.get("takeaway", ""), pt=14, col=c["muted"], ls=1.58, valign=MSO_ANCHOR.MIDDLE)

  elif arch == "polaroid_stack":
    set_fade(sl)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), None, dark)
    add_art_header(sl, ct.get("art_title", ""), 84, 96, 450, 116, c)
    add_tb(sl, 560, 106, 1200, 54, ct.get("eyebrow", ""), pt=13, col=c["acc"], bold=True)
    add_tb(sl, 560, 154, 1200, 62, ct.get("subtitle", ""), pt=17, col=c["muted"])
    xs, ys, rots = [102, 442, 786, 1128, 1466], [282, 366, 274, 366, 280], [-2.5, 2.2, -2.0, 2.4, -2.4]
    for ci, card in enumerate(ct.get("cards", [])[:5]):
      cx0, cy0, rt = xs[ci], ys[ci], rots[ci]
      frm = add_rect(sl, cx0, cy0, 348, 488, fill=c["surf"], border=c["line"], border_pt=1.2)
      frm.rotation = rt
      add_pic_or_placeholder(sl, card.get("image_path"), cx0 + 14, cy0 + 16, 320, 190, c, card.get("title", ""), rot=rt)
      add_tb(sl, cx0 + 20, cy0 + 216, 308, 50, card.get("tag", ""), pt=11, col=c["acc"], bold=True)
      add_tb(sl, cx0 + 20, cy0 + 262, 308, 60, card.get("title", ""), pt=14.5, col=c["ink"], font=template["font_serif"], bold=True)
      add_tb(sl, cx0 + 20, cy0 + 324, 308, 154, card.get("desc", ""), pt=12, col=c["muted"], ls=1.52)

  elif arch == "three_pillars":
    set_fade(sl)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), None, dark)
    add_art_header(sl, ct.get("art_title", ""), 84, 96, 410, 118, c)
    add_tb(sl, 518, 106, 1200, 54, ct.get("eyebrow", ""), pt=13, col=c["acc"], bold=True)
    add_tb(sl, 518, 154, 1200, 62, ct.get("subtitle", ""), pt=17, col=c["muted"])
    for pi, pil in enumerate(ct.get("pillars", [])[:3]):
      cx = 92 + pi * 586
      topc = c["acc"] if pi == 0 else c["sec"]
      add_rect(sl, cx, 246, 560, 708, fill=c["surf"], border=c["line"], border_pt=1.2)
      add_rect(sl, cx, 246, 560, 7, fill=topc)
      add_tb(sl, cx + 36, 276, 488, 52, pil.get("kicker", ""), pt=12, col=topc, bold=True)
      add_tb(sl, cx + 32, 326, 496, 138, pil.get("title", ""), pt=16, col=c["ink"], font=template["font_serif"], bold=True, ls=1.38)
      add_rect(sl, cx + 36, 470, 68, 3, fill=topc)
      add_tb(sl, cx + 36, 496, 488, 376, pil.get("body", ""), pt=14.2, col=c["muted"], ls=1.62)
      add_tb(sl, cx + 36, 890, 240, 52, pil.get("footer_tag", ""), pt=12.5, col=c["ink"], font=template["font_serif"], bold=True)
      add_tb(sl, cx + 370, 890, 154, 52, f"0{pi + 1} / 03", pt=12.5, col=c["muted"], font=template["font_mono"], align=PP_ALIGN.RIGHT)

  elif arch == "timeline_sequence":
    set_fade(sl)
    render_chrome(sl, c, sdata.get("section", ""), sdata.get("footnote", ""), None, dark)
    add_art_header(sl, ct.get("art_title", ""), 80, 96, 410, 112, c)
    add_rect(sl, 616, 126, 584, 54, fill=c["acc"], rounded=True)
    add_tb(sl, 616, 126, 584, 54, ct.get("pill_title", ""), pt=12, col=c["bg"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    stages = ct.get("stages", [])[:6]
    labels = [st.get("chip_label", "") for st in stages]
    for si, st in enumerate(stages):
      pfx = f"p14_s{si}_"
      seq = [0]
      def nm() -> str:
        seq[0] += 1
        return f"{pfx}{seq[0]:02d}"
      add_rect(sl, 84, 224, 1116, 720, fill=c["surf"], border=c["line"], border_pt=1.0, name=nm())
      add_tb(sl, 122, 244, 1044, 62, st.get("badge", ""), pt=16, col=c["acc"], font=template["font_mono"], bold=True, name=nm())
      add_rect(sl, 122, 314, 1044, 1.5, fill=c["line"], name=nm())
      add_tb(sl, 122, 326, 600, 52, st.get("top_label", ""), pt=12, col=c["muted"], bold=True, name=nm())
      add_tb(sl, 122, 374, 1044, 66, st.get("top_title", ""), pt=17.5, col=c["ink"], font=template["font_serif"], bold=True, name=nm())
      add_tb(sl, 122, 442, 1044, 88, st.get("top_desc", ""), pt=14, col=c["muted"], ls=1.50, name=nm())
      add_rect(sl, 122, 536, 6, 192, fill=c["acc"], name=nm())
      add_tb(sl, 154, 534, 600, 52, st.get("bottom_label", ""), pt=12, col=c["acc"], bold=True, name=nm())
      add_tb(sl, 154, 582, 1012, 66, st.get("bottom_title", ""), pt=17.5, col=c["ink"], font=template["font_serif"], bold=True, name=nm())
      add_tb(sl, 154, 648, 1012, 96, st.get("bottom_desc", ""), pt=14, col=c["muted"], ls=1.50, name=nm())
      add_rect(sl, 122, 774, 1044, 6, fill=c["line"], rounded=True, name=nm())
      prog_w = max(46, int(1044 * ((si + 1) / max(1, len(stages)))))
      add_rect(sl, 122, 774, prog_w, 6, fill=c["acc"], rounded=True, name=nm())
      cx = 122
      cw_each = int((1044 - 14 * max(0, len(labels) - 1)) / max(1, len(labels)))
      for k, yl in enumerate(labels):
        act = (k == si)
        add_rect(sl, cx, 806, cw_each, 52, fill=(c["acc"] if act else c["bg"]), rounded=True, name=nm())
        add_tb(sl, cx, 806, cw_each, 52, yl, pt=11.5, col=(c["bg"] if act else c["muted"]), font=template["font_mono"], bold=act, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name=nm())
        cx += cw_each + 14
      add_rect(sl, 1304, 246, 520, 520, fill=c["surf"], border=c["line"], border_pt=2.5, rounded=False, name=nm())
      add_tb(sl, 1344, 314, 440, 54, "同频坐标", pt=14, col=c["muted"], align=PP_ALIGN.CENTER, name=nm())
      add_tb(sl, 1344, 378, 440, 188, st.get("dial_big", ""), pt=56, col=c["ink"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name=nm())
      add_tb(sl, 1344, 578, 440, 84, st.get("dial_sub", ""), pt=18, col=c["acc"], bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name=nm())

  elif arch == "gif_ending":
    set_fade(sl)
    c_dark = colors_for(True)
    add_rect(sl, 0, 0, 1920, 1080, fill=c_dark["bg"])
    if "59-rolling-credits-gif" in effs:
      gif_path = render_rolling_credits_gif(ct, asset_dir / f"credits_{pg:02d}.gif", template, group_members=group_members)
    else:
      gif_path = render_gif_ending(ct, asset_dir / f"ending_{pg:02d}.gif", template, ct.get("image_path"))
    if gif_path and Path(gif_path).exists():
      sl.shapes.add_picture(gif_path, px(0), px(0), px(1920), px(1080))
    else:
      add_tb(sl, 200, 420, 1520, 180, ct.get("hero_title", ""), pt=54, col=c_dark["sec"], align=PP_ALIGN.CENTER)

  else:  # references_grid
    set_fade(sl)
    render_chrome(sl, c, sdata.get("section", "参考文献"), sdata.get("footnote", ""), None, dark)
    add_tb(sl, 96, 98, 900, 52, ct.get("eyebrow", "学术规范 · 权威溯源"), pt=13, col=c["acc"], bold=True)
    add_tb(sl, 96, 140, 1600, 96, ct.get("title", "参考文献与官方数据公报"), pt=28, col=c["ink"], font=template["font_serif"], bold=True)
    add_rect(sl, 96, 238, 1728, 3, fill=c["acc"])
    items = []
    for raw_it in ct.get("items", []):
      items.append({"num": " ".join(str(raw_it.get("num", "")).split()), "citation": " ".join(str(raw_it.get("citation", "")).split())})
    if credits:
      clean_cr = [" ".join(str(cr).split()) for cr in credits if str(cr).strip()]
      if clean_cr:
        items.append({"num": "[图源]", "citation": _clamp_text("Image Credits: " + "; ".join(clean_cr), 110)})
    step_y = min(102, int(700 / max(1, len(items))))
    for ri, it in enumerate(items[:9]):
      ry = 250 + ri * step_y
      add_rect(sl, 96, ry + step_y - 6, 1728, 1, fill=c["line"])
      add_tb(sl, 96, ry + 4, 1728, step_y - 12, f"{it.get('num', '')}  {it.get('citation', '')}", pt=13 if len(items) <= 7 else 11.5, col=c["ink"], valign=MSO_ANCHOR.MIDDLE, ls=1.36)

  # Apply 5-stage gutter, frame, GIF & native motion overlays (all 60 effects mapped, zero text occlusion)
  if "01-curtain-doors-split" in effs and arch not in ("gif_ending", "references_grid"):
    for cx0, tx0 in [(0, 26), (1894, 1892)]:
      add_rect(sl, cx0, 0, 26, 1080, fill=c["ink"], alpha=28, name="!!curtain_drape")
      add_rect(sl, tx0, 80, 2, 916, fill=c["acc"], alpha=75)
  if "02-cinematic-letterbox" in effs:
    bar_col = RGBColor(0x06, 0x08, 0x07)
    add_rect(sl, 0, 0, 1920, 22, fill=bar_col, name="!!letterbox_top")
    add_rect(sl, 0, 1058, 1920, 22, fill=bar_col, name="!!letterbox_bot")
  if "07-gold-foil-filigree" in effs:
    gold = RGBColor(0xC5, 0x9B, 0x27)
    add_rect(sl, 58, 82, 1804, 912, fill=None, border=gold, border_pt=1.5, name="!!gold_filigree")
    add_rect(sl, 66, 90, 1788, 896, fill=None, border=gold, border_pt=0.7)
    for fx, fy in [(58, 82), (1852, 82), (58, 984), (1852, 984)]:
      dm = sl.shapes.add_shape(MSO_SHAPE.DIAMOND, px(fx - 4), px(fy - 4), px(16), px(16))
      dm.fill.solid(); dm.fill.fore_color.rgb = gold; dm.line.fill.background()
  if "10-museum-mat-frame" in effs:
    add_rect(sl, 0, 80, 38, 916, fill=c["surf"], alpha=85, name="!!museum_mat_l")
    add_rect(sl, 1882, 80, 38, 916, fill=c["surf"], alpha=85, name="!!museum_mat_r")
    add_rect(sl, 52, 84, 1816, 908, fill=None, border=c["line"], border_pt=2.2)
  if "11-infinite-canvas-pan" in effs and arch not in ("gif_ending", "references_grid"):
    for ky in (340, 480, 620):
      add_rect(sl, 1882, ky, 18, 4, fill=c["acc"], alpha=70)
      add_rect(sl, 1894, ky - 8, 4, 20, fill=c["sec"], alpha=70)
  if "15-gongbi-ruled-border" in effs:
    for hx, hy, sx, sy in [(64, 88, 1, 1), (1856, 88, -1, 1), (64, 986, 1, -1), (1856, 986, -1, -1)]:
      add_rect(sl, hx if sx > 0 else hx - 32, hy, 32, 2.5, fill=c["acc"])
      add_rect(sl, hx, hy if sy > 0 else hy - 32, 2.5, 32, fill=c["acc"])
    add_rect(sl, 64, 140, 1.5, 796, fill=c["line"])
    add_rect(sl, 1856, 140, 1.5, 796, fill=c["line"])
  if "16-scroll-marquee-reel" in effs and arch not in ("gif_ending", "references_grid"):
    for rx in (32, 1874):
      add_rect(sl, rx, 118, 14, 844, fill=c["ink"], alpha=72, rounded=True, name="!!scroll_reel_rod")
      add_rect(sl, rx - 3, 108, 20, 16, fill=c["acc"], rounded=True)
      add_rect(sl, rx - 3, 958, 20, 16, fill=c["acc"], rounded=True)
  if "18-bento-grid-mosaic" in effs and arch not in ("gif_ending", "references_grid"):
    for bx in (48, 1864):
      for by in (180, 380, 580, 780):
        add_rect(sl, bx, by, 8, 8, fill=c["acc"], alpha=55)
        add_rect(sl, bx + 2, by + 24, 4, 38, fill=c["line"], alpha=65)
  if "19-accordion-expand-panel" in effs and arch not in ("gif_ending", "references_grid"):
    for ai, ax in enumerate((1864, 1878, 1892)):
      add_rect(sl, ax, 140 + ai * 36, 12, 800 - ai * 72, fill=(c["acc"] if ai == 0 else c["sec"]), alpha=78 - ai * 18, rounded=True, name="!!accordion_spine")
  if "22-origami-panel-fold" in effs and arch not in ("gif_ending", "references_grid"):
    tri = sl.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, px(1846), px(82), px(58), px(58))
    tri.rotation = 180; tri.fill.solid(); tri.fill.fore_color.rgb = c["acc"]; tri.line.fill.background(); tri.name = "!!origami_fold"
  if "23-polaroid-scatter-deal" in effs and arch not in ("gif_ending", "references_grid"):
    for cx_m, cy_m, rot_m in [(44, 82, 0), (1842, 956, 180)]:
      tab = sl.shapes.add_shape(MSO_SHAPE.RIGHT_TRIANGLE, px(cx_m), px(cy_m), px(34), px(34))
      tab.rotation = rot_m; tab.fill.solid(); tab.fill.fore_color.rgb = c["sec"]; tab.line.fill.background()
  if "24-woodblock-print-frame" in effs:
    add_rect(sl, 56, 84, 1808, 908, fill=None, border=c["ink"], border_pt=2.8, name="!!woodblock_frame")
    add_rect(sl, 66, 94, 1788, 888, fill=None, border=c["acc"], border_pt=1.0)
  if "25-cinnabar-seal-accent" in effs and arch not in ("cover_cutout", "gif_ending"):
    seal_png = render_cinnabar_seal_png(asset_dir / f"seal25_{pg:02d}.png", glyph="雅鉴", intaglio=True)
    if seal_png and Path(seal_png).exists():
      sl.shapes.add_picture(seal_png, px(1798), px(926), px(58), px(58)).name = "!!cinnabar_seal"
  if "26-multi-layer-parallax" in effs and arch not in ("gif_ending", "references_grid"):
    add_rect(sl, 16, 160, 8, 520, fill=c["acc"], alpha=42)
    add_rect(sl, 30, 320, 5, 580, fill=c["sec"], alpha=62)
    add_rect(sl, 1888, 120, 6, 600, fill=c["sec"], alpha=48)
  if "29-color-crop-magnifier" in effs and arch not in ("cover_cutout", "gif_ending", "references_grid"):
    lp = sl.shapes.add_shape(MSO_SHAPE.OVAL, px(1816), px(910), px(48), px(48))
    lp.fill.background(); lp.line.color.rgb = c["acc"]; lp.line.width = Pt(2.6); lp.name = "!!magnifier_lens"
    add_rect(sl, 1854, 950, 22, 5, fill=c["sec"]).rotation = 45.0
  if "30-phone-screen-scroll" in effs and arch not in ("gif_ending", "references_grid"):
    add_rect(sl, 1884, 210, 8, 660, fill=c["line"], alpha=60, rounded=True)
    thumb_y = 210 + int(540 * ((pg - 1) / max(1, total - 1))) if total > 1 else 210
    add_rect(sl, 1882, thumb_y, 12, 120, fill=c["acc"], rounded=True, name="!!phone_scroll_thumb")
  if "32-fan-card-relay" in effs and arch not in ("gif_ending", "references_grid"):
    for ri_f, rsz in enumerate((92, 64)):
      arc_d = sl.shapes.add_shape(MSO_SHAPE.OVAL, px(1834 - rsz // 2), px(934 - rsz // 2), px(rsz), px(rsz))
      arc_d.fill.background(); arc_d.line.color.rgb = (c["acc"] if ri_f == 0 else c["sec"]); arc_d.line.width = Pt(1.4)
  if "34-camera-shutter-iris" in effs and arch not in ("gif_ending", "references_grid"):
    iris = sl.shapes.add_shape(MSO_SHAPE.OVAL, px(34), px(22), px(34), px(34))
    iris.fill.background(); iris.line.color.rgb = c["acc"]; iris.line.width = Pt(2.0); iris.name = "!!shutter_iris"
  if "35-trigger-stage-deduction" in effs and arch not in ("gif_ending", "references_grid"):
    add_rect(sl, 1590, 968, 220, 2, fill=c["line"])
    for ni in range(4):
      nd = sl.shapes.add_shape(MSO_SHAPE.OVAL, px(1590 + ni * 70), px(961), px(16), px(16))
      is_cur = (ni == min(3, int(round((pg - 1) / max(1, total - 1) * 3))))
      nd.fill.solid(); nd.fill.fore_color.rgb = (c["acc"] if is_cur else c["surf"])
      nd.line.color.rgb = c["acc"]; nd.line.width = Pt(1.5)
  if "38-bang-morph-pair" in effs:
    dm_m = sl.shapes.add_shape(MSO_SHAPE.DIAMOND, px(1498), px(33), px(18), px(18))
    dm_m.fill.solid(); dm_m.fill.fore_color.rgb = c["sec"]; dm_m.line.fill.background(); dm_m.name = "!!morph_beacon"
  if "39-zoom-into-detail" in effs and arch not in ("gif_ending", "references_grid"):
    for zx, zy, sx_z, sy_z in [(42, 82, 1, 1), (1878, 82, -1, 1), (42, 992, 1, -1), (1878, 992, -1, -1)]:
      add_rect(sl, zx if sx_z > 0 else zx - 42, zy, 42, 3.5, fill=c["sec"])
      add_rect(sl, zx, zy if sy_z > 0 else zy - 42, 3.5, 42, fill=c["sec"])
  if "40-3d-flip-card" in effs and arch not in ("gif_ending", "references_grid"):
    add_rect(sl, 76, 988, 1776, 7, fill=c["ink"], alpha=32)
    add_rect(sl, 1852, 94, 7, 901, fill=c["ink"], alpha=28)
  if "41-gif-luminous-finale" in effs and arch not in ("gif_ending",):
    arc_orb = sl.shapes.add_shape(MSO_SHAPE.OVAL, px(1776), px(934), px(22), px(22))
    arc_orb.fill.solid(); arc_orb.fill.fore_color.rgb = c["sec"]; arc_orb.line.fill.background()
  if "42-ink-calligraphy-seal" in effs and arch not in ("cover_cutout", "gif_ending"):
    seal42 = render_cinnabar_seal_png(asset_dir / f"seal42_{pg:02d}.png", glyph="传薪", intaglio=False)
    if seal42 and Path(seal42).exists():
      sl.shapes.add_picture(seal42, px(1736), px(926), px(58), px(58)).name = "!!calligraphy_seal"
    add_rect(sl, 1802, 922, 4, 64, fill=c["ink"], alpha=70)
  if "43-morph-number-counter" in effs and arch not in ("gif_ending",):
    for ci_n in range(5):
      add_rect(sl, 1650 + ci_n * 38, 976, 28, 8, fill=(c["acc"] if ci_n <= int(pg % 5) else c["line"]), rounded=True)
  if "44-3d-model-turntable" in effs and arch not in ("gif_ending", "references_grid"):
    orb_ring = sl.shapes.add_shape(MSO_SHAPE.OVAL, px(1778), px(942), px(82), px(34))
    orb_ring.fill.background(); orb_ring.line.color.rgb = c["acc"]; orb_ring.line.width = Pt(2.0); orb_ring.name = "!!turntable_ring"
  if "47-word-fragment-assemble" in effs and arch not in ("gif_ending",):
    for tx_a, ty_a, sz_a in [(1782, 930, 12), (1804, 944, 16), (1828, 928, 10), (1814, 966, 14)]:
      add_rect(sl, tx_a, ty_a, sz_a, sz_a, fill=c["sec"], alpha=72)
  if "48-video-in-text-knockout" in effs and arch not in ("gif_ending",):
    add_rect(sl, 80, 68, 440, 10, fill=c["sec"], alpha=42)
  if "49-typewriter-char-reveal" in effs and arch not in ("gif_ending",):
    add_rect(sl, 62, 27, 8, 28, fill=c["acc"], name="!!typewriter_cursor")
  if "50-hud-radar-scanline" in effs:
    for hx, hy, sx, sy in [(46, 86, 1, 1), (1874, 86, -1, 1), (46, 990, 1, -1), (1874, 990, -1, -1)]:
      add_rect(sl, hx if sx > 0 else hx - 30, hy, 30, 2.5, fill=c["acc"])
      add_rect(sl, hx, hy if sy > 0 else hy - 30, 2.5, 30, fill=c["acc"])
    for ry_h in range(200, 900, 140):
      add_rect(sl, 24, ry_h, 14, 1.5, fill=c["acc"], alpha=55)

  # Foreground-margin GIF badge overlays (placed strictly in open gutters -> 0 text occlusion)
  if "55-sunburst-progress-gif" in effs and arch not in ("cover_cutout", "spotlight_steps", "gif_ending", "references_grid"):
    pct_lbl = f"{int(round((pg / max(1, total)) * 100))}%"
    sb_gif = render_sunburst_progress_gif(asset_dir / f"sunburst_{pg:02d}.gif", c["bg_hx"], c["acc_hx"], c["sec_hx"], dark, label=pct_lbl)
    if sb_gif and Path(sb_gif).exists():
      if arch in ("split_compare", "wave_bridge"):
        sl.shapes.add_picture(sb_gif, px(710), px(96), px(96), px(96)).name = "!!sunburst_gif"
      else:
        sl.shapes.add_picture(sb_gif, px(1736), px(94), px(104), px(104)).name = "!!sunburst_gif"
  if "56-curved-filmstrip-gif" in effs and arch not in ("cover_cutout", "spotlight_steps", "gif_ending", "references_grid"):
    fs_gif = render_curved_filmstrip_gif(asset_dir / f"filmstrip_{pg:02d}.gif", c["bg_hx"], c["acc_hx"], c["sec_hx"], dark)
    if fs_gif and Path(fs_gif).exists():
      if arch == "three_pillars":
        sl.shapes.add_picture(fs_gif, px(1278), px(114), px(428), px(74)).name = "!!filmstrip_gif"
      elif arch == "timeline_sequence":
        sl.shapes.add_picture(fs_gif, px(1334), px(804), px(460), px(84)).name = "!!filmstrip_gif"
      elif arch == "fan_chart_relay":
        sl.shapes.add_picture(fs_gif, px(668), px(866), px(404), px(76)).name = "!!filmstrip_gif"
      else:
        sl.shapes.add_picture(fs_gif, px(1380), px(906), px(460), px(84)).name = "!!filmstrip_gif"
  if "58-rotating-vinyl-disc-gif" in effs and arch not in ("spotlight_steps", "gif_ending", "references_grid"):
    vn_gif = render_vinyl_spin_gif(asset_dir / f"vinyl_{pg:02d}.gif", c["bg_hx"], c["acc_hx"], c["sec_hx"], dark)
    if vn_gif and Path(vn_gif).exists():
      if arch == "timeline_sequence":
        sl.shapes.add_picture(vn_gif, px(1694), px(800), px(124), px(124)).name = "!!vinyl_gif"
      elif arch in ("three_pillars", "fan_chart_relay"):
        sl.shapes.add_picture(vn_gif, px(1732), px(94), px(106), px(106)).name = "!!vinyl_gif"
      elif arch == "split_compare":
        sl.shapes.add_picture(vn_gif, px(700), px(94), px(102), px(102)).name = "!!vinyl_gif"
      else:
        sl.shapes.add_picture(vn_gif, px(1716), px(862), px(124), px(124)).name = "!!vinyl_gif"

  # Native PowerPoint slide transitions driven dynamically by selected stage effects
  if (transition_mode or "auto").lower() in ("auto", "mixed") and not is_wps:
    morph_locked = arch in ("spotlight_steps", "fan_overview", "fan_chart_relay", "wave_bridge", "timeline_sequence")
    if "38-bang-morph-pair" in effs and not morph_locked and arch != "gif_ending":
      set_morph(sl, 780)
    elif "60-scroll-zoom-reveal" in effs and not morph_locked:
      set_std_transition(sl, '<p:zoom dir="in"/>')
    elif not morph_locked and arch != "gif_ending":
      if "01-curtain-doors-split" in effs:
        set_std_transition(sl, '<p:split orient="vert" inout="out"/>')
      elif "34-camera-shutter-iris" in effs:
        set_std_transition(sl, '<p:wheel spokes="8"/>')
      elif "22-origami-panel-fold" in effs:
        set_std_transition(sl, '<p:blinds dir="vert"/>')
      elif "11-infinite-canvas-pan" in effs:
        set_std_transition(sl, '<p:push dir="r"/>')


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
) -> dict[str, Any]:
  from pptx import Presentation

  prs = Presentation()
  prs.slide_width = px(1920)
  prs.slide_height = px(1080)
  blank = prs.slide_layouts[6]

  target_player = (req_card or {}).get("target_player") or blueprint.get("target_player") or "office"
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

  slides_data = blueprint.get("slides", [])
  total = len(slides_data)
  editable_titles = bool((req_card or {}).get("editable_titles") or blueprint.get("editable_titles"))
  group_members = list((req_card or {}).get("group_members") or blueprint.get("group_members") or [])
  seed_val, seed_source = resolve_effect_seed(blueprint, req_card, cli_seed=effect_seed)
  reg_raw = (req_card or {}).get("register") or blueprint.get("register")
  reg_id, reg_recognized = normalize_register(reg_raw)
  spot_count = sum(1 for s in slides_data if s.get("archetype") == "spotlight_steps")

  downsample_stats: list[dict[str, Any]] = []
  empty_image_slots: list[dict[str, Any]] = []
  slide_effects_log: list[dict[str, Any]] = []
  recent_effects: set[str] = set()

  for idx, sdata in enumerate(slides_data):
    sl = prs.slides.add_slide(blank)
    arch = sdata.get("archetype", "three_pillars")
    rng = random.Random(seed_val + idx * 97)
    effs = resolve_slide_effects(
        idx, total, sdata, blueprint, req_card,
        is_wps=is_wps, rng=rng, recent_effects=recent_effects,
    )
    recent_effects = set(effs)
    slide_edit = bool(sdata.get("editable_titles", editable_titles))
    slide_effects_log.append({
        "slide": idx + 1,
        "archetype": arch,
        "stage": slide_narrative_stage(idx, total, arch),
        "effects": sorted(effs),
    })
    _render_slide_into(
        sl, idx, total, sdata, template, asset_dir, is_wps,
        credits=(credits if idx == total - 1 else None),
        active_effects=effs,
        editable_titles=slide_edit,
        group_members=group_members,
        transition_mode=transition_mode,
        transition_dur_ms=transition_dur_ms,
        bp_dir=bp_dir,
        downsample_stats=downsample_stats,
        empty_image_slots=empty_image_slots,
        spotlight_standalone=(spot_count == 1),
        attribution_map=attribution_map,
    )

  # Embed provenance metadata in OOXML core_properties safely clamped to <= 255 chars (P0)
  prs.core_properties.category = _clamp_text(f"PPT-No-AI | {template['id']} | {reg_id}", 255)
  if credits:
    prs.core_properties.comments = _clamp_text("Image Credits: " + "; ".join(credits), 255)

  out_pptx.parent.mkdir(parents=True, exist_ok=True)
  prs.save(str(out_pptx))
  return {
      "output": str(out_pptx),
      "slide_count": total,
      "template": template["id"],
      "target_player": target_player,
      "best_player": "WPS Office / PowerPoint" if is_wps else "Microsoft PowerPoint 2019+/365 (Morph)",
      "register": reg_id,
      "register_recognized": reg_recognized,
      "effect_seed": seed_val,
      "seed_source": seed_source,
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
) -> dict[str, Any]:
  """Hot-patch slide_num (1-based) in-place inside an existing PPTX without disturbing remaining slides."""
  from pptx import Presentation

  prs = Presentation(str(pptx_path))
  slides_data = blueprint.get("slides", [])
  if slide_num < 1 or slide_num > len(prs.slides) or slide_num > len(slides_data):
    raise IndexError(f"Slide {slide_num} out of bounds (pptx={len(prs.slides)}, blueprint={len(slides_data)})")

  sl = prs.slides[slide_num - 1]
  spTree = sl.shapes._spTree
  for child in list(spTree):
    tag = child.tag.split("}")[-1]
    if tag not in ("nvGrpSpPr", "grpSpPr"):
      spTree.remove(child)

  target_player = (req_card or {}).get("target_player") or blueprint.get("target_player") or "office"
  is_wps = target_player.lower() == "wps"
  asset_dir = (workdir if workdir is not None else out_pptx.parent / ".ppt-no-ai") / "assets"
  asset_dir.mkdir(parents=True, exist_ok=True)

  sdata = slides_data[slide_num - 1]
  seed_val, seed_source = resolve_effect_seed(blueprint, req_card, cli_seed=effect_seed)
  rng = random.Random(seed_val + (slide_num - 1) * 97)
  effs = resolve_slide_effects(slide_num - 1, len(slides_data), sdata, blueprint, req_card, is_wps=is_wps, rng=rng)
  editable_titles = bool(sdata.get("editable_titles") or (req_card or {}).get("editable_titles") or blueprint.get("editable_titles"))
  group_members = list((req_card or {}).get("group_members") or blueprint.get("group_members") or [])
  spot_count = sum(1 for s in slides_data if s.get("archetype") == "spotlight_steps")
  _render_slide_into(
      sl, slide_num - 1, len(slides_data), sdata, template, asset_dir, is_wps,
      active_effects=effs,
      editable_titles=editable_titles,
      group_members=group_members,
      transition_mode=transition_mode,
      transition_dur_ms=transition_dur_ms,
      bp_dir=bp_dir,
      spotlight_standalone=(spot_count == 1),
  )
  prs.save(str(out_pptx))
  return {"patched_slide": slide_num, "output": str(out_pptx), "effect_seed": seed_val, "seed_source": seed_source, "effects": sorted(effs)}


def build_standalone_html(blueprint: dict[str, Any], template: dict[str, Any], out_html: Path) -> str:
  """Export a compact self-contained 1920x1080 keyboard-driven HTML presentation."""
  dark_def = template.get("default_theme", "light") == "dark"
  bg_l, ink_l, acc_l = template["bg_light"], template["ink_light"], template["accent"]
  bg_d, ink_d, acc_d = template["bg_dark"], template["ink_dark"], template["accent_dark"]
  slides = blueprint.get("slides", [])
  cards_html = []
  for idx, s in enumerate(slides):
    ct = s.get("content", {})
    is_d = (s.get("theme") or ("dark" if dark_def else "light")) == "dark"
    title = ct.get("hero_title") or ct.get("art_title") or ct.get("title") or ct.get("right_title") or s.get("section", "")
    body_bits = []
    if ct.get("subtitle") or ct.get("pill_title"):
      body_bits.append(f"<p style='font-size:30px;opacity:.9'>{html_lib.escape(str(ct.get('subtitle') or ct.get('pill_title')))}</p>")
    if ct.get("heading"):
      body_bits.append(f"<h2 style='font-size:36px;margin:0 0 18px'>{html_lib.escape(str(ct['heading']))}</h2>")
    if ct.get("lead") or ct.get("left_body"):
      body_bits.append(f"<p style='font-size:26px;line-height:1.65;max-width:1280px'>{html_lib.escape(str(ct.get('lead') or ct.get('left_body')))}</p>")
    if ct.get("takeaway"):
      body_bits.append(f"<p style='font-size:26px;line-height:1.65;max-width:1280px'>{html_lib.escape(str(ct['takeaway']))}</p>")
    if ct.get("kpis"):
      khtml = "".join(f"<div style='padding:20px 28px;border:1px solid rgba(128,128,128,.35);border-radius:10px'><div style='font-size:44px;font-weight:700'>{html_lib.escape(str(k.get('value','')))} {html_lib.escape(str(k.get('unit','')))}</div><div style='font-size:20px;opacity:.85'>{html_lib.escape(str(k.get('label','')))}</div></div>" for k in ct["kpis"][:4])
      body_bits.append(f"<div style='display:flex;gap:24px;margin-top:24px'>{khtml}</div>")
    if ct.get("fans"):
      fhtml = "".join(f"<div style='flex:1;padding:24px;border:1px solid currentColor;border-radius:10px;text-align:center;font-size:22px;font-weight:600'>{html_lib.escape(str(f.get('label','')))}</div>" for f in ct["fans"][:4])
      body_bits.append(f"<div style='display:flex;gap:20px;margin-top:24px'>{fhtml}</div>")
    if ct.get("cards"):
      chtml = "".join(f"<div style='flex:1;padding:20px;border:1px solid rgba(128,128,128,.4);border-radius:10px'><div style='font-size:16px;opacity:.75'>{html_lib.escape(str(cd.get('tag','')))}</div><h3 style='font-size:22px;margin:8px 0'>{html_lib.escape(str(cd.get('title','')))}</h3><p style='font-size:18px;line-height:1.5;opacity:.88'>{html_lib.escape(str(cd.get('body') or cd.get('desc') or ''))}</p></div>" for cd in ct["cards"][:5])
      body_bits.append(f"<div style='display:flex;gap:18px;margin-top:20px'>{chtml}</div>")
    if ct.get("stages"):
      shtml = "".join(f"<div style='flex:1;padding:20px;border:1px solid rgba(128,128,128,.4);border-radius:10px'><div style='font-size:28px;font-weight:700'>{html_lib.escape(str(st.get('dial_big','')))}</div><div style='font-size:18px;margin:6px 0'>{html_lib.escape(str(st.get('top_title','')))}</div><div style='font-size:16px;opacity:.85'>{html_lib.escape(str(st.get('bottom_title','')))}</div></div>" for st in ct["stages"][:6])
      body_bits.append(f"<div style='display:flex;gap:16px;margin-top:24px'>{shtml}</div>")
    if ct.get("items") and isinstance(ct["items"], list):
      lis = "".join(f"<li style='margin:14px 0;font-size:24px'><strong>{html_lib.escape(str(it.get('heading') or it.get('num') or ''))}</strong> {html_lib.escape(str(it.get('body') or it.get('citation') or ''))}</li>" for it in ct["items"][:9])
      body_bits.append(f"<ul style='padding-left:28px'>{lis}</ul>")
    if ct.get("pillars"):
      cols = "".join(f"<div style='flex:1;padding:28px;border:1px solid currentColor;border-radius:10px'><h3 style='font-size:26px;margin:0 0 12px'>{html_lib.escape(str(p.get('title','')))}</h3><p style='font-size:20px;line-height:1.55;opacity:.85'>{html_lib.escape(str(p.get('body','')))}</p></div>" for p in ct["pillars"][:3])
      body_bits.append(f"<div style='display:flex;gap:24px;margin-top:24px'>{cols}</div>")
    active_cls = " active" if idx == 0 else ""
    cards_html.append(
        f"<section class='slide{active_cls}' data-theme='{'dark' if is_d else 'light'}' style='padding:100px 100px;background:{bg_d if is_d else bg_l};color:{ink_d if is_d else ink_l}'>"
        f"<div style='font-size:20px;color:{acc_d if is_d else acc_l};margin-bottom:14px'>{html_lib.escape(str(s.get('section','')))} · {idx+1:02d}/{len(slides):02d}</div>"
        f"<h1 style='font-size:60px;margin:0 0 24px'>{html_lib.escape(str(title))}</h1>"
        f"{''.join(body_bits)}"
        f"<div style='position:absolute;left:100px;right:100px;bottom:48px;font-size:18px;opacity:.7;border-top:1px solid rgba(128,128,128,.3);padding-top:14px'>{html_lib.escape(str(s.get('footnote','')))}</div>"
        f"</section>"
    )

  doc = f"""<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="UTF-8"/><meta http-equiv="Content-Type" content="text/html; charset=utf-8"/><title>{html_lib.escape(blueprint.get('deck_title','Presentation'))}</title>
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
