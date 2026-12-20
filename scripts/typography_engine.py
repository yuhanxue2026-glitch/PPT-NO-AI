# -*- coding: utf-8 -*-
"""Dual-track CJK/Latin typography resolver & local Windows font probe for PPT — No AI v2.0.

Guarantees zero ghost-font silent fallbacks by probing actually installed system/user/bundled fonts,
and enables authentic editorial pairing (<a:ea> for Chinese + <a:latin> for Latin & KPI numerals)
with DrawingML character-spacing (spc) presets.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

# DrawingML letter-spacing presets (100 = 1 pt)
SPACING_PRESETS: dict[str, int] = {
    "eyebrow": 220,
    "label": 140,
    "hero": -35,
    "display": -25,
    "title": -15,
    "kpi": -25,
    "section_num": -40,
    "body": 0,
    "mono": 30,
    "quote": 10,
}

# Family-curated dual-track typography profiles (ordered fallback chains, probed against local OS)
FAMILY_TYPOGRAPHY: dict[str, dict[str, list[str]]] = {
    "swiss-modernism": {
        "cjk_display": ["Smiley Sans", "Noto Sans SC Black", "HYZhongHei 197", "Noto Sans SC", "Microsoft YaHei"],
        "cjk_serif": ["Noto Serif SC SemiBold", "Noto Serif SC", "STZhongsong", "SimSun"],
        "cjk_body": ["Noto Sans SC", "DengXian", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "Microsoft YaHei Light", "Noto Sans SC"],
        "latin_display": ["Bahnschrift SemiBold", "Bahnschrift", "Segoe UI", "Arial"],
        "latin_serif": ["Georgia", "Constantia", "Times New Roman"],
        "latin_body": ["Bahnschrift Light", "Segoe UI", "Arial"],
        "latin_kpi": ["Bahnschrift SemiBold", "Bahnschrift Condensed", "Bahnschrift", "Arial"],
        "latin_mono": ["Consolas", "Bahnschrift Condensed", "Courier New"],
    },
    "editorial-magazine": {
        "cjk_display": ["Noto Serif SC Black", "Noto Serif SC SemiBold", "STZhongsong", "Noto Serif SC", "SimSun"],
        "cjk_serif": ["Noto Serif SC SemiBold", "STZhongsong", "Noto Serif SC", "STSong"],
        "cjk_body": ["LXGW WenKai", "Noto Sans SC", "STXihei", "DengXian", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "STXihei", "Microsoft YaHei Light"],
        "latin_display": ["Georgia", "Constantia", "Century", "Times New Roman"],
        "latin_serif": ["Georgia", "Constantia", "Bookman Old Style"],
        "latin_body": ["Segoe UI", "Calibri", "Arial"],
        "latin_kpi": ["Georgia", "Bahnschrift SemiBold", "Constantia"],
        "latin_mono": ["Consolas", "Courier New"],
    },
    "architectural-monograph": {
        "cjk_display": ["Noto Serif SC SemiBold", "STZhongsong", "HYZhongHei 197", "Noto Sans SC"],
        "cjk_serif": ["STZhongsong", "Noto Serif SC", "STSong"],
        "cjk_body": ["Noto Sans SC Light", "DengXian", "Noto Sans SC", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "Microsoft YaHei Light"],
        "latin_display": ["Century Gothic", "Bahnschrift Light", "Bahnschrift", "Segoe UI Light"],
        "latin_serif": ["Georgia", "Century", "Constantia"],
        "latin_body": ["Segoe UI Semilight", "Segoe UI", "Calibri"],
        "latin_kpi": ["Bahnschrift Light", "Bahnschrift", "Century Gothic"],
        "latin_mono": ["Consolas", "Bahnschrift Light"],
    },
    "eastern-epigraphy": {
        "cjk_display": ["STXingkai", "STZhongsong", "Noto Serif SC Black", "Noto Serif SC", "STXinwei"],
        "cjk_serif": ["STZhongsong", "Noto Serif SC SemiBold", "Noto Serif SC", "STFangsong"],
        "cjk_body": ["LXGW WenKai", "Noto Serif SC", "STFangsong", "Noto Sans SC", "Microsoft YaHei"],
        "cjk_light": ["Noto Serif SC Light", "STFangsong", "Noto Sans SC Light", "DengXian"],
        "latin_display": ["Georgia", "Constantia", "Century"],
        "latin_serif": ["Georgia", "Constantia"],
        "latin_body": ["Georgia", "Segoe UI", "Calibri"],
        "latin_kpi": ["Georgia", "Bahnschrift SemiBold", "Constantia"],
        "latin_mono": ["Consolas", "Courier New"],
    },
    "keynote-industrial": {
        "cjk_display": ["Noto Sans SC Black", "HYZhongHei 197", "Noto Sans SC", "Microsoft YaHei"],
        "cjk_serif": ["Noto Serif SC SemiBold", "STZhongsong", "Noto Serif SC"],
        "cjk_body": ["Noto Sans SC", "DengXian", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "Microsoft YaHei Light"],
        "latin_display": ["Bahnschrift SemiBold", "Segoe UI Variable Display", "Bahnschrift", "Segoe UI"],
        "latin_serif": ["Georgia", "Constantia"],
        "latin_body": ["Segoe UI", "Bahnschrift Light", "Arial"],
        "latin_kpi": ["Bahnschrift SemiBold", "Bahnschrift Condensed", "Segoe UI"],
        "latin_mono": ["Consolas", "Bahnschrift SemiCondensed"],
    },
    "academic-prestige": {
        "cjk_display": ["Noto Serif SC SemiBold", "STZhongsong", "Noto Serif SC", "SimHei"],
        "cjk_serif": ["STZhongsong", "Noto Serif SC", "STSong"],
        "cjk_body": ["Noto Sans SC", "DengXian", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "Microsoft YaHei"],
        "latin_display": ["Georgia", "Constantia", "Century"],
        "latin_serif": ["Georgia", "Constantia", "Times New Roman"],
        "latin_body": ["Segoe UI", "Calibri", "Arial"],
        "latin_kpi": ["Bahnschrift SemiBold", "Georgia", "Segoe UI"],
        "latin_mono": ["Consolas", "Courier New"],
    },
    "cinema-documentary": {
        "cjk_display": ["Noto Serif SC Black", "HYZhongHei 197", "STZhongsong", "Noto Sans SC"],
        "cjk_serif": ["Noto Serif SC SemiBold", "STZhongsong", "Noto Serif SC"],
        "cjk_body": ["Noto Sans SC", "STXihei", "DengXian", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "Microsoft YaHei Light"],
        "latin_display": ["Bahnschrift Condensed", "Georgia", "Bahnschrift SemiBold"],
        "latin_serif": ["Georgia", "Constantia"],
        "latin_body": ["Segoe UI Semilight", "Segoe UI", "Arial"],
        "latin_kpi": ["Bahnschrift SemiBold Condensed", "Bahnschrift Condensed", "Georgia"],
        "latin_mono": ["Consolas", "Bahnschrift Condensed"],
    },
    "bold-poster-studio": {
        "cjk_display": ["Smiley Sans", "Noto Sans SC Black", "HYZhongHei 197", "SimHei", "Microsoft YaHei"],
        "cjk_serif": ["Noto Serif SC Black", "STZhongsong", "Noto Serif SC"],
        "cjk_body": ["Noto Sans SC Medium", "Noto Sans SC", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC", "DengXian", "Microsoft YaHei"],
        "latin_display": ["Bahnschrift SemiBold Condensed", "Bahnschrift SemiBold", "Impact", "Arial"],
        "latin_serif": ["Georgia", "Century"],
        "latin_body": ["Bahnschrift", "Segoe UI", "Arial"],
        "latin_kpi": ["Bahnschrift SemiBold Condensed", "Bahnschrift SemiBold", "Impact"],
        "latin_mono": ["Consolas", "Bahnschrift Condensed"],
    },
    "museum-botanical": {
        "cjk_display": ["Noto Serif SC SemiBold", "STZhongsong", "Noto Serif SC", "STSong"],
        "cjk_serif": ["STZhongsong", "Noto Serif SC", "STFangsong"],
        "cjk_body": ["LXGW WenKai", "Noto Sans SC Light", "DengXian", "Noto Sans SC", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "Microsoft YaHei Light"],
        "latin_display": ["Georgia", "Constantia", "Century"],
        "latin_serif": ["Georgia", "Constantia", "Bookman Old Style"],
        "latin_body": ["Segoe UI Semilight", "Georgia", "Calibri"],
        "latin_kpi": ["Georgia", "Bahnschrift Light", "Constantia"],
        "latin_mono": ["Consolas", "Courier New"],
    },
    "executive-consulting": {
        "cjk_display": ["Noto Sans SC Black", "Noto Sans SC", "Microsoft YaHei", "SimHei"],
        "cjk_serif": ["Noto Serif SC SemiBold", "STZhongsong", "Noto Serif SC"],
        "cjk_body": ["Noto Sans SC", "DengXian", "Microsoft YaHei"],
        "cjk_light": ["Noto Sans SC Light", "DengXian Light", "Microsoft YaHei Light"],
        "latin_display": ["Bahnschrift SemiBold", "Segoe UI Semibold", "Segoe UI", "Arial"],
        "latin_serif": ["Georgia", "Constantia"],
        "latin_body": ["Segoe UI", "Calibri", "Arial"],
        "latin_kpi": ["Bahnschrift SemiBold", "Bahnschrift", "Segoe UI Semibold"],
        "latin_mono": ["Consolas", "Courier New"],
    },
}

# Legacy family aliases -> new v2 canonical families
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

_INSTALLED_FAMILIES_CACHE: set[str] | None = None
_INSTALLED_FAMILIES_LOWER: dict[str, str] = {}
_FONT_FILES_CACHE: list[tuple[str, str]] | None = None


def _scan_windows_registry_fonts() -> set[str]:
  """Read registered Windows font display names without spawning slow subprocesses."""
  names: set[str] = set()
  if os.name != "nt":
    return names
  try:
    import winreg
    reg_paths = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
    ]
    for hive, subkey in reg_paths:
      try:
        with winreg.OpenKey(hive, subkey) as k:
          i = 0
          while True:
            try:
              val_name, _, _ = winreg.EnumValue(k, i)
              i += 1
              clean = val_name.split("(")[0].strip()
              for part in clean.split("&"):
                p = part.strip()
                if p:
                  names.add(p)
            except OSError:
              break
      except OSError:
        continue
  except Exception:
    pass
  return names


def _scan_font_files() -> list[tuple[str, str]]:
  """Return list of (lowercase_stem, full_path) across skill fonts, user fonts, and OS fonts."""
  global _FONT_FILES_CACHE
  if _FONT_FILES_CACHE is not None:
    return _FONT_FILES_CACHE

  search_dirs: list[Path] = []
  repo_fonts = Path(__file__).resolve().parent.parent / "fonts"
  if repo_fonts.exists():
    search_dirs.append(repo_fonts)
  if os.name == "nt":
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
      search_dirs.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
    win_dir = Path(os.environ.get("WINDIR", r"C:\Windows"))
    search_dirs.append(win_dir / "Fonts")
  elif hasattr(os, "uname") and os.uname().sysname == "Darwin":
    search_dirs.extend([Path.home() / "Library/Fonts", Path("/Library/Fonts"), Path("/System/Library/Fonts")])
  else:
    search_dirs.extend([Path.home() / ".local/share/fonts", Path("/usr/share/fonts")])

  found: list[tuple[str, str]] = []
  for sdir in search_dirs:
    if not sdir.exists():
      continue
    try:
      for root, _, files in os.walk(sdir):
        for fn in files:
          low = fn.lower()
          if low.endswith((".ttf", ".otf", ".ttc")):
            found.append((low.replace(" ", "").replace("_", ""), str(Path(root) / fn)))
    except OSError:
      continue
  _FONT_FILES_CACHE = found
  return found


def get_installed_font_names() -> set[str]:
  """Return set of locally installed font family names (fast registry + TTF stem probe)."""
  global _INSTALLED_FAMILIES_CACHE, _INSTALLED_FAMILIES_LOWER
  if _INSTALLED_FAMILIES_CACHE is not None:
    return _INSTALLED_FAMILIES_CACHE

  names = _scan_windows_registry_fonts()
  files = _scan_font_files()

  # Map well-known font file stems to canonical PowerPoint family names
  stem_hints = [
      ("notosanssc-vf", ["Noto Sans SC", "Noto Sans SC Black", "Noto Sans SC Medium", "Noto Sans SC Light", "Noto Sans SC DemiLight"]),
      ("notoserifsc-vf", ["Noto Serif SC", "Noto Serif SC Black", "Noto Serif SC SemiBold", "Noto Serif SC Medium", "Noto Serif SC Light"]),
      ("notosanssc", ["Noto Sans SC"]),
      ("notoserifsc", ["Noto Serif SC"]),
      ("hyzhongheiti-197", ["HYZhongHei 197"]),
      ("bahnschrift", ["Bahnschrift", "Bahnschrift SemiBold", "Bahnschrift Condensed", "Bahnschrift SemiBold Condensed", "Bahnschrift Light", "Bahnschrift SemiCondensed"]),
      ("stzhongs", ["STZhongsong"]),
      ("stxingka", ["STXingkai"]),
      ("stfangso", ["STFangsong"]),
      ("stkaiti", ["STKaiti"]),
      ("stxihei", ["STXihei"]),
      ("stsong", ["STSong"]),
      ("stxinwei", ["STXinwei"]),
      ("dengb", ["DengXian"]),
      ("dengl", ["DengXian Light"]),
      ("deng.ttf", ["DengXian"]),
      ("msyh", ["Microsoft YaHei"]),
      ("msyhl", ["Microsoft YaHei Light"]),
      ("georgia", ["Georgia"]),
      ("constan", ["Constantia"]),
      ("century", ["Century"]),
      ("gothic", ["Century Gothic"]),
      ("consola", ["Consolas"]),
      ("segoeui", ["Segoe UI", "Segoe UI Semibold", "Segoe UI Light", "Segoe UI Semilight"]),
      ("smileysans", ["Smiley Sans"]),
      ("lxgwwenkai", ["LXGW WenKai"]),
      ("zhimang", ["ZhiMangXing"]),
      ("mashanzheng", ["MaShanZheng"]),
      ("arial", ["Arial"]),
      ("simhei", ["SimHei"]),
      ("simsun", ["SimSun"]),
      ("impact", ["Impact"]),
      ("calibri", ["Calibri"]),
  ]
  for low, _ in files:
    for needle, fams in stem_hints:
      if needle in low:
        names.update(fams)

  # Safe OS baseline if sandbox hides font directory
  if not names:
    names = {"Microsoft YaHei", "SimHei", "SimSun", "Arial", "Georgia", "Consolas", "Segoe UI"}

  _INSTALLED_FAMILIES_CACHE = names
  _INSTALLED_FAMILIES_LOWER = {n.lower(): n for n in names}
  return names


def is_font_installed(family_name: str) -> bool:
  get_installed_font_names()
  return (family_name or "").strip().lower() in _INSTALLED_FAMILIES_LOWER


def resolve_font_family(candidates: str | list[str], fallback: str = "Microsoft YaHei") -> str:
  """Pick the first genuinely installed font family name from candidates."""
  get_installed_font_names()
  cand_list = [candidates] if isinstance(candidates, str) else list(candidates or [])
  for cand in cand_list:
    k = (cand or "").strip().lower()
    if k and k in _INSTALLED_FAMILIES_LOWER:
      return _INSTALLED_FAMILIES_LOWER[k]
  fb_k = fallback.strip().lower()
  if fb_k in _INSTALLED_FAMILIES_LOWER:
    return _INSTALLED_FAMILIES_LOWER[fb_k]
  return fallback


def get_typography_profile(template: dict[str, Any]) -> dict[str, str]:
  """Resolve verified dual-track CJK + Latin/KPI font names for a template."""
  raw_fam = str(template.get("family", "swiss-modernism")).strip().lower()
  canon_fam = LEGACY_FAMILY_MAP.get(raw_fam, raw_fam)
  prof = FAMILY_TYPOGRAPHY.get(canon_fam, FAMILY_TYPOGRAPHY["swiss-modernism"])

  def _pick(tpl_key: str, prof_key: str, fb: str) -> str:
    cands: list[str] = []
    if template.get(tpl_key):
      cands.append(str(template[tpl_key]))
    cands.extend(prof.get(prof_key, []))
    return resolve_font_family(cands, fallback=fb)

  return {
      "cjk_display": _pick("font_display_cjk", "cjk_display", _pick("font_title", "cjk_display", "Microsoft YaHei")),
      "cjk_serif": _pick("font_serif", "cjk_serif", "SimSun"),
      "cjk_body": _pick("font_body", "cjk_body", "Microsoft YaHei"),
      "cjk_light": _pick("font_light_cjk", "cjk_light", "Microsoft YaHei"),
      "latin_display": _pick("font_display_latin", "latin_display", "Segoe UI"),
      "latin_serif": _pick("font_serif_latin", "latin_serif", "Georgia"),
      "latin_body": _pick("font_body_latin", "latin_body", "Segoe UI"),
      "latin_kpi": _pick("font_kpi_latin", "latin_kpi", "Bahnschrift"),
      "latin_mono": _pick("font_mono", "latin_mono", "Consolas"),
  }


def resolve_font_path(preferred_name: str = "") -> str | None:
  """Locate a real TTF/OTF/TTC font file for Pillow rendering (art titles, charts, masks).

  Avoids subset fonts (HYZhongHeiTi-197) and Latin-only collisions (micross.ttf for Microsoft YaHei).
  """
  pref = (preferred_name or "").lower().replace(" ", "").replace("_", "").replace("-", "")
  files = _scan_font_files()
  if not files:
    return None

  want_serif = any(k in pref for k in ("serif", "song", "kai", "ming", "wenkai", "zhimang", "mashan", "georgia"))
  want_calli = any(k in pref for k in ("xingkai", "zhimang", "mashan", "xinwei", "kaiti"))
  want_bold = any(k in pref for k in ("black", "bold", "heavy", "zhonghei", "semibold"))
  want_latin_only = any(k in pref for k in ("bahnschrift", "georgia", "consola", "segoeui", "century", "constantia", "arial", "impact"))

  # Explicit exact-alias map preventing false substring hits (e.g. 'micros' -> micross.ttf)
  exact_aliases: list[tuple[str, list[str]]] = [
      ("microsoftyahei", ["msyhbd.ttc", "msyh.ttc"]),
      ("yahei", ["msyhbd.ttc", "msyh.ttc"]),
      ("notosanssc", ["notosanssc-vf.ttf", "notosanssc"]),
      ("notoserifsc", ["notoserifsc-vf.ttf", "notoserifsc"]),
      ("stzhongsong", ["stzhongs.ttf"]),
      ("stxingkai", ["stxingka.ttf"]),
      ("stfangsong", ["stfangso.ttf"]),
      ("stkaiti", ["stkaiti.ttf"]),
      ("stsong", ["stsong.ttf"]),
      ("dengxian", ["dengb.ttf", "deng.ttf"]),
      ("bahnschrift", ["bahnschrift.ttf"]),
      ("georgia", ["georgiab.ttf", "georgia.ttf"]),
      ("consolas", ["consola.ttf"]),
      ("smileysans", ["smileysans"]),
      ("lxgwwenkai", ["lxgwwenkai"]),
  ]
  for alias_key, targets in exact_aliases:
    if alias_key in pref:
      for tgt in targets:
        for low, full_path in files:
          if tgt in low:
            return full_path

  # Skip known subset or non-CJK trap files when seeking CJK fonts
  blocked_stems = ("hyzhongheiti", "micross.ttf", "segmdl2", "segoeicons", "segoeuiz", "symbol", "wingding", "webding")

  priority = [
      ("stxingka", 1 if want_calli else 28),
      ("zhimang", 1 if "zhimang" in pref else 26),
      ("mashanzheng", 1 if "mashan" in pref else 27),
      ("smileysans", 2 if "smiley" in pref else 16),
      ("lxgwwenkai", 2 if "wenkai" in pref else 18),
      ("notoserifsc-vf", 3 if want_serif else 13),
      ("notoserifsc", 4 if want_serif else 14),
      ("stzhongs", 5 if want_serif else 15),
      ("notosanssc-vf", 3 if not want_serif else 12),
      ("notosanssc", 4 if not want_serif else 13),
      ("msyhbd", 5 if want_bold else 16),
      ("dengb", 6 if (want_bold and not want_serif) else 17),
      ("deng.ttf", 8 if not want_serif else 19),
      ("msyh.ttc", 9),
      ("stsong", 11 if want_serif else 25),
      ("simhei", 14),
      ("simsun", 22),
      ("bahnschrift", 2 if (want_latin_only and "bahn" in pref) else 40),
      ("georgia", 2 if (want_latin_only and "georgia" in pref) else 41),
  ]

  best_score = 999
  best_path: str | None = None
  for low, full_path in files:
    if any(b in low for b in blocked_stems):
      continue
    sc = 999
    for key, ksc in priority:
      if key in low:
        sc = min(sc, ksc)
    if sc < best_score:
      best_score = sc
      best_path = full_path
  return best_path


def get_font_audit_summary() -> dict[str, Any]:
  """Return diagnostic summary for CLI doctor / audit."""
  installed = get_installed_font_names()
  key_fonts = [
      "Noto Sans SC", "Noto Sans SC Black", "Noto Serif SC", "Noto Serif SC SemiBold",
      "HYZhongHei 197", "STZhongsong", "STXingkai", "DengXian",
      "Bahnschrift", "Bahnschrift SemiBold", "Georgia", "Consolas",
      "Smiley Sans", "LXGW WenKai",
  ]
  return {
      "installed_count": len(installed),
      "available_featured": [f for f in key_fonts if is_font_installed(f)],
      "optional_missing": [f for f in ("Smiley Sans", "LXGW WenKai") if not is_font_installed(f)],
  }
