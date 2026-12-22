# -*- coding: utf-8 -*-
"""PPT — No AI v2.0 CLI Engine.

Subcommands:
  doctor               Check python/WindowsApps stub, uv, PowerPoint COM, CJK/dual-track fonts & ACL
  debug                Inspect compiled PPTX + .ppt-no-ai build report (with 4-gen transition flags)
  init-card            Create/normalize requirement_card.json (unified 10-question intake)
  list-templates       Filter 70 v2 de-AI-ified palettes (supports v2 & legacy family aliases)
  list-effects         Filter 60 5-stage artistic, GIF & native motion effects
  list-archetypes      Inspect all 28 registered slide archetypes, categories & slot limits
  list-transitions     Inspect 4-gen OOXML transitions, 24 Morph FX, 5 bridges & 10 director presets
  fetch-media          Rate-limited CC0/commercial photo fetcher + error classification & redline guard
  validate-blueprint   28-archetype + list-slot + transition ID validator (use --fix for applied copy)
  build-pptx           Deterministic 1920x1080 3-pass PPTX compiler
  auto-build           Isolated one-shot pipeline (.ppt-no-ai workdir, v2 choreography, 10D COM/geo QA)
  patch-slide          Hot-patch a single slide in-place without regenerating full deck
  audit-pptx           10-dimension automated QA gate
  export-deliverables  Export HTML (28 layouts), per-speaker script, PDF, 16:9 & Douyin 9:16 60fps MP4
"""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import math
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any
from urllib import error as urllib_error
from urllib import parse as urllib_parse
from urllib import request as urllib_request

SCRIPTS_DIR = Path(__file__).resolve().parent
REPO_DIR = SCRIPTS_DIR.parent
REFS_DIR = REPO_DIR / "references"
sys.path.insert(0, str(SCRIPTS_DIR))


def _is_windows_store_stub(exe_path: str) -> bool:
  low = (exe_path or "").lower()
  if os.name != "nt":
    return False
  return "windowsapps" in low or (Path(exe_path).exists() and Path(exe_path).stat().st_size == 0)


def _find_uv_bin() -> str | None:
  uv_bin = shutil.which("uv")
  if not uv_bin:
    cand = Path.home() / ".local" / "bin" / ("uv.exe" if os.name == "nt" else "uv")
    if cand.exists():
      uv_bin = str(cand)
  return uv_bin


def _ensure_runtime_deps(argv: list[str]) -> None:
  """Zero-spin auto-bootstrap with explicit WindowsApps stub detection & diagnostic errors."""
  if os.environ.get("PPT_NO_AI_BOOTSTRAPPED") == "1":
    return
  cmd = argv[0] if argv else ""
  if cmd in ("doctor", "--help", "-h", "list-transitions", "list-archetypes"):
    return
  needs_pptx = cmd in ("auto-build", "build-pptx", "patch-slide", "audit-pptx", "debug", "export-deliverables")
  needs_pil = needs_pptx or cmd == "fetch-media" or "--gallery-out" in argv
  missing_pptx = needs_pptx and importlib.util.find_spec("pptx") is None
  missing_pil = needs_pil and importlib.util.find_spec("PIL") is None
  is_stub = _is_windows_store_stub(sys.executable)
  if not (missing_pptx or missing_pil or is_stub):
    return
  uv_bin = _find_uv_bin()
  if uv_bin:
    env = dict(os.environ)
    env["PPT_NO_AI_BOOTSTRAPPED"] = "1"
    proc = subprocess.run(
        [uv_bin, "run", "--with", "python-pptx", "--with", "pillow", "python", "-B", str(Path(__file__).resolve()), *argv],
        env=env, check=False,
    )
    sys.exit(proc.returncode)
  if is_stub:
    msg = {
        "ok": False,
        "error_type": "windows_store_python_stub",
        "python_executable": sys.executable,
        "fix": "WindowsApps python.exe is an empty Store stub and uv was not found. Install uv or pass explicit uv.exe path.",
    }
    print(json.dumps(msg, ensure_ascii=False), file=sys.stderr)
    sys.exit(2)
  pkgs = [p for cond, p in [(missing_pptx, "python-pptx"), (missing_pil, "pillow")] if cond]
  if pkgs:
    pip_res = subprocess.run(
        [sys.executable, "-m", "pip", "install", "--quiet", "--disable-pip-version-check", *pkgs],
        capture_output=True, text=True, check=False,
    )
    if pip_res.returncode != 0:
      msg = {
          "ok": False,
          "error_type": "dependency_install_failed",
          "missing": pkgs,
          "stderr": (pip_res.stderr or "")[:400],
          "fix": "Run with: uv run --with python-pptx --with pillow python <script> ...",
      }
      print(json.dumps(msg, ensure_ascii=False), file=sys.stderr)
      sys.exit(2)


if __name__ == "__main__":
  _ensure_runtime_deps(sys.argv[1:])

import archetypes as arch_mod  # noqa: E402
from archetypes import (  # noqa: E402
    ARCHETYPE_ALIASES,
    ARCHETYPE_META,
    ARCHETYPE_REGISTRY,
    LIST_SLOT_LIMITS,
    SLOT_LIMITS,
    STRICT_SHORT_SLOTS,
    resolve_archetype,
)
import design_tokens  # noqa: E402
import render_engine  # noqa: E402
import transition_choreographer  # noqa: E402
import typography_engine  # noqa: E402

# Short sub-fields inside list items that must NEVER be auto-truncated silently
_STRICT_LIST_SUBKEYS = {
    "title", "heading", "name", "num", "tag", "value", "unit", "delta",
    "label", "period", "badge", "chip_label", "dial_big", "dial_sub",
    "pct_text", "output_tag", "kicker", "footer_tag",
}

# Relay archetypes where consecutive identical layouts are intentional storytelling
_RELAY_ARCHETYPES = {
    "spotlight_steps",
    "fan_chart_relay",
    "timeline_sequence",
    "scroll_timeline",
}


class RateLimitError(Exception):
  """Raised when external media API responds with HTTP 429."""


class RateLimitedClient:
  """HTTP client enforcing >= 1 req/s via time.monotonic() + cross-process tempfile lock."""

  def __init__(self, rps: float = 1.0):
    self.delay = 1.0 / max(0.1, rps)
    self.lock_file = Path(tempfile.gettempdir()) / "ppt_no_ai_media_ratelimit.lock"
    self.last_local = 0.0

  def _wait(self) -> None:
    now_wall = time.time()
    if self.lock_file.exists():
      try:
        prev = float(self.lock_file.read_text(encoding="utf-8").strip() or "0")
        wait_wall = self.delay - (now_wall - prev)
        if 0 < wait_wall < 10.0:
          time.sleep(wait_wall)
      except (OSError, ValueError):
        pass
    elapsed = time.monotonic() - self.last_local
    if elapsed < self.delay:
      time.sleep(self.delay - elapsed)
    self.last_local = time.monotonic()
    try:
      self.lock_file.write_text(f"{time.time():.4f}", encoding="utf-8")
    except OSError:
      pass

  def get_json(self, url: str, headers: dict[str, str] | None = None, retries: int = 3) -> Any:
    hdrs = {"User-Agent": "PPT-No-AI-Skill/2.0 (OpenSource Education CLI)", "Accept": "application/json"}
    if headers:
      hdrs.update(headers)
    for attempt in range(retries):
      self._wait()
      try:
        req = urllib_request.Request(url, headers=hdrs)
        with urllib_request.urlopen(req, timeout=25) as resp:
          return json.loads(resp.read().decode("utf-8"))
      except urllib_error.HTTPError as e:
        if e.code == 429:
          wait = 2 ** attempt
          print(f"Rate limited (429) from {url}, retrying in {wait}s...", file=sys.stderr)
          if attempt == retries - 1:
            raise RateLimitError(f"HTTP 429 Too Many Requests from {url} (limit={1/self.delay:.1f} req/s)") from e
          time.sleep(wait)
          continue
        if e.code >= 500:
          wait = 2 ** attempt
          print(f"Server error {e.code} from {url}, retrying in {wait}s...", file=sys.stderr)
          if attempt == retries - 1:
            raise RuntimeError(f"HTTP {e.code} from {url} after {retries} retries") from e
          time.sleep(wait)
          continue
        try:
          body = e.read().decode("utf-8", errors="replace")[:1000]
        except OSError:
          body = str(e.reason)
        raise RuntimeError(f"HTTP {e.code} from {url}: {body}") from e
      except (urllib_error.URLError, OSError) as e:
        if attempt == retries - 1:
          raise RuntimeError(f"Network/SSL error connecting to {url}: {e}") from e
        time.sleep(2 ** attempt)

  def download_binary(self, url: str, dest: Path, retries: int = 3) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    hdrs = {"User-Agent": "PPT-No-AI-Skill/2.0 (OpenSource Education CLI)"}
    for attempt in range(retries):
      self._wait()
      try:
        req = urllib_request.Request(url, headers=hdrs)
        with urllib_request.urlopen(req, timeout=35) as resp:
          dest.write_bytes(resp.read())
        return dest
      except urllib_error.HTTPError as e:
        if e.code == 429:
          wait = 2 ** attempt
          if attempt == retries - 1:
            raise RateLimitError(f"HTTP 429 downloading {url}") from e
          time.sleep(wait)
          continue
        if e.code >= 500 and attempt < retries - 1:
          time.sleep(2 ** attempt)
          continue
        raise RuntimeError(f"HTTP {e.code} downloading {url}") from e
      except (urllib_error.URLError, OSError) as e:
        if attempt == retries - 1:
          raise RuntimeError(f"Failed downloading {url}: {e}") from e
        time.sleep(2 ** attempt)
    return dest


def load_json_tolerant(path: Path, auto_fix: bool = False) -> tuple[Any, list[str]]:
  raw = path.read_text(encoding="utf-8-sig")
  repairs: list[str] = []
  try:
    return json.loads(raw), repairs
  except json.JSONDecodeError:
    if not auto_fix:
      raise
  fixed = raw.strip()
  if fixed.startswith("```"):
    fixed = re.sub(r"^```(?:json)?\s*", "", fixed)
    fixed = re.sub(r"\s*```$", "", fixed)
    repairs.append("stripped_markdown_code_fence")
  fixed2 = re.sub(r",\s*([}\]])", r"\1", fixed)
  if fixed2 != fixed:
    repairs.append("removed_trailing_commas")
  data = json.loads(fixed2)
  return data, repairs


def write_json(data: Any, out_path: Path) -> None:
  out_path.parent.mkdir(parents=True, exist_ok=True)
  out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
  print(f"Success! Data written to: {out_path}")


def _emit_or_write_json(data: Any, output: str = "") -> None:
  if output:
    write_json(data, Path(output))
  else:
    print(json.dumps(data, ensure_ascii=False, indent=2))


def text_weight(s: str) -> int:
  total = 0
  for ch in str(s):
    if ch in ("\n", "\r"):
      continue
    total += 2 if ord(ch) > 127 else 1
  return total


def load_templates() -> list[dict[str, Any]]:
  return json.loads((REFS_DIR / "templates_70.json").read_text(encoding="utf-8"))


def load_effects() -> list[dict[str, Any]]:
  return json.loads((REFS_DIR / "effects_60.json").read_text(encoding="utf-8"))


def recommend_effect_pack(discipline: str, target_player: str) -> str:
  return "stage-random-wps" if target_player.lower() == "wps" else "stage-random-auto"


def resolve_workdir(out_file_or_dir: Path, explicit_workdir: str = "", task_id: str = "") -> Path:
  if explicit_workdir:
    base = Path(explicit_workdir)
  else:
    parent = out_file_or_dir if out_file_or_dir.is_dir() else out_file_or_dir.parent
    base = parent / ".ppt-no-ai"
  if task_id:
    safe_tid = re.sub(r"[^A-Za-z0-9._-]+", "_", task_id).strip("_")
    if safe_tid:
      base = base / safe_tid
  base.mkdir(parents=True, exist_ok=True)
  return base


def _emit_stage(stage: str, msg: str) -> None:
  print(f"[ppt-no-ai:{stage}] {msg}", file=sys.stderr, flush=True)


def _matches_family(tpl: dict[str, Any], raw_query: str) -> bool:
  q = (raw_query or "").strip().lower()
  if not q:
    return False
  mapped = design_tokens.LEGACY_FAMILY_MAP.get(q, q)
  fam = str(tpl.get("family") or "").lower()
  legacy = str(tpl.get("legacy_family") or "").lower()
  return (q in fam) or (mapped in fam) or (legacy and q in legacy)


def find_template(
    tpl_id: str | None,
    discipline: str | None = None,
    seed_text: str = "",
    family: str | None = None,
    rng: random.Random | None = None,
) -> dict[str, Any]:
  all_t = load_templates()
  if tpl_id:
    low_id = str(tpl_id).strip().lower()
    for t in all_t:
      if t["id"] == tpl_id or t["id"].lower() == low_id:
        return t

  def _pick(candidates: list[dict[str, Any]]) -> dict[str, Any]:
    if rng is not None:
      return candidates[rng.randrange(len(candidates))]
    idx = sum(ord(ch) for ch in seed_text) % len(candidates) if seed_text else 0
    return candidates[idx]

  if family:
    fam_matches = [t for t in all_t if _matches_family(t, family)]
    if fam_matches:
      return _pick(fam_matches)
  if discipline:
    dlow = discipline.lower()
    matches = [
        t for t in all_t
        if dlow in [d.lower() for d in t.get("disciplines", [])] or _matches_family(t, dlow)
    ]
    if matches:
      return _pick(matches)
  return _pick(all_t)


def _resolve_v2_options(
    args: argparse.Namespace,
    bp: dict[str, Any],
    req: dict[str, Any] | None,
) -> dict[str, str]:
  """Resolve v2 director flags: explicit CLI arg overrides blueprint, which overrides requirement card / default."""
  req_d = req or {}
  cli_tp = getattr(args, "transition_preset", "auto") or "auto"
  cli_cb = getattr(args, "cinema_bridges", None)
  cli_ch = getattr(args, "chrome", "auto") or "auto"
  cli_am = getattr(args, "anim_mode", None)
  cli_pr = getattr(args, "palette_rhythm", None)
  cli_pc = getattr(args, "pace", None)
  cli_dn = getattr(args, "density", None)
  cli_wa = getattr(args, "wordart_mode", None)

  return {
      "transition_preset": cli_tp if cli_tp != "auto" else str(bp.get("transition_preset") or req_d.get("transition_preset") or "auto"),
      "cinema_bridges": cli_cb if cli_cb is not None else str(bp.get("cinema_bridges") or req_d.get("cinema_bridges") or "off"),
      "chrome_style": cli_ch if cli_ch != "auto" else str(bp.get("chrome_style") or req_d.get("chrome_style") or "auto"),
      "anim_mode": cli_am if cli_am is not None else str(bp.get("anim_mode") or req_d.get("anim_mode") or "stagger"),
      "palette_rhythm": cli_pr if cli_pr is not None else str(bp.get("palette_rhythm") or req_d.get("palette_rhythm") or "editorial_wave"),
      "pace": cli_pc if cli_pc is not None else str(bp.get("pace") or req_d.get("pace") or "cinema"),
      "density": cli_dn if cli_dn is not None else str(bp.get("density") or req_d.get("density") or "rich"),
      "wordart_mode": cli_wa if cli_wa is not None else str(bp.get("wordart_mode") or req_d.get("wordart_mode") or "all"),
  }


def _valid_transition_ids() -> set[str]:
  cat = transition_choreographer.load_catalog()
  valid: set[str] = {"auto", "off", "none"}
  for bucket in ("native_transitions", "morph_fx", "cinema_bridges"):
    for item in cat.get(bucket, []):
      if item.get("id"):
        valid.add(str(item["id"]))
  for pk in cat.get("director_presets", {}).keys():
    valid.add(str(pk))
  valid.update(transition_choreographer.TRANSITION_ALIASES.keys())
  valid.update(transition_choreographer.PRESET_ALIASES.keys())
  return valid


def _probe_powerpoint_com(timeout_sec: int = 8) -> dict[str, Any]:
  if os.name != "nt":
    return {"available": False, "reason": "non_windows_os"}
  cmd = [
      "powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command",
      "$ErrorActionPreference='Stop'; try { $p = New-Object -ComObject PowerPoint.Application; $v = $p.Version; $p.Quit(); Write-Output $v } catch { Write-Error $_.Exception.Message; exit 1 }",
  ]
  try:
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec, check=False)
    if proc.returncode == 0 and proc.stdout.strip():
      return {"available": True, "version": proc.stdout.strip()}
    return {"available": False, "reason": (proc.stderr or proc.stdout or "com_init_failed").strip()[:220]}
  except subprocess.TimeoutExpired:
    return {"available": False, "reason": f"com_probe_timeout_{timeout_sec}s"}
  except Exception as e:
    return {"available": False, "reason": str(e)}


def cmd_doctor(args: argparse.Namespace) -> None:
  wd_raw = Path(args.workdir) if args.workdir else Path.cwd() / ".ppt-no-ai"
  writable = False
  acl_err = ""
  try:
    wd_raw.mkdir(parents=True, exist_ok=True)
    probe = wd_raw / "_doctor_write_test.tmp"
    probe.write_text("ok", encoding="utf-8")
    probe.unlink(missing_ok=True)
    writable = True
  except Exception as e:
    acl_err = str(e)

  is_ascii_path = True
  try:
    str(wd_raw.resolve()).encode("ascii")
  except UnicodeEncodeError:
    is_ascii_path = False

  font_path = typography_engine.resolve_font_path("Noto Sans SC")
  font_audit = typography_engine.get_font_audit_summary()
  com_info = _probe_powerpoint_com(timeout_sec=10) if not args.skip_com else {"available": False, "reason": "skipped_by_flag"}
  net_probe: dict[str, Any] = {"checked": False}
  if args.network:
    net_probe["checked"] = True
    try:
      req = urllib_request.Request("https://api.openverse.org/v1/images/?q=tree&page_size=1", headers={"User-Agent": "PPT-No-AI-Doctor/2.0"})
      with urllib_request.urlopen(req, timeout=8) as r:
        net_probe["openverse_status"] = r.status
    except Exception as e:
      net_probe["openverse_error"] = str(e)[:180]

  ver_file = REPO_DIR / ".skill_version.json"
  ver_meta = json.loads(ver_file.read_text(encoding="utf-8")) if ver_file.exists() else {}
  is_stub = _is_windows_store_stub(sys.executable)
  uv_bin = _find_uv_bin()
  pptx_ok = importlib.util.find_spec("pptx") is not None
  pil_ok = importlib.util.find_spec("PIL") is not None

  recs: list[str] = []
  if is_stub and uv_bin:
    recs.append(f"Use `uv run --offline --with python-pptx --with pillow python -B ...` instead of bare `python` (Store stub at {sys.executable}).")
  elif is_stub and not uv_bin:
    recs.append("Install `uv` because bare `python` is a Windows Store stub.")
  if not is_ascii_path:
    recs.append("Non-ASCII path detected; if restricted sandbox ACL blocks PowerShell/COM, pass `--no-com` and an ASCII `--workdir`.")
  if not com_info.get("available"):
    recs.append("PowerPoint COM unavailable; `auto-build` will automatically run pure-Python geometry QA (`qa_level: geometry_only`).")
  if not font_path:
    recs.append("No system CJK TrueType font found; use `--editable-titles` so native textboxes carry explicit <a:ea> fonts.")

  report = {
      "skill": "ppt-no-ai",
      "skill_dir": str(REPO_DIR),
      "version_stamp": ver_meta or {"version": "2.0.0"},
      "python_executable": sys.executable,
      "is_windows_store_stub": is_stub,
      "uv_path": uv_bin or "",
      "packages": {"python_pptx": pptx_ok, "pillow": pil_ok},
      "archetype_count": len(ARCHETYPE_REGISTRY),
      "cjk_font": {"resolved": bool(font_path), "path": font_path or ""},
      "typography": font_audit,
      "powerpoint_com": com_info,
      "recommended_player": "office" if com_info.get("available") else "wps",
      "recommended_qa_flag": "" if com_info.get("available") else "--no-com",
      "workdir": {"path": str(wd_raw.resolve()), "writable": writable, "ascii_only": is_ascii_path, "acl_error": acl_err},
      "network": net_probe,
      "recommendations": recs,
  }
  _emit_or_write_json(report, args.output)


def cmd_debug(args: argparse.Namespace) -> None:
  import zipfile
  from pptx import Presentation

  pptx_path = Path(args.pptx).resolve()
  prs = Presentation(str(pptx_path))
  wd = Path(args.workdir) if args.workdir else pptx_path.parent / ".ppt-no-ai"
  build_rep_path = wd / "build_report.json"
  build_rep = json.loads(build_rep_path.read_text(encoding="utf-8")) if build_rep_path.exists() else {}

  media_sizes: list[dict[str, Any]] = []
  slide_xml_info: list[dict[str, Any]] = []
  with zipfile.ZipFile(pptx_path) as zf:
    for zi in zf.infolist():
      if zi.filename.startswith("ppt/media/"):
        media_sizes.append({"file": zi.filename, "kb": round(zi.file_size / 1024, 1)})
    for idx in range(1, len(prs.slides) + 1):
      sname = f"ppt/slides/slide{idx}.xml"
      xml = zf.read(sname).decode("utf-8", errors="ignore") if sname in zf.namelist() else ""
      sl = prs.slides[idx - 1]
      special_shapes = [sh.name for sh in sl.shapes if sh.name and sh.name.startswith("!!")]
      notes_txt = ""
      try:
        if sl.has_notes_slide:
          notes_txt = sl.notes_slide.notes_text_frame.text.strip()
      except Exception:
        pass
      slide_xml_info.append({
          "slide": idx,
          "shapes": len(sl.shapes),
          "special_layers": special_shapes,
          "is_bridge": "[AUTO_BRIDGE]" in notes_txt,
          "has_morph": "p159:morph" in xml,
          "has_p14": "p14:" in xml,
          "has_p15": "p15:prstTrans" in xml,
          "has_zoom": "<p:zoom" in xml,
          "has_timing": "<p:timing" in xml,
          "has_notes": bool(notes_txt),
      })

  out = {
      "pptx": str(pptx_path),
      "pptx_size_mb": round(pptx_path.stat().st_size / (1024 * 1024), 2),
      "slide_count": len(prs.slides),
      "core_category": prs.core_properties.category,
      "core_comments": prs.core_properties.comments,
      "media_count": len(media_sizes),
      "largest_media_kb": sorted(media_sizes, key=lambda x: x["kb"], reverse=True)[:8],
      "slides": slide_xml_info,
      "build_report_found": build_rep_path.exists(),
      "build_report": build_rep,
  }
  _emit_or_write_json(out, args.output)


# ==========================================================
# Subcommand 1: init-card
# ==========================================================
def cmd_init_card(args: argparse.Namespace) -> None:
  inp = {}
  if args.input and Path(args.input).exists():
    inp, _ = load_json_tolerant(Path(args.input), auto_fix=True)

  discipline = inp.get("discipline", "general")
  target_player = inp.get("target_player", "office")
  auto_tpl = find_template(inp.get("template_id"), discipline, family=inp.get("family"))
  effect_pack = inp.get("effect_pack") or recommend_effect_pack(discipline, target_player)
  card = {
      "topic": inp.get("topic", "未命名演示主题"),
      "mode": inp.get("mode", "standard_10"),
      "fast_track_defaults_used": bool(inp.get("fast_track_defaults_used", False)),
      "scenario": inp.get("scenario", "course_presentation"),
      "audience": inp.get("audience", "高校师生与课堂听众"),
      "duration_minutes": int(inp.get("duration_minutes", 8)),
      "page_budget": int(inp.get("page_budget", 14)),
      "register": inp.get("register", "cn-course-general"),
      "discipline": discipline,
      "template_id": auto_tpl["id"],
      "chrome_style": inp.get("chrome_style", auto_tpl.get("chrome_style", "editorial_minimal")),
      "transition_preset": inp.get("transition_preset", auto_tpl.get("transition_preset", "cinema_morph")),
      "palette_rhythm": inp.get("palette_rhythm", "editorial_wave"),
      "anim_mode": inp.get("anim_mode", "stagger"),
      "cinema_bridges": inp.get("cinema_bridges", "off"),
      "target_player": target_player,
      "effect_pack": effect_pack,
      "selected_effects": inp.get("selected_effects", []),
      "citation_style": inp.get("citation_style", "GB/T 7714"),
      "group_members": inp.get("group_members", []),
      "rubric_points": inp.get("rubric_points", []),
      "deliverables": inp.get("deliverables", ["pptx", "script"]),
      "cover_meta": inp.get("cover_meta", {}),
  }
  write_json(card, Path(args.output))


# ==========================================================
# Subcommand 2: list-templates / list-effects / list-archetypes / list-transitions
# ==========================================================
def cmd_list_templates(args: argparse.Namespace) -> None:
  templates = load_templates()
  filtered = templates
  if args.discipline:
    dlow = args.discipline.lower()
    filtered = [
        t for t in filtered
        if dlow in [d.lower() for d in t.get("disciplines", [])] or _matches_family(t, dlow)
    ]
  if getattr(args, "family", ""):
    filtered = [t for t in filtered if _matches_family(t, args.family)]
  if args.theme:
    filtered = [t for t in filtered if t.get("default_theme") == args.theme]
  if args.query:
    qlow = args.query.lower()
    filtered = [
        t for t in filtered
        if qlow in (t["id"] + t["name"] + t["family"] + str(t.get("legacy_family", ""))).lower()
    ]

  gallery_path = ""
  if args.gallery_out:
    gallery_path = render_engine.render_template_gallery(filtered or templates, Path(args.gallery_out))

  if getattr(args, "compact", False):
    compact_tpls = [
        {
            "id": t["id"],
            "name": t["name"],
            "theme": t.get("default_theme", "light"),
            "family": t["family"],
            "legacy_family": t.get("legacy_family", ""),
            "chrome_style": t.get("chrome_style", "editorial_minimal"),
            "transition_preset": t.get("transition_preset", "cinema_morph"),
        }
        for t in filtered[:10]
    ]
    res = {"total_available": len(templates), "matched_count": len(filtered), "gallery_png": gallery_path, "templates": compact_tpls}
  else:
    res = {
        "total_available": len(templates),
        "matched_count": len(filtered),
        "gallery_png": gallery_path,
        "templates": filtered,
    }
  _emit_or_write_json(res, args.output)


def cmd_list_effects(args: argparse.Namespace) -> None:
  effects = load_effects()
  filtered = effects
  stage_arg = getattr(args, "stage", "") or args.category
  if stage_arg:
    clow = stage_arg.lower()
    filtered = [e for e in filtered if clow in e.get("stage", "").lower()]
  if args.player and args.player.lower() == "wps":
    filtered = [e for e in filtered if e.get("wps_safe", True)]
  delivery_arg = getattr(args, "delivery", "")
  if delivery_arg:
    dlow = delivery_arg.lower()
    filtered = [e for e in filtered if e.get("delivery", "native").lower() == dlow]
  if args.query:
    qlow = args.query.lower()
    filtered = [e for e in filtered if qlow in (e["id"] + e["name_zh"] + e["name_en"] + e.get("stage", "") + e.get("delivery", "")).lower()]

  gallery_path = ""
  if args.gallery_out:
    gallery_path = render_engine.render_effects_gallery(filtered or effects, Path(args.gallery_out))

  if getattr(args, "compact", False):
    compact_effs = [{"id": e["id"], "name": e["name_zh"], "stage": e.get("stage", ""), "delivery": e.get("delivery", "native")} for e in filtered[:12]]
    res = {
        "total_available": len(effects),
        "matched_count": len(filtered),
        "delivery_counts": {
            "native": sum(1 for e in effects if e.get("delivery", "native") == "native"),
            "gif": sum(1 for e in effects if e.get("delivery") == "gif"),
        },
        "stage_pools": {k: len(v) for k, v in render_engine.STAGE_EFFECT_POOLS.items()},
        "gallery_png": gallery_path,
        "sample_effects": compact_effs,
    }
  else:
    res = {
        "total_available": len(effects),
        "matched_count": len(filtered),
        "delivery_counts": {
            "native": sum(1 for e in effects if e.get("delivery", "native") == "native"),
            "gif": sum(1 for e in effects if e.get("delivery") == "gif"),
        },
        "stage_pools": render_engine.STAGE_EFFECT_POOLS,
        "gallery_png": gallery_path,
        "effects": filtered,
    }
  _emit_or_write_json(res, args.output)


def cmd_list_archetypes(args: argparse.Namespace) -> None:
  cat_filter = (getattr(args, "category", "") or "").strip().lower()
  items: list[dict[str, Any]] = []
  cat_counts: dict[str, int] = {}

  for aid in ARCHETYPE_REGISTRY.keys():
    meta = ARCHETYPE_META.get(aid, {})
    cat = str(meta.get("category", "other"))
    cat_counts[cat] = cat_counts.get(cat, 0) + 1
    if cat_filter and cat.lower() != cat_filter:
      continue
    items.append({
        "id": aid,
        "category": cat,
        "name_zh": meta.get("name_zh", aid),
        "theme_hint": meta.get("theme_hint", "light"),
        "morph_anchors": list(meta.get("morph_anchors", [])),
        "preferred_transitions": list(meta.get("preferred_transitions", [])),
        "slot_limits": dict(SLOT_LIMITS.get(aid, {})),
    })

  res = {
      "total_archetypes": len(ARCHETYPE_REGISTRY),
      "matched_count": len(items),
      "categories": cat_counts,
      "list_slot_limits": dict(LIST_SLOT_LIMITS),
      "archetypes": items,
  }
  _emit_or_write_json(res, getattr(args, "output", ""))


def cmd_list_transitions(args: argparse.Namespace) -> None:
  cat = transition_choreographer.load_catalog()
  tier_filter = (getattr(args, "tier", "") or "").strip().upper()
  cat_filter = (getattr(args, "category", "") or "").strip().lower()

  natives = list(cat.get("native_transitions", []))
  tier_counts: dict[str, int] = {}
  for n in natives:
    t = str(n.get("tier", "L4"))
    tier_counts[t] = tier_counts.get(t, 0) + 1

  if tier_filter:
    natives = [n for n in natives if str(n.get("tier", "")).upper() == tier_filter]
  if cat_filter:
    natives = [n for n in natives if cat_filter in str(n.get("category", "")).lower()]

  res = {
      "schema_version": cat.get("schema_version", "2.0.0"),
      "summary": {
          "native_transitions": len(cat.get("native_transitions", [])),
          "morph_fx": len(cat.get("morph_fx", [])),
          "cinema_bridges": len(cat.get("cinema_bridges", [])),
          "in_slide_animations": len(cat.get("in_slide_animations", [])),
          "director_presets": len(cat.get("director_presets", {})),
          "tier_breakdown": tier_counts,
      },
      "director_presets": cat.get("director_presets", {}),
      "native_transitions": natives,
      "morph_fx": cat.get("morph_fx", []),
      "cinema_bridges": cat.get("cinema_bridges", []),
      "in_slide_animations": cat.get("in_slide_animations", []),
      "blacklist_legacy_tags": cat.get("blacklist_legacy_tags", []),
  }
  _emit_or_write_json(res, getattr(args, "output", ""))


# ==========================================================
# Subcommand 3: fetch-media
# ==========================================================
def _image_quality_check(img_path: Path, min_width: int) -> tuple[bool, str, dict[str, Any]]:
  if not render_engine.PIL_OK:
    return True, "pillow_not_installed_basic_ok", {"size_bytes": img_path.stat().st_size}
  try:
    from PIL import Image, ImageStat
    with Image.open(img_path) as im:
      w, h = im.size
      ar = w / max(1, h)
      if w < min_width or h < 500:
        return False, f"low_resolution ({w}x{h} < min_width={min_width})", {"w": w, "h": h}
      if ar < 0.45 or ar > 3.2:
        return False, f"extreme_aspect_ratio ({ar:.2f})", {"w": w, "h": h}
      gray = im.convert("L").resize((240, 160))
      std = ImageStat.Stat(gray).stddev[0]
      if std < 14.0:
        return False, f"flat_or_blank_image (stddev={std:.1f})", {"w": w, "h": h}
      return True, "ok", {"w": w, "h": h, "stddev": round(std, 1)}
  except Exception as e:
    return False, f"corrupt_image ({e})", {}


def _classify_net_err(exc: Exception) -> str:
  s = str(exc).lower()
  if "429" in s or "rate limit" in s:
    return "rate_limit"
  if "ssl" in s or "eof" in s or "certificate" in s:
    return "ssl_error"
  if "timed out" in s or "timeout" in s:
    return "timeout"
  if "http" in s:
    return "http_error"
  return "network_error"


def _portable_local_path(dest: Path, base_dir: Path) -> str:
  try:
    return dest.resolve().relative_to(base_dir.resolve()).as_posix()
  except ValueError:
    return str(dest)


def cmd_fetch_media(args: argparse.Namespace) -> None:
  blacklist = json.loads((REFS_DIR / "prompt_leak_blacklist.json").read_text(encoding="utf-8"))
  qlow = args.query.lower()
  for kw in blacklist.get("compliance_redline_keywords", []):
    if kw.lower() in qlow:
      res = {
          "status": "blocked_redline",
          "error_type": "blocked_redline",
          "query": args.query,
          "blocked_reason": f"Matched compliance redline keyword '{kw}'. 中国地图及国徽国旗类图片禁止自动抓取网图。",
          "suggestions": ["改搜非地图类实景关键词（如 'landscape skyline' / 'campus architecture'）", "如需标准地图，请用户提供具备审图号的自然资源部标准地图本地文件。"],
          "items": [],
      }
      write_json(res, Path(args.output))
      print(f"Compliance redline blocked automatic media search for '{args.query}'.", file=sys.stderr)
      sys.exit(1)

  out_json = Path(args.output)
  wd = resolve_workdir(out_json, getattr(args, "workdir", ""), getattr(args, "task_id", ""))
  media_dir = Path(args.out_dir) if getattr(args, "out_dir", "") else (wd / "media")
  media_dir.mkdir(parents=True, exist_ok=True)
  client = RateLimitedClient(rps=1.0)
  items: list[dict[str, Any]] = []
  errors: list[dict[str, str]] = []

  def _append_err(src: str, exc: Exception) -> None:
    errors.append({"source": src, "type": _classify_net_err(exc), "detail": str(exc)[:240]})

  pexels_key = os.environ.get("PEXELS_API_KEY", "").strip()
  if pexels_key and len(items) < args.limit:
    try:
      url = "https://api.pexels.com/v1/search?" + urllib_parse.urlencode({"query": args.query, "per_page": min(10, args.limit * 2), "orientation": "landscape"})
      data = client.get_json(url, headers={"Authorization": pexels_key})
      for ph in data.get("photos", []):
        if len(items) >= args.limit:
          break
        src_url = ph.get("src", {}).get("large2x") or ph.get("src", {}).get("original")
        if not src_url:
          continue
        dest = media_dir / f"pexels_{ph.get('id')}.jpg"
        client.download_binary(src_url, dest)
        ok, _, meta = _image_quality_check(dest, args.min_width)
        if not ok:
          dest.unlink(missing_ok=True)
          continue
        author = ph.get("photographer", "Pexels Contributor")
        items.append({
            "source": "pexels", "title": ph.get("alt") or args.query, "author": author,
            "license": "Pexels License (Free commercial use)", "source_url": ph.get("url", src_url),
            "local_path": _portable_local_path(dest, out_json.parent), "abs_path": str(dest.resolve()),
            "attribution": f"Photo by {author} via Pexels", "meta": meta,
        })
    except Exception as e:
      _append_err("pexels", e)

  if len(items) < args.limit:
    try:
      ov_url = "https://api.openverse.org/v1/images/?" + urllib_parse.urlencode({"q": args.query, "page_size": min(15, args.limit * 3), "license_type": "commercial"})
      data = client.get_json(ov_url)
      for ph in data.get("results", []):
        if len(items) >= args.limit:
          break
        src_url = ph.get("url")
        if not src_url:
          continue
        ext = ".png" if ".png" in src_url.lower() else ".jpg"
        hid = hashlib.md5(src_url.encode("utf-8")).hexdigest()[:10]
        dest = media_dir / f"openverse_{hid}{ext}"
        try:
          client.download_binary(src_url, dest)
        except Exception:
          continue
        ok, _, meta = _image_quality_check(dest, args.min_width)
        if not ok:
          dest.unlink(missing_ok=True)
          continue
        author = ph.get("creator") or "Openverse Contributor"
        lic = f"{ph.get('license', 'cc').upper()} {ph.get('license_version', '')}".strip()
        items.append({
            "source": "openverse", "title": ph.get("title") or args.query, "author": author,
            "license": lic, "source_url": ph.get("foreign_landing_url") or src_url,
            "local_path": _portable_local_path(dest, out_json.parent), "abs_path": str(dest.resolve()),
            "attribution": f"\"{ph.get('title') or args.query}\" by {author} ({lic})", "meta": meta,
        })
    except Exception as e:
      _append_err("openverse", e)

  if len(items) < args.limit:
    try:
      wm_url = "https://commons.wikimedia.org/w/api.php?" + urllib_parse.urlencode({
          "action": "query", "format": "json", "generator": "search",
          "gsrsearch": f"{args.query} filetype:bitmap", "gsrnamespace": "6",
          "gsrlimit": str(min(15, args.limit * 3)), "prop": "imageinfo", "iiprop": "url|size|extmetadata",
      })
      data = client.get_json(wm_url)
      pages = list(data.get("query", {}).get("pages", {}).values())
      for p in pages:
        if len(items) >= args.limit:
          break
        ii = (p.get("imageinfo") or [{}])[0]
        src_url = ii.get("url")
        if not src_url or int(ii.get("width", 0)) < args.min_width:
          continue
        meta_ext = ii.get("extmetadata", {})
        lic_short = (meta_ext.get("LicenseShortName") or {}).get("value", "")
        if not any(tag in lic_short.upper() for tag in ("CC0", "CC BY", "CC-BY", "PUBLIC DOMAIN", "PD")):
          continue
        author_raw = (meta_ext.get("Artist") or {}).get("value", "Wikimedia Contributor")
        author = re.sub(r"<[^>]+>", "", author_raw).strip()[:60] or "Wikimedia Contributor"
        hid = hashlib.md5(src_url.encode("utf-8")).hexdigest()[:10]
        dest = media_dir / f"wikimedia_{hid}.jpg"
        try:
          client.download_binary(src_url, dest)
        except Exception:
          continue
        ok, _, meta = _image_quality_check(dest, args.min_width)
        if not ok:
          dest.unlink(missing_ok=True)
          continue
        items.append({
            "source": "wikimedia", "title": p.get("title", args.query).replace("File:", ""), "author": author,
            "license": lic_short, "source_url": ii.get("descriptionurl") or src_url,
            "local_path": _portable_local_path(dest, out_json.parent), "abs_path": str(dest.resolve()),
            "attribution": f"{p.get('title', '').replace('File:', '')} by {author} ({lic_short})", "meta": meta,
        })
    except Exception as e:
      _append_err("wikimedia", e)

  status = "ok" if items else (errors[0]["type"] if errors else "no_results")
  net_blocked = bool(errors and not items)
  res = {
      "status": status, "query": args.query, "media_dir": str(media_dir), "count": len(items),
      "errors": errors, "next_action": "agent_web_search_or_offline_typography" if net_blocked else ("none" if items else "broaden_query_or_agent_search"),
      "hint": (
          "中国大陆网络直连 Openverse/Wikimedia 超时或受限：请勿重试脚本！请立即改用模型自带联网搜索/浏览器自找高清无水印横图"
          "保存至 .ppt-no-ai/media/ 并写入 media.json（local_path + attribution），或直接跳过配图运行 auto-build。"
          if net_blocked else ""
      ),
      "items": items,
  }
  write_json(res, out_json)


# ==========================================================
# Image Density (2/5), AI-Draw Model/Quota & Cover/Closing Policy
# ==========================================================
_AI_SOURCE_TAGS = {
    "ai_generated", "ai", "generated", "drawn", "ai_draw",
    "gemini", "imagen", "nano-banana", "gpt", "dall-e", "dalle", "openai",
}
_AI_FILENAME_PREFIXES = (
    "ai_", "ai-", "ai_gen_", "aigen_", "generated_", "gemini_", "imagen_", "gpt_", "dalle_", "dall_e_",
)
_ALLOWED_AI_MODEL_TOKENS = ("gemini", "imagen", "nano-banana", "gpt", "dall-e", "dalle", "openai", "chatgpt")


def _is_allowed_ai_image_model(model_name: str) -> bool:
  low = str(model_name or "").strip().lower()
  if not low:
    return False
  return any(tok in low for tok in _ALLOWED_AI_MODEL_TOKENS)


def _resolve_bp_image_file(raw_path: str, bp_dir: Path | None) -> Path | None:
  s = str(raw_path or "").strip()
  if not s:
    return None
  p = Path(s)
  if p.is_absolute():
    return p if p.exists() else None
  if bp_dir is not None:
    cand = (bp_dir / p).resolve()
    if cand.exists():
      return cand
  return p.resolve() if p.exists() else None


def _evaluate_image_policy(
    blueprint: dict[str, Any],
    bp_dir: Path | None,
    media_manifest: dict[str, Any] | None = None,
    agent_model: str = "",
) -> dict[str, Any]:
  """Enforce the 5 hard visual/editability rules across any blueprint:
  1. At least ceil(N * 2 / 5) slides (40%) must embed existing images.
  2. AI self-drawn images: ONLY Gemini or GPT allowed; max 2 per deck; NEVER on slide 1 or slide N.
  3. Slide 1 (cover) & Slide N (closing) MUST use real searched/user photos (non-AI) as backdrop.
  """
  slides = list(blueprint.get("slides") or [])
  total = len(slides)
  required_image_slides = math.ceil(total * 2 / 5) if total > 0 else 0
  top_agent = str(agent_model or blueprint.get("agent_model") or blueprint.get("model") or "").strip()

  # Index media.json provenance by path & basename
  media_lookup: dict[str, dict[str, Any]] = {}
  for item in (media_manifest or {}).get("items", []):
    if not isinstance(item, dict):
      continue
    for k in ("local_path", "abs_path"):
      v = str(item.get(k) or "").strip()
      if v:
        media_lookup[v] = item
        media_lookup[Path(v).name] = item

  image_slides: set[int] = set()
  real_photo_slides: set[int] = set()
  ai_images: list[dict[str, Any]] = []
  missing_files: list[dict[str, Any]] = []
  violations: list[dict[str, Any]] = []
  seen_ai_keys: set[tuple[int, str]] = set()

  def _inspect_slot(
      sidx: int,
      field: str,
      raw_path: Any,
      explicit_src: Any = "",
      explicit_gen: Any = "",
  ) -> None:
    if not isinstance(raw_path, str) or not raw_path.strip():
      return
    s_path = raw_path.strip()
    resolved = _resolve_bp_image_file(s_path, bp_dir)
    if resolved is None:
      missing_files.append({"slide": sidx, "field": field, "path": s_path})
      return

    m_item = media_lookup.get(s_path) or media_lookup.get(resolved.name) or {}
    src = str(explicit_src or m_item.get("source") or m_item.get("image_source") or "").strip().lower()
    gen = str(explicit_gen or m_item.get("generator_model") or m_item.get("image_generator") or "").strip()

    stem_low = resolved.stem.lower()
    is_ai = (src in _AI_SOURCE_TAGS) or any(stem_low.startswith(pfx) for pfx in _AI_FILENAME_PREFIXES)
    if is_ai and not gen:
      if src in ("gemini", "imagen", "nano-banana"):
        gen = src
      elif src in ("gpt", "dall-e", "dalle", "openai"):
        gen = src
      elif stem_low.startswith(("gemini_", "imagen_")):
        gen = "gemini"
      elif stem_low.startswith(("gpt_", "dalle_", "dall_e_")):
        gen = "gpt"
      elif top_agent:
        gen = top_agent

    image_slides.add(sidx)
    if is_ai:
      k_ai = (sidx, str(resolved))
      if k_ai not in seen_ai_keys:
        seen_ai_keys.add(k_ai)
        ai_images.append({"slide": sidx, "field": field, "path": resolved.name, "generator_model": gen or "undeclared"})
      if not gen:
        violations.append({
            "slide": sidx, "type": "AI_IMAGE_GENERATOR_UNDECLARED", "field": field,
            "fix": "AI 自绘图片必须标明 image_generator 为 'gemini' 或 'gpt'；非 Gemini/GPT 模型禁止自绘，请改用真实搜图。",
        })
      elif not _is_allowed_ai_image_model(gen):
        violations.append({
            "slide": sidx, "type": "AI_IMAGE_MODEL_FORBIDDEN", "field": field, "model": gen,
            "fix": f"仅 Gemini 与 GPT 允许自绘图片，当前模型 '{gen}' 禁止自绘，请全部改为搜索获取的真实摄影图片。",
        })
      if sidx == 1 or sidx == total:
        violations.append({
            "slide": sidx, "type": "AI_IMAGE_FORBIDDEN_ON_COVER_OR_CLOSING", "field": field,
            "fix": f"第 {sidx} 页（封面/结尾）严禁使用 AI 自绘图，必须使用真实摄影图片作为全出血底图。",
        })
    else:
      real_photo_slides.add(sidx)

  for idx, sdata in enumerate(slides, 1):
    ct = sdata.get("content", {}) or {}
    sl_src = sdata.get("image_source") or ct.get("image_source") or ""
    sl_gen = sdata.get("image_generator") or ct.get("image_generator") or ""

    for fld in ("image_path", "bg_image_path", "image_before", "image_after"):
      _inspect_slot(idx, fld, ct.get(fld), sl_src, sl_gen)

    raw_imgs = ct.get("images")
    if isinstance(raw_imgs, list):
      for ki, ent in enumerate(raw_imgs):
        if isinstance(ent, str):
          _inspect_slot(idx, f"images[{ki}]", ent, sl_src, sl_gen)
        elif isinstance(ent, dict):
          _inspect_slot(
              idx, f"images[{ki}]",
              ent.get("image_path") or ent.get("path"),
              ent.get("image_source") or ent.get("source") or sl_src,
              ent.get("image_generator") or ent.get("generator_model") or sl_gen,
          )

    for lkey in ("cards", "fans", "items", "cells"):
      entries = ct.get(lkey)
      if not isinstance(entries, list):
        continue
      for ki, ent in enumerate(entries):
        if isinstance(ent, dict) and ent.get("image_path"):
          _inspect_slot(
              idx, f"{lkey}[{ki}].image_path",
              ent.get("image_path"),
              ent.get("image_source") or ent.get("source") or sl_src,
              ent.get("image_generator") or ent.get("generator_model") or sl_gen,
          )

  if total > 0 and len(image_slides) < required_image_slides:
    violations.append({
        "slide": 0,
        "type": "IMAGE_RATIO_BELOW_TWO_FIFTHS",
        "image_slide_count": len(image_slides),
        "required_image_slides": required_image_slides,
        "total_slides": total,
        "fix": f"任何 PPT 至少有五分之二（2/5 = 40%）的页面插入图片：当前仅 {len(image_slides)}/{total} 页含图，至少需 {required_image_slides} 页（其中首尾必须为真实摄影底图，AI 自绘仅限 Gemini/GPT 且全篇 ≤2 张）。",
    })

  if len(ai_images) > 2:
    violations.append({
        "slide": 0,
        "type": "AI_IMAGE_LIMIT_EXCEEDED",
        "ai_image_count": len(ai_images),
        "max_allowed": 2,
        "fix": f"AI 自绘图片全篇最多 2 张（且不能用于首尾）：当前已使用 {len(ai_images)} 张，请将其余替换为真实搜索图片。",
    })

  if total >= 1 and 1 not in real_photo_slides:
    violations.append({
        "slide": 1,
        "type": "COVER_MISSING_REAL_PHOTO",
        "fix": "PPT 第一页（封面）必须设置真实摄影图片 `content.image_path` 作为全出血底图 + 可编辑艺术字，不能用方框。",
    })

  if total >= 2 and total not in real_photo_slides:
    violations.append({
        "slide": total,
        "type": "CLOSING_MISSING_REAL_PHOTO",
        "fix": f"PPT 最后一页（第 {total} 页结尾）必须设置真实摄影图片 `content.image_path` 作为全出血底图 + 可编辑艺术字，不能用方框（若有参考文献页请置于倒数第二页，尾页固定用 gif_ending）。",
    })

  return {
      "passed": len(violations) == 0,
      "total_slides": total,
      "required_image_slides": required_image_slides,
      "image_slide_count": len(image_slides),
      "image_slides": sorted(image_slides),
      "real_photo_slide_count": len(real_photo_slides),
      "ai_image_count": len(ai_images),
      "ai_images": ai_images,
      "cover_has_real_photo": (1 in real_photo_slides),
      "closing_has_real_photo": (total in real_photo_slides) if total >= 2 else (1 in real_photo_slides),
      "missing_image_files": missing_files,
      "violations": violations,
  }


def _audit_cover_closing_pptx(prs: Any) -> dict[str, Any]:
  """Verify Slide 1 (cover) and Slide N (closing) in compiled PPTX have editable text, photo backdrop, and ZERO boxes."""
  if len(prs.slides) == 0:
    return {"passed": True, "checked_slides": [], "forbidden_boxes": [], "missing_editable_text": [], "missing_backdrop_pic": []}

  check_indices = [0] if len(prs.slides) == 1 else [0, len(prs.slides) - 1]
  forbidden_boxes: list[dict[str, Any]] = []
  missing_editable_text: list[int] = []
  missing_backdrop_pic: list[int] = []

  for idx0 in check_indices:
    sl = prs.slides[idx0]
    snum = idx0 + 1
    pic_count = 0
    text_count = 0
    for sh in sl.shapes:
      nm = str(getattr(sh, "name", "") or "")
      w_px = sh.width / 6350.0
      h_px = sh.height / 6350.0
      l_px = sh.left / 6350.0
      t_px = sh.top / 6350.0

      if sh.shape_type == 13:  # PICTURE
        if not nm.startswith("!!fx_"):
          pic_count += 1
        continue
      if sh.has_text_frame and sh.text_frame.text.strip():
        text_count += 1
      # Flag any visible rectangular/rounded-rect box on cover/closing (excluding full-bleed scrim, thin hairlines <=16px, and decorative fx_ / offscreen Morph anchors)
      if sh.shape_type == 1:  # AUTO_SHAPE
        if nm.startswith(("!!fx_", "fx_")) or nm in ("backdrop_scrim", "bg_canvas"):
          continue
        if l_px >= 1920 or t_px >= 1080 or (l_px + w_px) <= 0 or (t_px + h_px) <= 0:
          continue
        is_full_canvas = (w_px >= 1880 and h_px >= 1040)
        is_hairline_or_bar = (w_px <= 16.0 or h_px <= 16.0)
        if not is_full_canvas and not is_hairline_or_bar:
          forbidden_boxes.append({
              "slide": snum, "shape": nm or "auto_shape",
              "w_px": round(w_px, 1), "h_px": round(h_px, 1),
          })

    if text_count == 0:
      missing_editable_text.append(snum)
    if pic_count == 0:
      missing_backdrop_pic.append(snum)

  return {
      "passed": (len(forbidden_boxes) == 0 and len(missing_editable_text) == 0),
      "checked_slides": [i + 1 for i in check_indices],
      "forbidden_boxes": forbidden_boxes,
      "missing_editable_text": missing_editable_text,
      "missing_backdrop_pic": missing_backdrop_pic,
  }


# ==========================================================
# Subcommand 4: validate-blueprint (28 Archetypes + List Slots + Transitions)
# ==========================================================
def _check_transition_spec(raw_tr: Any, valid_ids: set[str]) -> tuple[bool, str]:
  if raw_tr is None:
    return True, ""
  if isinstance(raw_tr, dict):
    tid = raw_tr.get("transition_id") or raw_tr.get("type") or raw_tr.get("id")
    if tid is None:
      return True, ""
    tid_s = str(tid).strip()
  else:
    tid_s = str(raw_tr).strip()
  if not tid_s:
    return True, ""
  if tid_s in valid_ids or tid_s.lower() in valid_ids:
    return True, tid_s
  return False, tid_s


def cmd_validate_blueprint(args: argparse.Namespace) -> None:
  bp_path = Path(args.blueprint)
  do_fix = bool(getattr(args, "fix", False) or getattr(args, "auto_fix", False))
  blueprint, repairs = load_json_tolerant(bp_path, auto_fix=True)

  blacklist = json.loads((REFS_DIR / "prompt_leak_blacklist.json").read_text(encoding="utf-8"))
  leak_terms = blacklist.get("production_leak_terms", [])

  errors: list[dict[str, Any]] = []
  warnings: list[dict[str, Any]] = []
  cited_nums: set[str] = set()
  ref_nums: set[str] = set()

  def check_str(sidx: int, field: str, val: Any, limit: int | None = None) -> None:
    if not isinstance(val, str):
      return
    for lt in leak_terms:
      if lt in val:
        errors.append({"slide": sidx, "type": "PROMPT_LEAK", "field": field, "term": lt, "fix": f"移除或改写 '{lt}'，若为放映操作说明请移至 slide.notes。"})
    if limit is not None:
      w = text_weight(val)
      if w > limit:
        excess_hz = math.ceil((w - limit) / 2)
        errors.append({
            "slide": sidx, "type": "TEXT_OVERFLOW_RISK", "field": field,
            "units": w, "limit": limit, "excess_units": w - limit, "excess_hanzi": excess_hz,
            "fix": f"第 {sidx} 页字段 '{field}' 超长（{w}/{limit} 单位，超出约 {excess_hz} 个汉字），请精简至 {limit // 2} 汉字内。",
        })
    for m in re.findall(r"\[(\d+)\]", val):
      cited_nums.add(m)

  slides = blueprint.get("slides", [])
  if not slides:
    errors.append({"slide": 0, "type": "EMPTY_DECK", "fix": "slides 数组为空"})

  valid_eff_ids = {e["id"] for e in load_effects()}
  valid_tr_ids = _valid_transition_ids()
  req_data = None
  if args.requirement and Path(args.requirement).exists():
    req_data, _ = load_json_tolerant(Path(args.requirement), auto_fix=True)
  target_player = (req_data or {}).get("target_player") or blueprint.get("target_player") or "office"
  is_wps = target_player.lower() == "wps"
  reg_raw = (req_data or {}).get("register") or blueprint.get("register")
  reg_id, reg_ok = render_engine.normalize_register(reg_raw)
  if reg_raw and not reg_ok:
    warnings.append({"type": "UNKNOWN_REGISTER", "raw": reg_raw, "fallback": reg_id, "allowed": list(render_engine.CANONICAL_REGISTERS.keys())})

  total_slides = len(slides)
  recent_effs: set[str] = set()
  for idx, sdata in enumerate(slides, 1):
    for eid in (sdata.get("effects") or []):
      if str(eid) not in valid_eff_ids:
        warnings.append({"slide": idx, "type": "UNKNOWN_EFFECT_ID", "effect": eid, "fix": "请从 references/effects_60.json 中选择标准 ID。"})

    tr_ok, bad_tr = _check_transition_spec(sdata.get("transition"), valid_tr_ids)
    if not tr_ok:
      errors.append({
          "slide": idx, "type": "UNKNOWN_TRANSITION_ID", "transition": bad_tr,
          "fix": f"转场 '{bad_tr}' 不在 transitions_catalog.json 中；运行 list-transitions 查询合法 ID。",
      })

    recent_effs = render_engine.resolve_slide_effects(
        idx - 1, total_slides, sdata, blueprint, req_data, is_wps=is_wps, recent_effects=recent_effs,
    )

    arch = sdata.get("archetype", "")
    if arch not in SLOT_LIMITS:
      suggested = ARCHETYPE_ALIASES.get(str(arch).lower())
      errors.append({
          "slide": idx, "type": "UNKNOWN_ARCHETYPE", "archetype": arch,
          "suggested": suggested or "",
          "fix": f"未知版式 '{arch}'" + (f"，可改为 '{suggested}'" if suggested else f"，请从 28 套规范版式中选择（运行 list-archetypes 查看）。"),
      })
      continue

    ct = sdata.get("content", {}) or {}
    for fld, lim in SLOT_LIMITS[arch].items():
      check_str(idx, fld, ct.get(fld, ""), lim)
    check_str(idx, "section", sdata.get("section", ""), 68)
    check_str(idx, "footnote", sdata.get("footnote", ""), 190)

    # Validate ALL list slots dynamically from archetypes.LIST_SLOT_LIMITS
    for list_key, sub_limits in LIST_SLOT_LIMITS.items():
      raw_list = ct.get(list_key)
      if not isinstance(raw_list, list):
        continue
      for k, entry in enumerate(raw_list):
        if isinstance(entry, str):
          lim_s = sub_limits.get("_str")
          if lim_s is not None:
            check_str(idx, f"{list_key}[{k}]", entry, lim_s)
          continue
        if not isinstance(entry, dict):
          continue
        if list_key == "items" and "citation" in entry:
          m = re.search(r"(\d+)", str(entry.get("num", "")))
          if m:
            ref_nums.add(m.group(1))
        for sk, slim in sub_limits.items():
          if sk == "_str":
            continue
          if sk == "_mod":
            mods = entry.get("modules")
            if isinstance(mods, list):
              for mi, mval in enumerate(mods):
                if isinstance(mval, str):
                  check_str(idx, f"{list_key}[{k}].modules[{mi}]", mval, slim)
            continue
          val = entry.get(sk)
          if isinstance(val, str):
            check_str(idx, f"{list_key}[{k}].{sk}", val, slim)
          elif isinstance(val, list) and sk == "items":
            joined = "；".join(str(x) for x in val)
            check_str(idx, f"{list_key}[{k}].{sk}", joined, slim)

    if arch == "data_table_clean":
      if not isinstance(ct.get("headers"), list) or not ct.get("headers"):
        warnings.append({"slide": idx, "type": "EMPTY_TABLE_HEADERS", "fix": "data_table_clean 建议提供 headers 数组。"})
      if not isinstance(ct.get("rows"), list) or not ct.get("rows"):
        warnings.append({"slide": idx, "type": "EMPTY_TABLE_ROWS", "fix": "data_table_clean 建议提供 rows 二维数组。"})

  missing_refs = sorted(cited_nums - ref_nums, key=int) if cited_nums else []
  if missing_refs and ref_nums:
    warnings.append({"type": "MISSING_REF_ENTRIES", "missing": missing_refs, "fix": "正文/脚注引用了编号，但末尾 references_grid 中缺少对应条目"})

  wd_val = resolve_workdir(Path(args.output))
  val_media = _auto_load_media("", bp_path, wd_val)
  image_policy = _evaluate_image_policy(
      blueprint, bp_path.resolve().parent, media_manifest=val_media,
      agent_model=getattr(args, "agent_model", ""),
  )
  if not getattr(args, "skip_image_policy", False):
    for v in image_policy["violations"]:
      errors.append(v)

  applied_copy = ""
  if do_fix:
    heal = _heal_blueprint_copy(blueprint, trim_long_body=True)
    if getattr(args, "in_place", False):
      bp_path.write_text(json.dumps(blueprint, ensure_ascii=False, indent=2), encoding="utf-8")
      applied_copy = str(bp_path)
    else:
      wd = resolve_workdir(Path(args.output))
      ap = wd / f"{bp_path.stem}.applied.json"
      ap.write_text(json.dumps(blueprint, ensure_ascii=False, indent=2), encoding="utf-8")
      applied_copy = str(ap)
    if heal["trim_log"]:
      warnings.append({"type": "APPLIED_TRIMS", "trim_log": heal["trim_log"]})

  rubric_coverage: list[dict[str, Any]] = []
  if args.requirement and Path(args.requirement).exists():
    req, _ = load_json_tolerant(Path(args.requirement), auto_fix=True)
    all_text = json.dumps(blueprint, ensure_ascii=False)
    for rp in req.get("rubric_points", []):
      cleaned_rp = re.sub(r"(?:包含|结合|体现|以及|原文精神|的|或|与|和)", " ", rp)
      tokens: list[str] = []
      for seg in re.findall(r"[A-Za-z0-9]{2,}|[\u4e00-\u9fff]{2,}", cleaned_rp):
        if seg.isascii() or len(seg) <= 3:
          if seg not in tokens:
            tokens.append(seg)
        else:
          for bg in (seg[i : i + 2] for i in range(len(seg) - 1)):
            if bg not in tokens:
              tokens.append(bg)
      matched = sum(1 for tk in tokens if tk in all_text)
      rubric_coverage.append({"rubric": rp, "token_hits": f"{matched}/{len(tokens)}", "likely_covered": matched > 0})

  report = {
      "valid": len(errors) == 0,
      "read_only_source": not bool(getattr(args, "in_place", False)),
      "applied_copy": applied_copy,
      "slide_count": len(slides),
      "register": reg_id,
      "json_repairs_applied": repairs,
      "error_count": len(errors),
      "warning_count": len(warnings),
      "image_policy": image_policy,
      "errors": errors,
      "warnings": warnings,
      "rubric_coverage": rubric_coverage,
  }
  write_json(report, Path(args.output))
  if not report["valid"]:
    sys.exit(1)


# ==========================================================
# Subcommand 5 & 6: build-pptx & patch-slide
# ==========================================================
def _resolve_template_for_build(
    args: argparse.Namespace,
    bp: dict[str, Any],
    req: dict[str, Any] | None,
    seed_val: int | None = None,
) -> dict[str, Any]:
  cli_fam = getattr(args, "family", "")
  tpl_id = getattr(args, "template", "") or (None if cli_fam else (bp.get("template_id") or (req or {}).get("template_id")))
  fam = cli_fam or bp.get("style_family") or bp.get("family") or (req or {}).get("style_family") or (req or {}).get("family")
  disc = (req or {}).get("discipline") or bp.get("discipline")
  seed_txt = bp.get("deck_title") or bp.get("topic") or (req or {}).get("topic") or ""
  rng = random.Random(seed_val) if seed_val is not None else None
  return find_template(tpl_id, disc, seed_text=seed_txt, family=fam, rng=rng)


def _auto_load_media(explicit_media: str, bp_path: Path, wd: Path) -> dict[str, Any] | None:
  if explicit_media and Path(explicit_media).exists():
    data, _ = load_json_tolerant(Path(explicit_media), auto_fix=True)
    return data
  merged_items: list[dict[str, Any]] = []
  seen_paths: set[str] = set()
  for cand_dir in (wd, bp_path.parent):
    if not cand_dir.exists():
      continue
    for mp in sorted(cand_dir.glob("media*.json")):
      try:
        d, _ = load_json_tolerant(mp, auto_fix=True)
        for it in d.get("items", []):
          k = str(it.get("abs_path") or it.get("local_path") or it.get("source_url") or "")
          if k and k not in seen_paths:
            seen_paths.add(k)
            merged_items.append(it)
      except Exception:
        pass
  return {"items": merged_items} if merged_items else None


def _load_build_inputs(args: argparse.Namespace) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any] | None, dict[str, Any] | None, int]:
  bp_path = Path(args.blueprint)
  bp, _ = load_json_tolerant(bp_path, auto_fix=True)
  req = None
  if getattr(args, "requirement", None) and Path(args.requirement).exists():
    req, _ = load_json_tolerant(Path(args.requirement), auto_fix=True)
  seed_val, _ = render_engine.resolve_effect_seed(bp, req, cli_seed=getattr(args, "seed", None))
  tpl = _resolve_template_for_build(args, bp, req, seed_val=seed_val)
  wd = resolve_workdir(Path(args.output), getattr(args, "workdir", ""), getattr(args, "task_id", ""))
  media = _auto_load_media(getattr(args, "media", ""), bp_path, wd)
  return bp, tpl, req, media, seed_val


def cmd_build_pptx(args: argparse.Namespace) -> None:
  bp, tpl, req, media, seed_val = _load_build_inputs(args)
  wd = resolve_workdir(Path(args.output), getattr(args, "workdir", ""), getattr(args, "task_id", ""))
  v2_opts = _resolve_v2_options(args, bp, req)
  res = render_engine.compile_deck_pptx(
      bp, tpl, req, Path(args.output), media,
      workdir=wd,
      bp_dir=Path(args.blueprint).resolve().parent,
      effect_seed=seed_val,
      transition_mode=getattr(args, "transition", "auto"),
      transition_dur_ms=getattr(args, "transition_duration", None),
      transition_preset=v2_opts["transition_preset"],
      cinema_bridges=v2_opts["cinema_bridges"],
      chrome_style=v2_opts["chrome_style"],
      anim_mode=v2_opts["anim_mode"],
      palette_rhythm=v2_opts["palette_rhythm"],
      pace=v2_opts["pace"],
      density=v2_opts["density"],
      wordart_mode=v2_opts["wordart_mode"],
  )
  print(
      f"Success! Built PPTX: {res['output']} "
      f"({res['slide_count']} slides / {res['pptx_slide_count']} total w/ {res['bridge_count']} bridges, "
      f"preset={res['transition_preset']}, pace={res['pace']}, density={res['density']}, wordart={res['wordart_mode']}, chrome={res['chrome_style']}, anim={res['anim_mode']}, seed={res['effect_seed']})"
  )


def cmd_patch_slide(args: argparse.Namespace) -> None:
  bp, tpl, req, _, seed_val = _load_build_inputs(args)
  wd = resolve_workdir(Path(args.output), getattr(args, "workdir", ""), getattr(args, "task_id", ""))
  v2_opts = _resolve_v2_options(args, bp, req)
  res = render_engine.patch_single_slide_pptx(
      Path(args.pptx), bp, tpl, req, args.slide, Path(args.output),
      workdir=wd,
      bp_dir=Path(args.blueprint).resolve().parent,
      effect_seed=seed_val,
      transition_mode=getattr(args, "transition", "auto"),
      transition_dur_ms=getattr(args, "transition_duration", None),
      transition_preset=v2_opts["transition_preset"],
      cinema_bridges=v2_opts["cinema_bridges"],
      chrome_style=v2_opts["chrome_style"],
      anim_mode=v2_opts["anim_mode"],
      palette_rhythm=v2_opts["palette_rhythm"],
      pace=v2_opts["pace"],
      density=v2_opts["density"],
      wordart_mode=v2_opts["wordart_mode"],
  )
  print(f"Success! Patched slide {res['patched_slide']} ({res['archetype']}) -> {res['output']}")


def _trim_to_weight(text: str, limit: int) -> str:
  if text_weight(text) <= limit:
    return text
  cur: list[str] = []
  w = 0
  for ch in str(text):
    cw = 0 if ch in ("\n", "\r") else (2 if ord(ch) > 127 else 1)
    if w + cw > max(4, limit - 2):
      break
    cur.append(ch)
    w += cw
  out = "".join(cur).rstrip(" ，、；：,:;-—")
  return out or str(text)[: max(1, limit // 2)]


def _heal_blueprint_copy(bp: dict[str, Any], trim_long_body: bool = False) -> dict[str, Any]:
  """Self-heal aliased archetypes and prompt leaks into an isolated copy (covers all 28 layouts & list slots)."""
  aliased: list[dict[str, Any]] = []
  stripped_leaks = 0
  trim_log: list[dict[str, Any]] = []
  try:
    blacklist = json.loads((REFS_DIR / "prompt_leak_blacklist.json").read_text(encoding="utf-8"))
    leak_terms = blacklist.get("production_leak_terms", [])
  except Exception:
    leak_terms = []

  for sidx, sdata in enumerate(bp.get("slides", []), 1):
    arch = str(sdata.get("archetype", "three_pillars")).strip()
    if arch not in SLOT_LIMITS:
      mapped = resolve_archetype(arch, default="three_pillars")
      aliased.append({"slide": sidx, "from": arch, "to": mapped})
      sdata["archetype"] = mapped
      arch = mapped
    ct = sdata.setdefault("content", {})
    for k, v in list(ct.items()):
      if isinstance(v, str):
        for lt in leak_terms:
          if lt in v:
            v = v.replace(lt, "").strip()
            stripped_leaks += 1
        ct[k] = v

    if trim_long_body:
      for fld, lim in SLOT_LIMITS.get(arch, {}).items():
        if fld in STRICT_SHORT_SLOTS:
          continue
        v = ct.get(fld)
        if isinstance(v, str) and text_weight(v) > lim:
          new_v = _trim_to_weight(v, lim)
          trim_log.append({"slide": sidx, "field": fld, "orig_units": text_weight(v), "limit": lim, "original": v, "trimmed": new_v})
          ct[fld] = new_v

      for list_key, sub_limits in LIST_SLOT_LIMITS.items():
        entries = ct.get(list_key)
        if not isinstance(entries, list):
          continue
        for ei, entry in enumerate(entries):
          if isinstance(entry, str) and "_str" in sub_limits:
            lim_s = sub_limits["_str"]
            if text_weight(entry) > lim_s:
              new_s = _trim_to_weight(entry, lim_s)
              trim_log.append({"slide": sidx, "field": f"{list_key}[{ei}]", "orig_units": text_weight(entry), "limit": lim_s, "original": entry, "trimmed": new_s})
              entries[ei] = new_s
          elif isinstance(entry, dict):
            for sk, slim in sub_limits.items():
              if sk.startswith("_") or sk in _STRICT_LIST_SUBKEYS:
                continue
              sv = entry.get(sk)
              if isinstance(sv, str) and text_weight(sv) > slim:
                new_sv = _trim_to_weight(sv, slim)
                trim_log.append({"slide": sidx, "field": f"{list_key}[{ei}].{sk}", "orig_units": text_weight(sv), "limit": slim, "original": sv, "trimmed": new_sv})
                entry[sk] = new_sv
  return {"aliased_archetypes": aliased, "stripped_leaks": stripped_leaks, "trim_log": trim_log}


def cmd_auto_build(args: argparse.Namespace) -> None:
  bp_path = Path(args.blueprint)
  bp_orig, repairs = load_json_tolerant(bp_path, auto_fix=True)
  bp = json.loads(json.dumps(bp_orig))

  req = None
  if args.requirement and Path(args.requirement).exists():
    req, _ = load_json_tolerant(Path(args.requirement), auto_fix=True)
  if args.player:
    bp["target_player"] = args.player
    if req is not None:
      req["target_player"] = args.player
  if args.editable_titles:
    bp["editable_titles"] = True
    if req is not None:
      req["editable_titles"] = True
  if getattr(args, "allow_playful", False):
    bp["allow_playful"] = True

  out_pptx = Path(args.output)
  wd = resolve_workdir(out_pptx, getattr(args, "workdir", ""), getattr(args, "task_id", ""))

  _emit_stage("1/4 validate", f"Checking blueprint {bp_path.name} (workdir={wd.name})")
  slides = bp.get("slides", [])
  if not slides:
    print(json.dumps({"compiled": False, "qa_passed": False, "stage": "validate", "repairs": repairs, "errors": [{"slide": 0, "type": "EMPTY_DECK"}]}, ensure_ascii=False))
    sys.exit(1)

  heal_stats = {"aliased_archetypes": [], "stripped_leaks": 0, "trim_log": []}
  if not getattr(args, "strict", False):
    heal_stats = _heal_blueprint_copy(bp, trim_long_body=bool(getattr(args, "auto_trim", False)))

  errors: list[dict[str, Any]] = []
  valid_tr_ids = _valid_transition_ids()
  for idx, sdata in enumerate(bp.get("slides", []), 1):
    arch = sdata.get("archetype", "")
    if arch not in SLOT_LIMITS:
      errors.append({"slide": idx, "type": "UNKNOWN_ARCHETYPE", "archetype": arch})
      continue
    tr_ok, bad_tr = _check_transition_spec(sdata.get("transition"), valid_tr_ids)
    if not tr_ok:
      errors.append({"slide": idx, "type": "UNKNOWN_TRANSITION_ID", "transition": bad_tr})
    ct = sdata.get("content", {}) or {}
    for fld, lim in SLOT_LIMITS[arch].items():
      v = ct.get(fld, "")
      if isinstance(v, str) and text_weight(v) > lim:
        if getattr(args, "strict", False) or fld in STRICT_SHORT_SLOTS:
          excess_hz = math.ceil((text_weight(v) - lim) / 2)
          errors.append({
              "slide": idx, "type": "TEXT_OVERFLOW_RISK", "field": fld,
              "units": text_weight(v), "limit": lim, "excess_hanzi": excess_hz,
              "fix": f"第 {idx} 页 '{fld}' 超出上限（{text_weight(v)}/{lim} units，超出约 {excess_hz} 汉字），请缩短，拒绝静默截断。",
          })
  media = _auto_load_media(getattr(args, "media", ""), bp_path, wd)
  image_policy = _evaluate_image_policy(
      bp, bp_path.resolve().parent, media_manifest=media,
      agent_model=getattr(args, "agent_model", ""),
  )
  if not getattr(args, "skip_image_policy", False):
    for v in image_policy["violations"]:
      errors.append(v)
  if errors:
    print(json.dumps({"compiled": False, "qa_passed": False, "stage": "validate", "repairs": repairs, "image_policy": image_policy, "errors": errors[:12]}, ensure_ascii=False))
    sys.exit(1)

  applied_bp_path = wd / "blueprint.applied.json"
  applied_bp_path.write_text(json.dumps(bp, ensure_ascii=False, indent=2), encoding="utf-8")

  _emit_stage("2/4 compile", "Running 3-pass v2 compiler (28 layouts + 4-gen transitions + p:timing)")
  seed_val, seed_source = render_engine.resolve_effect_seed(bp, req, cli_seed=getattr(args, "seed", None))
  tpl = _resolve_template_for_build(args, bp, req, seed_val=seed_val)
  v2_opts = _resolve_v2_options(args, bp, req)

  build_res = render_engine.compile_deck_pptx(
      bp, tpl, req, out_pptx, media,
      workdir=wd,
      bp_dir=bp_path.resolve().parent,
      effect_seed=seed_val,
      transition_mode=getattr(args, "transition", "auto"),
      transition_dur_ms=getattr(args, "transition_duration", None),
      transition_preset=v2_opts["transition_preset"],
      cinema_bridges=v2_opts["cinema_bridges"],
      chrome_style=v2_opts["chrome_style"],
      anim_mode=v2_opts["anim_mode"],
      palette_rhythm=v2_opts["palette_rhythm"],
      pace=v2_opts["pace"],
      density=v2_opts["density"],
      wordart_mode=v2_opts["wordart_mode"],
  )
  build_res["seed_source"] = seed_source

  _emit_stage("3/4 audit", "Running 10-dimension QA + PowerPoint 2024 COM / geometry checks")
  audit_tmp = wd / "audit_report.json"
  aud_ns = argparse.Namespace(
      pptx=str(out_pptx),
      blueprint=str(applied_bp_path),
      bp_dir=str(bp_path.resolve().parent),
      requirement=args.requirement or "",
      template=tpl["id"],
      media=getattr(args, "media", ""),
      agent_model=getattr(args, "agent_model", ""),
      skip_image_policy=bool(getattr(args, "skip_image_policy", False)),
      workdir=str(wd),
      task_id="",
      no_com=bool(args.no_com),
      output=str(audit_tmp),
  )
  cmd_audit_pptx(aud_ns, build_meta=build_res)
  aud = json.loads(audit_tmp.read_text(encoding="utf-8"))

  _emit_stage("4/4 report", "Writing build_report.json")
  build_report_path = wd / "build_report.json"
  full_report = {
      "compiled": True,
      "qa_passed": bool(aud.get("passed")),
      "visual_review_required": bool(aud.get("visual_review_required", False)),
      "qa_level": aud.get("qa_level", "geometry_only"),
      "pptx": build_res["output"],
      "pptx_size_mb": aud.get("pptx_size_mb", 0),
      "best_player": build_res["best_player"],
      "workdir": str(wd),
      "applied_blueprint": str(applied_bp_path),
      "rendered_slides_dir": aud.get("com_audit", {}).get("rendered_dir", ""),
      "template": tpl["id"],
      "register": build_res["register"],
      "register_recognized": build_res["register_recognized"],
      "effect_seed": build_res["effect_seed"],
      "seed_source": seed_source,
      "transition_preset": build_res["transition_preset"],
      "pace": build_res["pace"],
      "density": build_res["density"],
      "wordart_mode": build_res["wordart_mode"],
      "chrome_style": build_res["chrome_style"],
      "anim_mode": build_res["anim_mode"],
      "palette_rhythm": build_res["palette_rhythm"],
      "cinema_bridges": build_res["cinema_bridges"],
      "bridge_count": build_res["bridge_count"],
      "typography_profile": build_res.get("typography_profile", {}),
      "slide_transitions": build_res.get("slide_transitions", []),
      "repairs": repairs,
      "heal": heal_stats,
      "downsampled_images": build_res.get("downsampled_images", []),
      "empty_image_slots": build_res.get("empty_image_slots", []),
      "slide_effects": build_res.get("slide_effects", []),
      "audit": aud,
  }
  build_report_path.write_text(json.dumps(full_report, ensure_ascii=False, indent=2), encoding="utf-8")

  summary = {
      "ok": bool(aud.get("passed")),
      "compiled": True,
      "qa_passed": bool(aud.get("passed")),
      "visual_review_required": bool(aud.get("visual_review_required", False)),
      "qa_level": aud.get("qa_level", "geometry_only"),
      "pptx": build_res["output"],
      "pptx_size_mb": aud.get("pptx_size_mb", 0),
      "slides": build_res["slide_count"],
      "pptx_slides": build_res["pptx_slide_count"],
      "bridge_count": build_res["bridge_count"],
      "template": tpl["id"],
      "player": build_res["target_player"],
      "best_player": build_res["best_player"],
      "transition_preset": build_res["transition_preset"],
      "pace": build_res["pace"],
      "density": build_res["density"],
      "wordart_mode": build_res["wordart_mode"],
      "chrome_style": build_res["chrome_style"],
      "anim_mode": build_res["anim_mode"],
      "palette_rhythm": build_res["palette_rhythm"],
      "seed": build_res["effect_seed"],
      "seed_source": seed_source,
      "overflow": aud.get("overflow_count", 0),
      "tight": aud.get("tight_box_count", 0),
      "leaks": aud.get("leak_hits", 0),
      "missing_ea": aud.get("missing_ea_font_count", 0),
      "transitions_summary": aud.get("transitions_audit", {}).get("distribution", {}),
      "animated_slides": aud.get("animation_audit", {}).get("animated_slide_count", 0),
      "orphan_morph_slides": aud.get("morph_audit", {}).get("orphan_morph_slides", []),
      "unique_archetypes": aud.get("diversity_audit", {}).get("unique_archetypes", 0),
      "missing_local_fonts": aud.get("font_authenticity", {}).get("missing_local_fonts", []),
      "image_policy_passed": aud.get("image_policy", {}).get("passed", True),
      "image_slides": f"{aud.get('image_policy', {}).get('image_slide_count', 0)}/{aud.get('image_policy', {}).get('total_slides', 0)} (min {aud.get('image_policy', {}).get('required_image_slides', 0)})",
      "ai_image_count": aud.get("image_policy", {}).get("ai_image_count", 0),
      "cover_closing_boxes": len(aud.get("cover_closing_audit", {}).get("forbidden_boxes", [])),
      "wordart_shapes": aud.get("style_energy_audit", {}).get("wordart_shape_count", 0),
      "content_boxes": aud.get("style_energy_audit", {}).get("visible_content_boxes", 0),
      "empty_image_slots": len(build_res.get("empty_image_slots", [])),
      "downsampled_images": len(build_res.get("downsampled_images", [])),
      "build_report": str(build_report_path),
      "rendered_dir": aud.get("com_audit", {}).get("rendered_dir", ""),
  }
  print(json.dumps(summary, ensure_ascii=False))
  if not summary["qa_passed"]:
    sys.exit(1)


# ==========================================================
# Subcommand 7: audit-pptx (10-Dimension Automated QA Gate)
# ==========================================================
def _local_tag(tag: str) -> str:
  return tag.split("}", 1)[-1] if "}" in tag else tag


def _parse_slide_transition(xml_str: str) -> tuple[str, str, str]:
  """Inspect Choice branch of a slide's transition XML. Returns (bucket, tag_name, option)."""
  NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
  NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
  NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
  NS_P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
  NS_P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"

  try:
    root = ET.fromstring(xml_str)
  except ET.ParseError:
    return ("none", "", "")

  trans_el = None
  for child in root:
    if child.tag == f"{{{NS_P}}}transition":
      trans_el = child
      break
    if child.tag == f"{{{NS_MC}}}AlternateContent":
      choice = child.find(f"{{{NS_MC}}}Choice")
      if choice is not None:
        cand = choice.find(f"{{{NS_P}}}transition")
        if cand is not None:
          trans_el = cand
          break
      fb = child.find(f"{{{NS_MC}}}Fallback")
      if fb is not None:
        cand = fb.find(f"{{{NS_P}}}transition")
        if cand is not None:
          trans_el = cand
          break

  if trans_el is None:
    return ("none", "", "")

  for sub in trans_el:
    ltag = _local_tag(sub.tag)
    if sub.tag.startswith(f"{{{NS_P159}}}") and ltag == "morph":
      return ("p159_morph", "p159:morph", str(sub.get("option", "byObject")))
    if sub.tag.startswith(f"{{{NS_P15}}}") and ltag == "prstTrans":
      return ("p15_prstTrans", f"p15:{sub.get('prst', '')}", "")
    if sub.tag.startswith(f"{{{NS_P14}}}"):
      return ("p14", f"p14:{ltag}", str(sub.get("dir", "")))
    if sub.tag.startswith(f"{{{NS_P}}}") and ltag != "extLst":
      return ("p_std", f"p:{ltag}", str(sub.get("dir", "")))

  return ("none", "", "")


def _audit_slide_timing_xml(xml_str: str, valid_spids: set[str]) -> tuple[bool, list[str], list[str]]:
  """Verify unique cTn/@id values and valid spTgt/@spid targets inside <p:timing>."""
  NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
  try:
    root = ET.fromstring(xml_str)
  except ET.ParseError:
    return (False, [], [])
  timing = root.find(f"{{{NS_P}}}timing")
  if timing is None:
    return (False, [], [])

  seen_ids: set[str] = set()
  dup_ids: list[str] = []
  dangling: list[str] = []

  for el in timing.iter():
    lt = _local_tag(el.tag)
    if lt == "cTn":
      cid = el.get("id")
      if cid is not None:
        if cid in seen_ids:
          dup_ids.append(cid)
        seen_ids.add(cid)
    elif lt == "spTgt":
      spid = el.get("spid")
      if spid and spid not in valid_spids:
        dangling.append(spid)

  return (True, dup_ids, list(dict.fromkeys(dangling)))


def cmd_audit_pptx(args: argparse.Namespace, build_meta: dict[str, Any] | None = None) -> None:
  import zipfile
  from pptx import Presentation

  pptx_path = Path(args.pptx).resolve()
  prs = Presentation(str(pptx_path))
  wd = resolve_workdir(Path(args.output), getattr(args, "workdir", ""), getattr(args, "task_id", ""))
  blacklist = json.loads((REFS_DIR / "prompt_leak_blacklist.json").read_text(encoding="utf-8"))
  leak_terms = blacklist.get("production_leak_terms", [])
  banned_trans_tags = set(transition_choreographer.load_catalog().get("blacklist_legacy_tags", []))

  req = None
  if args.requirement and Path(args.requirement).exists():
    req, _ = load_json_tolerant(Path(args.requirement), auto_fix=True)
  bp = None
  if args.blueprint and Path(args.blueprint).exists():
    bp, _ = load_json_tolerant(Path(args.blueprint), auto_fix=True)

  tpl_id = getattr(args, "template", "") or (build_meta or {}).get("template") or (bp or {}).get("template_id") or (req or {}).get("template_id")
  tpl = find_template(tpl_id, (req or {}).get("discipline"))
  target_player = (req or {}).get("target_player") or (bp or {}).get("target_player") or "office"
  reg_raw = (req or {}).get("register") or (bp or {}).get("register")
  reg_id, _ = render_engine.normalize_register(reg_raw)
  is_serious_reg = render_engine.CANONICAL_REGISTERS.get(reg_id, {"serious": True})["serious"]

  leaks: list[dict[str, Any]] = []
  typos: list[dict[str, Any]] = []
  small_fonts: list[dict[str, Any]] = []
  missing_ea_fonts: list[dict[str, Any]] = []
  wps_morph_hits: list[int] = []
  geo_overflows: list[dict[str, Any]] = []
  serious_vinyl_leaks: list[int] = []
  dimmed_spotlight_warnings: list[int] = []
  cited_nums: set[str] = set()
  ref_nums: set[str] = set()
  placeholders = ["TODO", "TBD", "Lorem ipsum", "待补充", "在此输入"]

  # 10D tracking buckets
  bridge_slides: list[int] = []
  trans_dist: dict[str, int] = {"p159_morph": 0, "p14": 0, "p15_prstTrans": 0, "p_std": 0, "none": 0}
  blacklisted_trans_hits: list[dict[str, Any]] = []
  per_slide_morph_anchors: list[set[str]] = []
  orphan_morph_slides: list[int] = []
  animated_slide_count = 0
  duplicate_ctn_ids: list[dict[str, Any]] = []
  dangling_spids: list[dict[str, Any]] = []
  used_fonts: set[str] = set()

  def _is_bridge_slide(sl: Any) -> bool:
    try:
      if sl.has_notes_slide:
        return "[AUTO_BRIDGE]" in (sl.notes_slide.notes_text_frame.text or "")
    except Exception:
      pass
    return False

  def _collect_slide_spids_and_bangs(shapes: Any, spids_out: set[str], bangs_out: set[str]) -> None:
    NS_P_CNV = "{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr"
    for sh in shapes:
      nm = str(getattr(sh, "name", "") or "")
      if nm.startswith("!!"):
        bangs_out.add(nm)
      cnv = sh._element.find(f".//{NS_P_CNV}")
      if cnv is not None and cnv.get("id"):
        spids_out.add(str(cnv.get("id")))
      if sh.shape_type == 6:
        _collect_slide_spids_and_bangs(sh.shapes, spids_out, bangs_out)

  def _collect_used_fonts(xml_str: str) -> None:
    try:
      root = ET.fromstring(xml_str)
    except ET.ParseError:
      return
    for el in root.iter():
      lt = _local_tag(el.tag)
      if lt in ("latin", "ea", "cs"):
        tf = (el.get("typeface") or "").strip()
        if tf and not tf.startswith("+"):
          used_fonts.add(tf)

  def scan_shapes(shapes: Any, sidx: int, is_last_content: bool) -> None:
    for sh in shapes:
      if sh.name == "!!vinyl_gif" and is_serious_reg and not ((bp or {}).get("allow_playful") or (req or {}).get("allow_playful")):
        serious_vinyl_leaks.append(sidx)
      if sh.name == "!!spot_veil" and bp:
        slides_l = bp.get("slides", [])
        if sum(1 for s in slides_l if resolve_archetype(s.get("archetype", "")) == "spotlight_steps") == 1:
          dimmed_spotlight_warnings.append(sidx)
      if sh.shape_type == 6:
        scan_shapes(sh.shapes, sidx, is_last_content)
      elif sh.has_text_frame:
        txt = sh.text_frame.text
        if txt.strip():
          # Dim 2: <a:ea> font locking
          if "<a:ea " not in sh._element.xml and "<a:ea>" not in sh._element.xml:
            missing_ea_fonts.append({"slide": sidx, "shape": sh.name, "snippet": txt[:32]})
          # Dim 3: Prompt leaks & placeholder text
          for lt in leak_terms:
            if lt in txt:
              leaks.append({"slide": sidx, "shape": sh.name, "term": lt, "snippet": txt[:60]})
          for ph in placeholders:
            if ph.lower() in txt.lower():
              typos.append({"slide": sidx, "shape": sh.name, "issue": f"placeholder '{ph}'"})
          for m in re.findall(r"\[(\d+)\]", txt):
            cited_nums.add(m)
            if is_last_content:
              ref_nums.add(m)

          # Dim 1 (fallback): geometric text overflow check
          box_w_pt = sh.width / 12700.0
          box_h_pt = sh.height / 12700.0
          max_pt = 12.0
          for p in sh.text_frame.paragraphs:
            for r in p.runs:
              if r.font.size is not None:
                sz = r.font.size.pt
                max_pt = max(max_pt, sz)
                if sz < 10.0:
                  small_fonts.append({"slide": sidx, "shape": sh.name, "pt": round(sz, 1)})
          eff_chars_per_line = max(1.0, (box_w_pt - 4.0) / max_pt)
          est_lines = 0
          ls_val = 1.32
          for p in sh.text_frame.paragraphs:
            if isinstance(p.line_spacing, (int, float)) and 0.9 <= p.line_spacing <= 2.2:
              ls_val = float(p.line_spacing)
          for raw_line in txt.splitlines() or [""]:
            w_chars = sum(1.0 if ord(ch) > 127 else 0.54 for ch in raw_line)
            est_lines += max(1, math.ceil(w_chars / eff_chars_per_line))
          est_h_pt = est_lines * max_pt * ls_val
          if est_h_pt > box_h_pt * 1.18 and box_h_pt > 8:
            geo_overflows.append({
                "slide": sidx, "shape": sh.name,
                "est_h_pt": round(est_h_pt, 1), "box_h_pt": round(box_h_pt, 1),
                "text": txt.replace("\n", " / ")[:48],
            })

  total_pptx_slides = len(prs.slides)
  for si, sl in enumerate(prs.slides, 1):
    is_bridge = _is_bridge_slide(sl)
    if is_bridge:
      bridge_slides.append(si)

    spids_s: set[str] = set()
    bangs_s: set[str] = set()
    _collect_slide_spids_and_bangs(sl.shapes, spids_s, bangs_s)
    per_slide_morph_anchors.append(bangs_s)

    if not is_bridge:
      scan_shapes(sl.shapes, si, is_last_content=(si == total_pptx_slides))

    xml_str = sl._element.xml
    _collect_used_fonts(xml_str)
    if target_player == "wps" and "p159:morph" in xml_str:
      wps_morph_hits.append(si)

    # Dim 4: Transition authenticity
    bucket, tag_name, opt = _parse_slide_transition(xml_str)
    trans_dist[bucket] = trans_dist.get(bucket, 0) + 1
    if tag_name:
      bare_tag = tag_name.split(":", 1)[-1]
      if bare_tag in banned_trans_tags:
        blacklisted_trans_hits.append({"slide": si, "tag": tag_name})

    # Dim 5: Morph anchor validity (for byObject Morph on slide >= 2)
    if bucket == "p159_morph" and opt == "byObject" and si >= 2:
      shared = bangs_s & per_slide_morph_anchors[si - 2]
      if not shared:
        orphan_morph_slides.append(si)

    # Dim 6: <p:timing> animation validity
    has_timing, dup_ids, dang_ids = _audit_slide_timing_xml(xml_str, spids_s)
    if has_timing:
      animated_slide_count += 1
      if dup_ids:
        duplicate_ctn_ids.append({"slide": si, "duplicates": dup_ids})
      if dang_ids:
        dangling_spids.append({"slide": si, "dangling_spids": dang_ids})

  # Dim 7: Layout diversity
  unique_archetypes = 0
  consecutive_dupes: list[dict[str, Any]] = []
  total_bp_slides = 0
  if bp and isinstance(bp.get("slides"), list):
    bp_archs = [resolve_archetype(s.get("archetype", ""), default=str(s.get("archetype", ""))) for s in bp["slides"]]
    total_bp_slides = len(bp_archs)
    unique_archetypes = len(set(bp_archs))
    for i in range(1, len(bp_archs)):
      if bp_archs[i] == bp_archs[i - 1] and bp_archs[i] not in _RELAY_ARCHETYPES:
        consecutive_dupes.append({"slides": [i, i + 1], "archetype": bp_archs[i]})

  # Dim 8: De-AI-ified palette & 3-surface WCAG contrast audit
  palette_audit = design_tokens.audit_template_contrast(tpl)
  wcag_ratios = palette_audit["ratios"]

  # Dim 9: Media bloat & empty image slots
  oversized_media: list[dict[str, Any]] = []
  media_count = 0
  with zipfile.ZipFile(pptx_path) as zf:
    for zi in zf.infolist():
      if zi.filename.startswith("ppt/media/"):
        media_count += 1
        if zi.file_size > 2_000_000:
          oversized_media.append({"file": zi.filename, "mb": round(zi.file_size / (1024 * 1024), 2)})
  pptx_mb = round(pptx_path.stat().st_size / (1024 * 1024), 2)

  # Dim 10: Local font authenticity
  missing_local_fonts = sorted(f for f in used_fonts if not typography_engine.is_font_installed(f))
  installed_used_fonts = sorted(f for f in used_fonts if typography_engine.is_font_installed(f))

  # Optional Windows PowerPoint 2024 COM audit + PNG export
  com_result: dict[str, Any] = {"engine": "geometric_cross_platform", "ran": False}
  com_nonzero_trans_ratio = None
  com_main_seq_total = 0
  if os.name == "nt" and not args.no_com:
    ps1 = SCRIPTS_DIR / "win_ppt_com.ps1"
    com_json = wd / "com_audit_raw.json"
    render_dir = wd / "rendered_slides"
    try:
      proc = subprocess.run(
          ["powershell", "-ExecutionPolicy", "Bypass", "-File", str(ps1), "-Mode", "audit", "-PptxPath", str(pptx_path), "-OutJson", str(com_json), "-RenderDir", str(render_dir)],
          capture_output=True, text=True, timeout=60, check=False,
      )
      if proc.returncode == 0 and com_json.exists():
        com_data = json.loads(com_json.read_text(encoding="utf-8-sig"))
        com_slides = com_data.get("slides", []) or []
        if isinstance(com_slides, dict):
          com_slides = [com_slides]
        if len(com_slides) > 1:
          non_cover = com_slides[1:]
          nz = sum(1 for cs in non_cover if int(cs.get("transition_effect", 0) or 0) != 0)
          com_nonzero_trans_ratio = round(nz / float(len(non_cover)), 3)
        com_main_seq_total = sum(int(cs.get("animations", 0) or 0) for cs in com_slides)
        com_result = {
            "engine": "powerpoint_com",
            "ran": True,
            "ppt_version": com_data.get("ppt_version", ""),
            "bridge_count": com_data.get("bridge_count", len(bridge_slides)),
            "overflow_count": com_data.get("overflow_count", 0),
            "overflows": com_data.get("overflows", []),
            "tight_box_count": com_data.get("tight_count", 0),
            "tight_boxes": com_data.get("tight_items", []),
            "nonzero_transition_ratio": com_nonzero_trans_ratio,
            "main_sequence_total": com_main_seq_total,
            "rendered_dir": str(render_dir),
        }
      else:
        com_result["error"] = (proc.stderr or proc.stdout)[:400]
    except Exception as e:
      com_result["error"] = str(e)

  qa_level = "full_com" if com_result.get("ran") else "geometry_only"
  com_skipped = [] if com_result.get("ran") else ["PowerPoint BoundWidth/Height pixel check", "Slide PNG export", "COM Transition/MainSequence readback"]
  overflow_total = com_result.get("overflow_count", len(geo_overflows)) if com_result.get("ran") else len(geo_overflows)

  empty_slots = (build_meta or {}).get("empty_image_slots", [])
  visual_warnings: list[str] = []
  if serious_vinyl_leaks:
    visual_warnings.append(f"Playful vinyl sticker found on serious register slides: {serious_vinyl_leaks}")
  if dimmed_spotlight_warnings:
    visual_warnings.append(f"Standalone spotlight_steps dimmed veil on slides: {dimmed_spotlight_warnings}")
  if empty_slots:
    visual_warnings.append(f"{len(empty_slots)} image placeholder slots have no photo path (architectural frame rendered).")
  if oversized_media:
    visual_warnings.append(f"{len(oversized_media)} embedded media assets exceed 2 MB.")
  if orphan_morph_slides:
    visual_warnings.append(f"Morph byObject slides without shared '!!' anchor with previous slide: {orphan_morph_slides}")
  if missing_local_fonts:
    visual_warnings.append(f"Fonts referenced in PPTX not detected locally: {missing_local_fonts}")
  if consecutive_dupes:
    visual_warnings.append(f"Consecutive non-relay duplicate archetypes: {consecutive_dupes}")

  timing_valid = (len(duplicate_ctn_ids) == 0 and len(dangling_spids) == 0)

  wordart_shape_count = 0
  visible_content_boxes = 0
  for sl in prs.slides:
    if _is_bridge_slide(sl):
      continue
    for sh in sl.shapes:
      nm = str(getattr(sh, "name", "") or "")
      if sh.has_text_frame and ("a:gradFill" in sh._element.xml) and ("a:outerShdw" in sh._element.xml):
        wordart_shape_count += 1
      elif sh.shape_type == 1:
        if nm.startswith(("!!fx_", "fx_")) or nm in ("backdrop_scrim", "bg_canvas"):
          continue
        w_px = sh.width / 6350.0
        h_px = sh.height / 6350.0
        if w_px >= 120 and h_px >= 80 and not (w_px >= 1880 and h_px >= 1040):
          visible_content_boxes += 1

  # Dim 11: 2/5 Image Density, Gemini/GPT-only AI-Draw Policy & Zero-Box Editable Cover/Closing
  cover_closing_audit = _audit_cover_closing_pptx(prs)
  skip_img_policy = bool(getattr(args, "skip_image_policy", False))
  bp_dir_eff = Path(getattr(args, "bp_dir", "")) if getattr(args, "bp_dir", "") else (Path(args.blueprint).resolve().parent if args.blueprint else pptx_path.parent)
  aud_media = _auto_load_media(getattr(args, "media", ""), Path(args.blueprint) if args.blueprint else pptx_path, wd)
  if bp:
    image_policy_audit = _evaluate_image_policy(
        bp, bp_dir_eff, media_manifest=aud_media,
        agent_model=getattr(args, "agent_model", ""),
    )
  else:
    image_policy_audit = {"passed": True, "skipped": True, "violations": []}
  if cover_closing_audit["forbidden_boxes"]:
    visual_warnings.append(f"Forbidden box shapes on cover/closing slides: {cover_closing_audit['forbidden_boxes']}")
  if not skip_img_policy and not image_policy_audit.get("passed", True):
    for v in image_policy_audit.get("violations", []):
      visual_warnings.append(f"Image policy violation ({v.get('type')}): {v.get('fix')}")

  image_policy_ok = True if skip_img_policy else (
      bool(image_policy_audit.get("passed", True))
      and len(cover_closing_audit["missing_backdrop_pic"]) == 0
  )

  passed = (
      len(leaks) == 0
      and len(typos) == 0
      and len(wps_morph_hits) == 0
      and len(missing_ea_fonts) == 0
      and overflow_total == 0
      and len(serious_vinyl_leaks) == 0
      and len(dimmed_spotlight_warnings) == 0
      and timing_valid
      and len(blacklisted_trans_hits) == 0
      and bool(palette_audit["passed"])
      and bool(cover_closing_audit["passed"])
      and image_policy_ok
  )

  report = {
      "passed": passed,
      "qa_version": "2.1-11d",
      "qa_level": qa_level,
      "com_skipped_checks": com_skipped,
      "visual_review_required": bool(not com_result.get("ran") or empty_slots or oversized_media or com_result.get("tight_box_count", 0) > 0),
      "pptx_size_mb": pptx_mb,
      "slide_count": total_pptx_slides,
      "bridge_slides": bridge_slides,
      # Dim 1: Overflow
      "overflow_count": overflow_total,
      "tight_box_count": com_result.get("tight_box_count", 0),
      "geometric_overflows": geo_overflows,
      "com_audit": com_result,
      # Dim 2: <a:ea> CJK font locking
      "missing_ea_font_count": len(missing_ea_fonts),
      "missing_ea_fonts": missing_ea_fonts[:10],
      # Dim 3: Prompt leaks & placeholders
      "leak_hits": len(leaks),
      "leaks": leaks,
      "typo_or_placeholder_hits": len(typos),
      "typos": typos,
      # Dim 4: Transition authenticity
      "transitions_audit": {
          "distribution": trans_dist,
          "blacklisted_hits": blacklisted_trans_hits,
          "com_nonzero_transition_ratio": com_nonzero_trans_ratio,
          "wps_morph_incompatibilities": wps_morph_hits,
      },
      # Dim 5: Morph anchor validity
      "morph_audit": {
          "morph_slide_count": trans_dist.get("p159_morph", 0),
          "orphan_morph_slides": orphan_morph_slides,
      },
      # Dim 6: <p:timing> animation validity
      "animation_audit": {
          "timing_valid": timing_valid,
          "animated_slide_count": animated_slide_count,
          "duplicate_ctn_ids": duplicate_ctn_ids,
          "dangling_spids": dangling_spids,
          "com_main_sequence_total": com_main_seq_total if com_result.get("ran") else None,
      },
      # Dim 7: Layout diversity
      "diversity_audit": {
          "unique_archetypes": unique_archetypes,
          "total_blueprint_slides": total_bp_slides,
          "diversity_ratio": round(unique_archetypes / max(1, total_bp_slides), 2) if total_bp_slides else 0.0,
          "consecutive_non_relay_duplicates": consecutive_dupes,
      },
      # Dim 8: Palette de-AI-ification & 3-surface WCAG contrast
      "palette_audit": palette_audit,
      "wcag_contrast": {
          "light_ratio": wcag_ratios["light_ink"],
          "dark_ratio": wcag_ratios["dark_ink"],
          "hero_ratio": wcag_ratios["hero_ink"],
          "pass_aa": bool(palette_audit["passed"]),
          "strict_passed": bool(palette_audit["strict_passed"]),
          "cyber_neon": bool(palette_audit["cyber_neon"]),
          "warnings": palette_audit["warnings"],
      },
      # Dim 9: Media bloat & empty image slots
      "media_audit": {
          "pptx_size_mb": pptx_mb,
          "media_count": media_count,
          "oversized_media": oversized_media,
          "empty_image_slots": empty_slots,
      },
      # Dim 10: Local font authenticity
      "font_authenticity": {
          "used_fonts": sorted(used_fonts),
          "installed_fonts": installed_used_fonts,
          "missing_local_fonts": missing_local_fonts,
          "all_installed": len(missing_local_fonts) == 0,
      },
      # Dim 11: 2/5 image ratio, Gemini/GPT-only AI-draw policy & zero-box editable cover/closing
      "image_policy": image_policy_audit,
      "cover_closing_audit": cover_closing_audit,
      "style_energy_audit": {
          "wordart_shape_count": wordart_shape_count,
          "visible_content_boxes": visible_content_boxes,
      },
      # Preserved legacy summary fields
      "visual_sanity": {
          "serious_vinyl_leaks": serious_vinyl_leaks,
          "dimmed_spotlight_warnings": dimmed_spotlight_warnings,
          "empty_image_slots": empty_slots,
          "oversized_media": oversized_media,
          "warnings": visual_warnings,
      },
      "small_font_hits": small_fonts,
      "wps_morph_incompatibilities": wps_morph_hits,
      "missing_references": sorted(cited_nums - ref_nums, key=int) if ref_nums else [],
  }
  write_json(report, Path(args.output))


# ==========================================================
# Subcommand 8: export-deliverables (HTML / Script / PDF / 16:9 & 9:16 Video)
# ==========================================================
def _export_speaker_script(blueprint: dict[str, Any], out_md: Path) -> str:
  lines = [f"# {blueprint.get('deck_title', '汇报讲稿')}\n"]
  total_sec = 0
  for idx, s in enumerate(blueprint.get("slides", []), 1):
    sp = s.get("speaker") or "主讲人"
    notes = s.get("notes") or "（本页按要点简述核心结论）"
    cjk_len = sum(1 for ch in notes if ord(ch) > 127) + max(1, len(re.findall(r"[A-Za-z0-9]+", notes)))
    sec = max(12, int(round(cjk_len / (200.0 / 60.0))))
    total_sec += sec
    lines.append(f"## 第 {idx:02d} 页 · {s.get('section', '')} （主讲：{sp} ｜ 约 {sec} 秒）\n")
    lines.append(f"{notes}\n\n【翻页】\n")
  lines.insert(1, f"> 全篇预计总时长：**约 {total_sec // 60} 分 {total_sec % 60} 秒**（按中文约 200 字/分钟配速估算）\n\n---\n")
  out_md.parent.mkdir(parents=True, exist_ok=True)
  out_md.write_text("\n".join(lines), encoding="utf-8")
  return str(out_md)


def _find_ffmpeg() -> str | None:
  exe = shutil.which("ffmpeg")
  if exe:
    return exe
  try:
    import imageio_ffmpeg
    return imageio_ffmpeg.get_ffmpeg_exe()
  except ImportError:
    return None


def cmd_export_deliverables(args: argparse.Namespace) -> None:
  fmts = [f.strip().lower() for f in args.formats.split(",") if f.strip()]
  out_manifest = Path(args.output)
  out_dir = out_manifest.parent
  out_dir.mkdir(parents=True, exist_ok=True)

  bp = None
  tpl = load_templates()[0]
  if args.blueprint and Path(args.blueprint).exists():
    bp, _ = load_json_tolerant(Path(args.blueprint), auto_fix=True)
    tpl = find_template(bp.get("template_id"), family=bp.get("style_family") or bp.get("family"))

  exported: dict[str, Any] = {}
  errors: dict[str, str] = {}

  if "html" in fmts:
    if not bp:
      errors["html"] = "--blueprint is required for html export"
    else:
      rhythm = str(bp.get("palette_rhythm") or "editorial_wave")
      exported["html"] = render_engine.build_standalone_html(bp, tpl, out_dir / "presentation_16x9.html", palette_rhythm=rhythm)

  if "script" in fmts:
    if not bp:
      errors["script"] = "--blueprint is required for script export"
    else:
      exported["script"] = _export_speaker_script(bp, out_dir / "speaker_script.md")

  pptx_path = Path(args.pptx).resolve() if args.pptx else None
  if "pdf" in fmts and pptx_path and pptx_path.exists():
    pdf_out = out_dir / f"{pptx_path.stem}.pdf"
    if os.name == "nt":
      proc = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPTS_DIR / "win_ppt_com.ps1"), "-Mode", "export-pdf", "-PptxPath", str(pptx_path), "-OutFile", str(pdf_out)], capture_output=True, text=True, check=False)
      if proc.returncode == 0 and pdf_out.exists():
        exported["pdf"] = str(pdf_out)
      else:
        errors["pdf"] = (proc.stderr or proc.stdout)[:400]
    else:
      soffice = shutil.which("soffice") or shutil.which("libreoffice")
      if soffice:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", str(pptx_path), "--outdir", str(out_dir)], check=False)
        if pdf_out.exists():
          exported["pdf"] = str(pdf_out)
      else:
        errors["pdf"] = "Neither PowerPoint COM nor LibreOffice found."

  if any(f in fmts for f in ("video_16x9", "video_9x16")) and pptx_path and pptx_path.exists():
    ff = _find_ffmpeg()
    if os.name != "nt":
      errors["video"] = "Direct PPTX transition-to-60fps video capture requires Windows PowerPoint COM."
    elif not ff:
      errors["video"] = "ffmpeg not found (run with `uv run --with imageio-ffmpeg`)."
    else:
      raw_mp4 = out_dir / "_raw_master_1080p.mp4"
      proc = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPTS_DIR / "win_ppt_com.ps1"), "-Mode", "export-video", "-PptxPath", str(pptx_path), "-OutFile", str(raw_mp4)], capture_output=True, text=True, check=False)
      if proc.returncode != 0 or not raw_mp4.exists():
        errors["video"] = (proc.stderr or proc.stdout)[:400]
      else:
        audio_inputs = ["-i", args.audio] if (args.audio and Path(args.audio).exists()) else ["-f", "lavfi", "-i", "anullsrc=channel_layout=stereo:sample_rate=48000"]
        if "video_16x9" in fmts:
          v16 = out_dir / f"{pptx_path.stem}_16x9_1080p.mp4"
          cmd16 = [ff, "-y", "-i", str(raw_mp4), *audio_inputs, "-c:v", "libx264", "-preset", "medium", "-crf", "19", "-r", "60", "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "192k", "-shortest", "-movflags", "+faststart", str(v16)]
          subprocess.run(cmd16, capture_output=True, check=False)
          if v16.exists():
            exported["video_16x9"] = str(v16)
        if "video_9x16" in fmts:
          v9 = out_dir / f"{pptx_path.stem}_douyin_9x16.mp4"
          cmd9 = [ff, "-y", "-i", str(raw_mp4), *audio_inputs, "-vf", "scale=1080:608:flags=lanczos,pad=1080:1920:0:656:color=0x080e0c", "-c:v", "libx264", "-preset", "medium", "-crf", "19", "-r", "60", "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "192k", "-shortest", "-movflags", "+faststart", str(v9)]
          subprocess.run(cmd9, capture_output=True, check=False)
          if v9.exists():
            exported["video_9x16"] = str(v9)

  write_json({"exported": exported, "errors": errors}, out_manifest)


def _add_v2_compile_flags(parser: argparse.ArgumentParser) -> None:
  """Attach shared v2 director flags to build-pptx, auto-build, and patch-slide."""
  parser.add_argument("--transition-preset", default="auto", help="Director preset (auto|cinema_morph|ae_motion_graphics|spatial_3d_stage|...)")
  parser.add_argument("--cinema-bridges", default=None, choices=["off", "chapters", "full"], help="Zero-pause advTm=0 two-stage cinema bridges")
  parser.add_argument("--chrome", default="auto", help="Page chrome style (auto|editorial_minimal|swiss_index|vertical_rail|bottom_ticker|museum_placard|full_bleed_cinema)")
  parser.add_argument("--anim-mode", default=None, choices=["stagger", "subtle", "click", "off"], help="Native OOXML <p:timing> entrance mode")
  parser.add_argument("--palette-rhythm", default=None, choices=["editorial_wave", "light_clean", "dark_keynote", "strict_light", "strict_dark"], help="Deck light/dark/hero rhythm")
  parser.add_argument("--pace", default=None, choices=["cinema", "grand", "snappy"], help="Transition & animation speed pacing (cinema=1.0x weighted default, grand=1.35x slow luxury, snappy=0.72x brisk)")
  parser.add_argument("--density", default=None, choices=["rich", "balanced", "minimal"], help="Visual energy & fill density (rich=human-craft maximalist full-canvas default, balanced=moderate, minimal=master minimalist opt-in)")
  parser.add_argument("--wordart-mode", default=None, choices=["all", "hero", "off"], help="Editable DrawingML WordArt coverage (all=use everywhere default, hero=covers/sections/closing, off=flat text)")


def main() -> None:
  import signal

  def _on_sigint(_sig, _frm):
    _emit_stage("abort", "Interrupted by user (SIGINT). Workspace root left clean.")
    sys.exit(130)

  try:
    signal.signal(signal.SIGINT, _on_sigint)
  except Exception:
    pass

  parser = argparse.ArgumentParser(description="PPT — No AI v2.0 Deterministic CLI")
  sub = parser.add_subparsers(dest="command", required=True)

  p_doc = sub.add_parser("doctor", help="Check Python/Store stub, uv, packages, fonts, COM & ACL")
  p_doc.add_argument("--workdir", default="")
  p_doc.add_argument("--network", action="store_true")
  p_doc.add_argument("--skip-com", action="store_true")
  p_doc.add_argument("--output", default="")

  p_dbg = sub.add_parser("debug", help="Inspect compiled PPTX + .ppt-no-ai build report")
  p_dbg.add_argument("--pptx", required=True)
  p_dbg.add_argument("--workdir", default="")
  p_dbg.add_argument("--output", default="")

  p_init = sub.add_parser("init-card", help="Create canonical requirement_card.json")
  p_init.add_argument("--input", required=False, default="")
  p_init.add_argument("--output", required=True)

  p_tpl = sub.add_parser("list-templates", help="Filter 70 v2 palettes (supports v2 & legacy families)")
  p_tpl.add_argument("--discipline", default="")
  p_tpl.add_argument("--family", default="")
  p_tpl.add_argument("--theme", default="")
  p_tpl.add_argument("--query", default="")
  p_tpl.add_argument("--gallery-out", default="")
  p_tpl.add_argument("--compact", action="store_true")
  p_tpl.add_argument("--output", default="")

  p_eff = sub.add_parser("list-effects", help="Filter 60 5-stage artistic, GIF & native motion effects")
  p_eff.add_argument("--category", default="")
  p_eff.add_argument("--stage", default="")
  p_eff.add_argument("--delivery", default="", choices=["", "gif", "native"])
  p_eff.add_argument("--player", default="")
  p_eff.add_argument("--query", default="")
  p_eff.add_argument("--gallery-out", default="")
  p_eff.add_argument("--compact", action="store_true")
  p_eff.add_argument("--output", default="")

  p_arch = sub.add_parser("list-archetypes", help="List all 28 registered archetypes, categories & slot limits")
  p_arch.add_argument("--category", default="")
  p_arch.add_argument("--output", default="")

  p_trn = sub.add_parser("list-transitions", help="List transitions_catalog.json summary, presets & effects")
  p_trn.add_argument("--tier", default="")
  p_trn.add_argument("--category", default="")
  p_trn.add_argument("--output", default="")

  p_med = sub.add_parser("fetch-media", help="Fetch commercial-safe high-res photography")
  p_med.add_argument("--query", required=True)
  p_med.add_argument("--limit", type=int, default=5)
  p_med.add_argument("--min-width", type=int, default=1200)
  p_med.add_argument("--out-dir", default="")
  p_med.add_argument("--workdir", default="")
  p_med.add_argument("--task-id", default="")
  p_med.add_argument("--output", required=True)

  p_val = sub.add_parser("validate-blueprint", help="Read-only 28-layout validator (use --fix for applied copy)")
  p_val.add_argument("--blueprint", required=True)
  p_val.add_argument("--requirement", default="")
  p_val.add_argument("--agent-model", default="", help="Calling model name (only gemini/gpt may use ai_generated images)")
  p_val.add_argument("--skip-image-policy", action="store_true", help="Skip 2/5 image & real cover/closing policy (offline test only)")
  p_val.add_argument("--fix", action="store_true")
  p_val.add_argument("--auto-fix", action="store_true")
  p_val.add_argument("--in-place", action="store_true")
  p_val.add_argument("--output", required=True)

  p_bld = sub.add_parser("build-pptx", help="Compile deterministic 1920x1080 PPTX (3-pass v2 engine)")
  p_bld.add_argument("--blueprint", required=True)
  p_bld.add_argument("--requirement", default="")
  p_bld.add_argument("--template", default="")
  p_bld.add_argument("--family", default="")
  p_bld.add_argument("--media", default="")
  p_bld.add_argument("--seed", type=int, default=None)
  p_bld.add_argument("--transition", default="auto", choices=["auto", "morph", "fade", "mixed", "off", "none"])
  p_bld.add_argument("--transition-duration", type=int, default=None)
  _add_v2_compile_flags(p_bld)
  p_bld.add_argument("--workdir", default="")
  p_bld.add_argument("--task-id", default="")
  p_bld.add_argument("--output", required=True)

  p_auto = sub.add_parser("auto-build", help="Isolated one-shot validate + 3-pass build + 10D QA audit")
  p_auto.add_argument("--blueprint", required=True)
  p_auto.add_argument("--requirement", default="")
  p_auto.add_argument("--template", default="")
  p_auto.add_argument("--family", default="")
  p_auto.add_argument("--media", default="")
  p_auto.add_argument("--player", default="")
  p_auto.add_argument("--seed", type=int, default=None)
  p_auto.add_argument("--transition", default="auto", choices=["auto", "morph", "fade", "mixed", "off", "none"])
  p_auto.add_argument("--transition-duration", type=int, default=None)
  _add_v2_compile_flags(p_auto)
  p_auto.add_argument("--workdir", default="")
  p_auto.add_argument("--task-id", default="")
  p_auto.add_argument("--editable-titles", action="store_true")
  p_auto.add_argument("--allow-playful", action="store_true")
  p_auto.add_argument("--auto-trim", action="store_true")
  p_auto.add_argument("--strict", action="store_true")
  p_auto.add_argument("--agent-model", default="", help="Calling model name (only gemini/gpt may use ai_generated images)")
  p_auto.add_argument("--skip-image-policy", action="store_true", help="Skip 2/5 image & real cover/closing policy (offline test only)")
  p_auto.add_argument("--no-com", action="store_true")
  p_auto.add_argument("--output", required=True)

  p_pat = sub.add_parser("patch-slide", help="Hot-patch a single slide in existing PPTX")
  p_pat.add_argument("--pptx", required=True)
  p_pat.add_argument("--blueprint", required=True)
  p_pat.add_argument("--requirement", default="")
  p_pat.add_argument("--template", default="")
  p_pat.add_argument("--family", default="")
  p_pat.add_argument("--slide", type=int, required=True)
  p_pat.add_argument("--seed", type=int, default=None)
  p_pat.add_argument("--transition", default="auto", choices=["auto", "morph", "fade", "mixed", "off", "none"])
  p_pat.add_argument("--transition-duration", type=int, default=None)
  _add_v2_compile_flags(p_pat)
  p_pat.add_argument("--workdir", default="")
  p_pat.add_argument("--task-id", default="")
  p_pat.add_argument("--output", required=True)

  p_aud = sub.add_parser("audit-pptx", help="10-dimension automated PPTX QA gate")
  p_aud.add_argument("--pptx", required=True)
  p_aud.add_argument("--blueprint", default="")
  p_aud.add_argument("--requirement", default="")
  p_aud.add_argument("--template", default="")
  p_aud.add_argument("--workdir", default="")
  p_aud.add_argument("--task-id", default="")
  p_aud.add_argument("--media", default="")
  p_aud.add_argument("--agent-model", default="")
  p_aud.add_argument("--skip-image-policy", action="store_true")
  p_aud.add_argument("--no-com", action="store_true")
  p_aud.add_argument("--output", required=True)

  p_exp = sub.add_parser("export-deliverables", help="Export HTML, script, PDF, and 60fps MP4")
  p_exp.add_argument("--pptx", default="")
  p_exp.add_argument("--blueprint", default="")
  p_exp.add_argument("--formats", required=True)
  p_exp.add_argument("--audio", default="")
  p_exp.add_argument("--output", required=True)

  args = parser.parse_args()
  dispatch = {
      "doctor": cmd_doctor,
      "debug": cmd_debug,
      "init-card": cmd_init_card,
      "list-templates": cmd_list_templates,
      "list-effects": cmd_list_effects,
      "list-archetypes": cmd_list_archetypes,
      "list-transitions": cmd_list_transitions,
      "fetch-media": cmd_fetch_media,
      "validate-blueprint": cmd_validate_blueprint,
      "build-pptx": cmd_build_pptx,
      "auto-build": cmd_auto_build,
      "patch-slide": cmd_patch_slide,
      "audit-pptx": cmd_audit_pptx,
      "export-deliverables": cmd_export_deliverables,
  }
  dispatch[args.command](args)


if __name__ == "__main__":
  main()
