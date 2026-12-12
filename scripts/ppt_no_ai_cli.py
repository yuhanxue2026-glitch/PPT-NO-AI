# -*- coding: utf-8 -*-
"""PPT — No AI CLI Engine.

Subcommands:
  doctor               Check python/WindowsApps stub, uv, PowerPoint COM, CJK fonts & ACL write access
  debug                Inspect generated PPTX + .ppt-no-ai build report without reading source code
  init-card            Create/normalize requirement_card.json (unified 10-question intake)
  list-templates       Filter 70 parameterized OFL templates & optional swatch gallery
  fetch-media          Rate-limited CC0/commercial photo fetcher + error classification & redline guard
  validate-blueprint   Read-only validator (use --fix to emit blueprint.applied.json without altering source)
  build-pptx           Deterministic 1920x1080 Office Morph / WPS compatible PPTX compiler
  auto-build           Isolated one-shot pipeline (.ppt-no-ai workdir, seed, transition, COM/geometry QA)
  patch-slide          Hot-patch a single slide in-place without regenerating full deck
  audit-pptx           7-dimension inspection (COM/geometry, leaks, citations, WCAG, WPS, visual sanity)
  export-deliverables  Export HTML, per-speaker script, PDF, 16:9 & Douyin 9:16 60fps MP4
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
  if cmd in ("doctor", "--help", "-h"):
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
    proc = subprocess.run([uv_bin, "run", "--with", "python-pptx", "--with", "pillow", "python", "-B", str(Path(__file__).resolve()), *argv], env=env, check=False)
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
  # Fallback pip install inside cloud sandboxes (e.g. Doubao Work)
  pkgs = [p for cond, p in [(missing_pptx, "python-pptx"), (missing_pil, "pillow")] if cond]
  if pkgs:
    pip_res = subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", "--disable-pip-version-check", *pkgs], capture_output=True, text=True, check=False)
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

import render_engine  # noqa: E402


class RateLimitError(Exception):
  """Raised when external media API responds with HTTP 429."""


class RateLimitedClient:
  """HTTP client enforcing >= 1 req/s via time.monotonic() + cross-process tempfile lock."""

  def __init__(self, rps: float = 1.0):
    self.delay = 1.0 / max(0.1, rps)
    self.lock_file = Path(tempfile.gettempdir()) / "ppt_no_ai_media_ratelimit.lock"
    self.last_local = 0.0

  def _wait(self) -> None:
    # Enforce cross-process interval using file timestamp + in-process monotonic clock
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
  """Load JSON cleanly; handle UTF-8 BOM and optionally strip LLM fences/trailing commas."""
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


def text_weight(s: str) -> int:
  """Calculate visual width units: full-width/CJK = 2, ASCII/half-width = 1."""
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
  """Isolate all intermediate assets/reports inside .ppt-no-ai/ instead of polluting workspace root."""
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
  """Preflight diagnostic command checking Python stub, uv, deps, fonts, PowerPoint COM, ACL & optional network."""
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

  font_path = render_engine.resolve_font_path("Noto Sans SC")
  com_info = _probe_powerpoint_com(timeout_sec=10) if not args.skip_com else {"available": False, "reason": "skipped_by_flag"}
  net_probe: dict[str, Any] = {"checked": False}
  if args.network:
    net_probe["checked"] = True
    try:
      req = urllib_request.Request("https://api.openverse.org/v1/images/?q=tree&page_size=1", headers={"User-Agent": "PPT-No-AI-Doctor/2.4"})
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
    recs.append(f"Use `uv run --with python-pptx --with pillow python ...` instead of bare `python` (Store stub at {sys.executable}).")
  elif is_stub and not uv_bin:
    recs.append("Install `uv` (`irm https://astral.sh/uv/install.ps1 | iex`) because bare `python` is a Windows Store stub.")
  if not is_ascii_path:
    recs.append("Non-ASCII path detected; if restricted sandbox ACL blocks PowerShell/COM, pass `--no-com` and an ASCII `--workdir`.")
  if not com_info.get("available"):
    recs.append("PowerPoint COM unavailable; `auto-build` will automatically run pure-Python geometry QA (`qa_level: geometry_only`).")
  if not font_path:
    recs.append("No system CJK TrueType font found; use `--editable-titles` so native textboxes carry explicit <a:ea> fonts.")

  report = {
      "skill": "ppt-no-ai",
      "skill_dir": str(REPO_DIR),
      "version_stamp": ver_meta or {"version": "2.4.0"},
      "python_executable": sys.executable,
      "is_windows_store_stub": is_stub,
      "uv_path": uv_bin or "",
      "packages": {"python_pptx": pptx_ok, "pillow": pil_ok},
      "cjk_font": {"resolved": bool(font_path), "path": font_path or ""},
      "powerpoint_com": com_info,
      "recommended_player": "office" if com_info.get("available") else "wps",
      "recommended_qa_flag": "" if com_info.get("available") else "--no-com",
      "workdir": {"path": str(wd_raw.resolve()), "writable": writable, "ascii_only": is_ascii_path, "acl_error": acl_err},
      "network": net_probe,
      "recommendations": recs,
  }
  if args.output:
    write_json(report, Path(args.output))
  else:
    print(json.dumps(report, ensure_ascii=False, indent=2))


def cmd_debug(args: argparse.Namespace) -> None:
  """Inspect a compiled PPTX + optional build_report without reading source Python files (#28)."""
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
      slide_xml_info.append({
          "slide": idx,
          "shapes": len(sl.shapes),
          "special_layers": special_shapes,
          "has_morph": "p159:morph" in xml,
          "has_zoom": "<p:zoom" in xml,
          "has_timing": "<p:timing" in xml,
          "has_notes": bool(sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip()),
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
  if args.output:
    write_json(out, Path(args.output))
  else:
    print(json.dumps(out, ensure_ascii=False, indent=2))


def find_template(
    tpl_id: str | None,
    discipline: str | None = None,
    seed_text: str = "",
    family: str | None = None,
    rng: random.Random | None = None,
) -> dict[str, Any]:
  all_t = load_templates()
  if tpl_id:
    for t in all_t:
      if t["id"] == tpl_id:
        return t

  def _pick(candidates: list[dict[str, Any]]) -> dict[str, Any]:
    if rng is not None:
      return candidates[rng.randrange(len(candidates))]
    idx = sum(ord(ch) for ch in seed_text) % len(candidates) if seed_text else 0
    return candidates[idx]

  if family:
    flow = family.lower()
    fam_matches = [t for t in all_t if flow in t.get("family", "").lower()]
    if fam_matches:
      return _pick(fam_matches)
  if discipline:
    matches = [t for t in all_t if discipline.lower() in [d.lower() for d in t.get("disciplines", [])] or discipline.lower() in t.get("family", "").lower()]
    if matches:
      return _pick(matches)
  return _pick(all_t)


# ==========================================================
# Subcommand 1: init-card
# ==========================================================
def cmd_init_card(args: argparse.Namespace) -> None:
  inp = {}
  if args.input and Path(args.input).exists():
    inp, _ = load_json_tolerant(Path(args.input), auto_fix=True)

  discipline = inp.get("discipline", "general")
  target_player = inp.get("target_player", "office")
  auto_tpl = find_template(inp.get("template_id"), discipline)["id"]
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
      "template_id": auto_tpl,
      "target_player": target_player,
      "effect_pack": effect_pack,
      "selected_effects": inp.get("selected_effects", []),
      "citation_style": inp.get("citation_style", "GB/T 7714"),
      "group_members": inp.get("group_members", []),
      "rubric_points": inp.get("rubric_points", []),
      "deliverables": inp.get("deliverables", ["pptx", "script"]),
      "cover_meta": inp.get("cover_meta", {}),
  }
  out = Path(args.output)
  write_json(card, out)


# ==========================================================
# Subcommand 2: list-templates & list-effects
# ==========================================================
def cmd_list_templates(args: argparse.Namespace) -> None:
  templates = load_templates()
  filtered = templates
  if args.discipline:
    dlow = args.discipline.lower()
    filtered = [t for t in filtered if dlow in [d.lower() for d in t.get("disciplines", [])] or dlow in t["family"].lower()]
  if getattr(args, "family", ""):
    flow = args.family.lower()
    filtered = [t for t in filtered if flow in t["family"].lower()]
  if args.theme:
    filtered = [t for t in filtered if t.get("default_theme") == args.theme]
  if args.query:
    qlow = args.query.lower()
    filtered = [t for t in filtered if qlow in (t["id"] + t["name"] + t["family"]).lower()]

  gallery_path = ""
  if args.gallery_out:
    gallery_path = render_engine.render_template_gallery(filtered or templates, Path(args.gallery_out))

  if getattr(args, "compact", False):
    compact_tpls = [{"id": t["id"], "name": t["name"], "theme": t.get("default_theme", "light"), "family": t["family"]} for t in filtered[:5]]
    res = {"total_available": len(templates), "matched_count": len(filtered), "gallery_png": gallery_path, "templates": compact_tpls}
  else:
    res = {
        "total_available": len(templates),
        "matched_count": len(filtered),
        "gallery_png": gallery_path,
        "templates": filtered,
    }
  write_json(res, Path(args.output))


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
  write_json(res, Path(args.output))


# ==========================================================
# Subcommand 3: fetch-media
# ==========================================================
def _image_quality_check(img_path: Path, min_width: int) -> tuple[bool, str, dict[str, Any]]:
  """Programmatic quality check protecting text-only models from icons/blurry images."""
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
      stat = ImageStat.Stat(gray)
      std = stat.stddev[0]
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

  # 1. Optional Pexels (if API key configured)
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
            "source": "pexels",
            "title": ph.get("alt") or args.query,
            "author": author,
            "license": "Pexels License (Free commercial use)",
            "source_url": ph.get("url", src_url),
            "local_path": _portable_local_path(dest, out_json.parent),
            "abs_path": str(dest.resolve()),
            "attribution": f"Photo by {author} via Pexels",
            "meta": meta,
        })
    except Exception as e:
      _append_err("pexels", e)

  # 2. Zero-Key Primary Source A: Openverse (CC0 / Public Domain / CC-BY)
  if len(items) < args.limit:
    try:
      ov_url = "https://api.openverse.org/v1/images/?" + urllib_parse.urlencode({
          "q": args.query,
          "page_size": min(15, args.limit * 3),
          "license_type": "commercial",
      })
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
            "source": "openverse",
            "title": ph.get("title") or args.query,
            "author": author,
            "license": lic,
            "source_url": ph.get("foreign_landing_url") or src_url,
            "local_path": _portable_local_path(dest, out_json.parent),
            "abs_path": str(dest.resolve()),
            "attribution": f"\"{ph.get('title') or args.query}\" by {author} ({lic})",
            "meta": meta,
        })
    except Exception as e:
      _append_err("openverse", e)

  # 3. Zero-Key Primary Source B: Wikimedia Commons
  if len(items) < args.limit:
    try:
      wm_url = "https://commons.wikimedia.org/w/api.php?" + urllib_parse.urlencode({
          "action": "query",
          "format": "json",
          "generator": "search",
          "gsrsearch": f"{args.query} filetype:bitmap",
          "gsrnamespace": "6",
          "gsrlimit": str(min(15, args.limit * 3)),
          "prop": "imageinfo",
          "iiprop": "url|size|extmetadata",
      })
      data = client.get_json(wm_url)
      pages = list(data.get("query", {}).get("pages", {}).values())
      for p in pages:
        if len(items) >= args.limit:
          break
        ii = (p.get("imageinfo") or [{}])[0]
        src_url = ii.get("url")
        w0 = int(ii.get("width", 0))
        if not src_url or w0 < args.min_width:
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
            "source": "wikimedia",
            "title": p.get("title", args.query).replace("File:", ""),
            "author": author,
            "license": lic_short,
            "source_url": ii.get("descriptionurl") or src_url,
            "local_path": _portable_local_path(dest, out_json.parent),
            "abs_path": str(dest.resolve()),
            "attribution": f"{p.get('title', '').replace('File:', '')} by {author} ({lic_short})",
            "meta": meta,
        })
    except Exception as e:
      _append_err("wikimedia", e)

  status = "ok" if items else (errors[0]["type"] if errors else "no_results")
  net_blocked = bool(errors and not items)
  res = {
      "status": status,
      "query": args.query,
      "media_dir": str(media_dir),
      "count": len(items),
      "errors": errors,
      "next_action": "agent_web_search_or_offline_typography" if net_blocked else ("none" if items else "broaden_query_or_agent_search"),
      "hint": (
          "中国大陆网络直连 Openverse/Wikimedia 超时或受限：请勿重试脚本！请立即改用模型自带联网搜索/浏览器从国内可直连站点自找高清无水印横图（避开地图/国徽红线）"
          "保存至 .ppt-no-ai/media/ 并写入 media.json（local_path + attribution），或直接跳过配图以纯排版+程序化底纹运行 auto-build。"
          if net_blocked
          else ""
      ),
      "items": items,
  }
  write_json(res, out_json)


# ==========================================================
# Subcommand 4: validate-blueprint (Read-Only Default Validator)
# ==========================================================
SLOT_LIMITS = {
    "cover_cutout": {"hero_title": 16, "eyebrow": 56, "subtitle": 52, "tagline": 88, "seal_text": 8},
    "scroll_timeline": {"art_title": 14, "eyebrow": 52, "subtitle": 64},
    "split_compare": {"art_title": 14, "eyebrow": 54, "heading": 52, "lead": 130},
    "spotlight_steps": {"art_title": 14, "eyebrow": 72},
    "wave_bridge": {"art_title": 14, "left_eyebrow": 40, "left_heading": 60, "left_body": 146, "right_title": 24, "right_body": 78},
    "fan_overview": {"art_title": 28, "eyebrow": 56, "lead": 156},
    "fan_chart_relay": {"eyebrow": 56, "title": 56, "takeaway": 156},
    "polaroid_stack": {"art_title": 16, "eyebrow": 56, "subtitle": 64},
    "three_pillars": {"art_title": 16, "eyebrow": 56, "subtitle": 64},
    "timeline_sequence": {"art_title": 16, "pill_title": 56},
    "gif_ending": {"eyebrow": 40, "hero_title": 18, "subtitle": 32, "footer_line": 74},
    "references_grid": {"eyebrow": 44, "title": 72},
}
STRICT_SHORT_SLOTS = {"hero_title", "seal_text", "art_title", "heading", "right_title", "title", "pill_title"}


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
            "slide": sidx,
            "type": "TEXT_OVERFLOW_RISK",
            "field": field,
            "units": w,
            "limit": limit,
            "excess_units": w - limit,
            "excess_hanzi": excess_hz,
            "fix": f"第 {sidx} 页字段 '{field}' 超长（{w}/{limit} 单位，超出约 {excess_hz} 个汉字），请精简至 {limit // 2} 汉字内。",
        })
    for m in re.findall(r"\[(\d+)\]", val):
      cited_nums.add(m)

  slides = blueprint.get("slides", [])
  if not slides:
    errors.append({"slide": 0, "type": "EMPTY_DECK", "fix": "slides 数组为空"})

  valid_eff_ids = {e["id"] for e in load_effects()}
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
    # Validate explicit effects if present, otherwise resolve cleanly via canonical single-source resolver
    for eid in (sdata.get("effects") or []):
      if str(eid) not in valid_eff_ids:
        warnings.append({"slide": idx, "type": "UNKNOWN_EFFECT_ID", "effect": eid, "fix": "请从 references/effects_60.json 的 60 项特效中选择标准 ID。"})
    recent_effs = render_engine.resolve_slide_effects(
        idx - 1, total_slides, sdata, blueprint, req_data, is_wps=is_wps, recent_effects=recent_effs,
    )

    arch = sdata.get("archetype", "")
    if arch not in SLOT_LIMITS:
      errors.append({"slide": idx, "type": "UNKNOWN_ARCHETYPE", "archetype": arch, "fix": f"请从 {list(SLOT_LIMITS.keys())} 中选择。"})
      continue
    ct = sdata.get("content", {})
    for fld, lim in SLOT_LIMITS[arch].items():
      check_str(idx, fld, ct.get(fld, ""), lim)
    check_str(idx, "section", sdata.get("section", ""), 68)
    check_str(idx, "footnote", sdata.get("footnote", ""), 190)

    for k, it in enumerate(ct.get("items", [])):
      if isinstance(it, dict):
        if "citation" in it:
          m = re.search(r"(\d+)", str(it.get("num", "")))
          if m:
            ref_nums.add(m.group(1))
          check_str(idx, f"items[{k}].citation", it.get("citation", ""), 196)
        else:
          check_str(idx, f"items[{k}].heading", it.get("heading", ""), 48)
          check_str(idx, f"items[{k}].body", it.get("body", ""), 180)
    for k, pil in enumerate(ct.get("pillars", [])):
      check_str(idx, f"pillars[{k}].title", pil.get("title", ""), 52)
      check_str(idx, f"pillars[{k}].body", pil.get("body", ""), 196)
    for k, card in enumerate(ct.get("cards", [])):
      check_str(idx, f"cards[{k}].title", card.get("title", ""), 36)
      check_str(idx, f"cards[{k}].body", card.get("body") or card.get("desc", ""), 130)

  missing_refs = sorted(cited_nums - ref_nums, key=int) if cited_nums else []
  if missing_refs and ref_nums:
    warnings.append({"type": "MISSING_REF_ENTRIES", "missing": missing_refs, "fix": "正文/脚注引用了编号，但末尾 references_grid 中缺少对应条目"})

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
  res = render_engine.compile_deck_pptx(
      bp, tpl, req, Path(args.output), media,
      workdir=wd,
      bp_dir=Path(args.blueprint).resolve().parent,
      effect_seed=seed_val,
      transition_mode=getattr(args, "transition", "auto"),
      transition_dur_ms=getattr(args, "transition_duration", None),
  )
  print(f"Success! Built PPTX: {res['output']} ({res['slide_count']} slides, player={res['target_player']}, seed={res['effect_seed']})")


def cmd_patch_slide(args: argparse.Namespace) -> None:
  bp, tpl, req, _, seed_val = _load_build_inputs(args)
  wd = resolve_workdir(Path(args.output), getattr(args, "workdir", ""), getattr(args, "task_id", ""))
  res = render_engine.patch_single_slide_pptx(
      Path(args.pptx), bp, tpl, req, args.slide, Path(args.output),
      workdir=wd,
      bp_dir=Path(args.blueprint).resolve().parent,
      effect_seed=seed_val,
      transition_mode=getattr(args, "transition", "auto"),
      transition_dur_ms=getattr(args, "transition_duration", None),
  )
  print(f"Success! Patched slide {res['patched_slide']} -> {res['output']}")


ARCHETYPE_ALIASES = {
    "cover": "cover_cutout", "title": "cover_cutout", "title_slide": "cover_cutout", "hero": "cover_cutout",
    "timeline": "scroll_timeline", "history": "scroll_timeline", "roadmap": "scroll_timeline",
    "compare": "split_compare", "comparison": "split_compare", "split": "split_compare", "two_column": "split_compare",
    "spotlight": "spotlight_steps", "focus": "spotlight_steps",
    "bridge": "wave_bridge", "transition": "wave_bridge", "section": "wave_bridge", "divider": "wave_bridge",
    "fan": "fan_overview", "gallery": "fan_overview",
    "chart": "fan_chart_relay", "data": "fan_chart_relay", "trend": "fan_chart_relay",
    "polaroid": "polaroid_stack", "photos": "polaroid_stack", "showcase": "polaroid_stack", "cards": "polaroid_stack",
    "pillars": "three_pillars", "three_columns": "three_pillars", "bullets": "three_pillars", "content": "three_pillars", "summary": "three_pillars", "list": "three_pillars",
    "sequence": "timeline_sequence", "steps": "timeline_sequence", "process": "timeline_sequence",
    "ending": "gif_ending", "thanks": "gif_ending", "outro": "gif_ending", "finale": "gif_ending", "closing": "gif_ending",
    "references": "references_grid", "bibliography": "references_grid", "sources": "references_grid",
}


def _trim_to_weight(text: str, limit: int) -> str:
  if text_weight(text) <= limit:
    return text
  cur = []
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
  """Self-heal aliased archetypes and prompt leaks cleanly into an applied copy. Never silently truncates short titles/seals or mutates notes (#15, #16)."""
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
      mapped = ARCHETYPE_ALIASES.get(arch.lower(), "three_pillars")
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
      for list_key, sub_limits in [
          ("pillars", {"body": 196}),
          ("items", {"body": 180}),
          ("cards", {"desc": 120, "body": 130}),
      ]:
        if isinstance(ct.get(list_key), list):
          for ei, entry in enumerate(ct[list_key]):
            if isinstance(entry, dict):
              for sk, slim in sub_limits.items():
                sv = entry.get(sk)
                if isinstance(sv, str) and text_weight(sv) > slim:
                  new_sv = _trim_to_weight(sv, slim)
                  trim_log.append({"slide": sidx, "field": f"{list_key}[{ei}].{sk}", "orig_units": text_weight(sv), "limit": slim, "original": sv, "trimmed": new_sv})
                  entry[sk] = new_sv
  return {"aliased_archetypes": aliased, "stripped_leaks": stripped_leaks, "trim_log": trim_log}


def cmd_auto_build(args: argparse.Namespace) -> None:
  """One-shot non-mutating pipeline: validate -> isolate assets in .ppt-no-ai -> compile -> audit -> build_report."""
  bp_path = Path(args.blueprint)
  bp_orig, repairs = load_json_tolerant(bp_path, auto_fix=True)
  bp = json.loads(json.dumps(bp_orig))  # work on an isolated copy; NEVER overwrite user source (#41)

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

  # Strict short-slot & optional full strict check (#15: NEVER silently truncate titles or seal_text)
  heal_stats = {"aliased_archetypes": [], "stripped_leaks": 0, "trim_log": []}
  if not getattr(args, "strict", False):
    heal_stats = _heal_blueprint_copy(bp, trim_long_body=bool(getattr(args, "auto_trim", False)))

  errors: list[dict[str, Any]] = []
  for idx, sdata in enumerate(bp.get("slides", []), 1):
    arch = sdata.get("archetype", "")
    if arch not in SLOT_LIMITS:
      errors.append({"slide": idx, "type": "UNKNOWN_ARCHETYPE", "archetype": arch})
      continue
    ct = sdata.get("content", {})
    for fld, lim in SLOT_LIMITS[arch].items():
      v = ct.get(fld, "")
      if isinstance(v, str) and text_weight(v) > lim:
        if getattr(args, "strict", False) or fld in STRICT_SHORT_SLOTS:
          excess_hz = math.ceil((text_weight(v) - lim) / 2)
          errors.append({
              "slide": idx,
              "type": "TEXT_OVERFLOW_RISK",
              "field": fld,
              "units": text_weight(v),
              "limit": lim,
              "excess_hanzi": excess_hz,
              "fix": f"第 {idx} 页 '{fld}' 超出上限（{text_weight(v)}/{lim} units，超出约 {excess_hz} 汉字），请缩短，拒绝静默截断。",
          })
  if errors:
    print(json.dumps({"compiled": False, "qa_passed": False, "stage": "validate", "repairs": repairs, "errors": errors[:8]}, ensure_ascii=False))
    sys.exit(1)

  # Save non-destructive applied blueprint snapshot inside .ppt-no-ai/
  applied_bp_path = wd / "blueprint.applied.json"
  applied_bp_path.write_text(json.dumps(bp, ensure_ascii=False, indent=2), encoding="utf-8")

  _emit_stage("2/4 compile", "Selecting template palette & rendering 1920x1080 slides")
  seed_val, seed_source = render_engine.resolve_effect_seed(bp, req, cli_seed=getattr(args, "seed", None))
  tpl = _resolve_template_for_build(args, bp, req, seed_val=seed_val)
  media = _auto_load_media(getattr(args, "media", ""), bp_path, wd)
  build_res = render_engine.compile_deck_pptx(
      bp, tpl, req, out_pptx, media,
      workdir=wd,
      bp_dir=bp_path.resolve().parent,
      effect_seed=seed_val,
      transition_mode=getattr(args, "transition", "auto"),
      transition_dur_ms=getattr(args, "transition_duration", None),
  )
  build_res["seed_source"] = seed_source

  _emit_stage("3/4 audit", "Running PowerPoint COM / cross-platform geometry & visual sanity QA")
  audit_tmp = wd / "audit_report.json"
  aud_ns = argparse.Namespace(
      pptx=str(out_pptx),
      blueprint=str(applied_bp_path),
      requirement=args.requirement or "",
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
      "template": tpl["id"],
      "player": build_res["target_player"],
      "best_player": build_res["best_player"],
      "seed": build_res["effect_seed"],
      "seed_source": seed_source,
      "overflow": aud.get("overflow_count", 0),
      "tight": aud.get("tight_box_count", 0),
      "leaks": aud.get("leak_hits", 0),
      "missing_ea": aud.get("missing_ea_font_count", 0),
      "empty_image_slots": len(build_res.get("empty_image_slots", [])),
      "downsampled_images": len(build_res.get("downsampled_images", [])),
      "build_report": str(build_report_path),
      "rendered_dir": aud.get("com_audit", {}).get("rendered_dir", ""),
  }
  print(json.dumps(summary, ensure_ascii=False))
  if not summary["qa_passed"]:
    sys.exit(1)


# ==========================================================
# Subcommand 7: audit-pptx (7-Dimension Automated Auditing)
# ==========================================================
def _luminance(rgb_tuple: tuple[int, int, int]) -> float:
  def ch(v: int) -> float:
    s = v / 255.0
    return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4
  return 0.2126 * ch(rgb_tuple[0]) + 0.7152 * ch(rgb_tuple[1]) + 0.0722 * ch(rgb_tuple[2])


def _contrast_ratio(c1: tuple[int, int, int], c2: tuple[int, int, int]) -> float:
  l1, l2 = _luminance(c1), _luminance(c2)
  hi, lo = max(l1, l2), min(l1, l2)
  return (hi + 0.05) / (lo + 0.05)


def cmd_audit_pptx(args: argparse.Namespace, build_meta: dict[str, Any] | None = None) -> None:
  import zipfile
  from pptx import Presentation

  pptx_path = Path(args.pptx).resolve()
  prs = Presentation(str(pptx_path))
  wd = resolve_workdir(Path(args.output), getattr(args, "workdir", ""), getattr(args, "task_id", ""))
  blacklist = json.loads((REFS_DIR / "prompt_leak_blacklist.json").read_text(encoding="utf-8"))
  leak_terms = blacklist.get("production_leak_terms", [])

  req = None
  if args.requirement and Path(args.requirement).exists():
    req, _ = load_json_tolerant(Path(args.requirement), auto_fix=True)
  bp = None
  if args.blueprint and Path(args.blueprint).exists():
    bp, _ = load_json_tolerant(Path(args.blueprint), auto_fix=True)

  tpl_id = (bp or {}).get("template_id") or (req or {}).get("template_id")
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

  def scan_shapes(shapes, sidx: int) -> None:
    for sh in shapes:
      if sh.name == "!!vinyl_gif" and is_serious_reg and not ((bp or {}).get("allow_playful") or (req or {}).get("allow_playful")):
        serious_vinyl_leaks.append(sidx)
      if sh.name == "!!spot_veil" and bp:
        slides_l = bp.get("slides", [])
        if sum(1 for s in slides_l if s.get("archetype") == "spotlight_steps") == 1:
          dimmed_spotlight_warnings.append(sidx)
      if sh.shape_type == 6:
        scan_shapes(sh.shapes, sidx)
      elif sh.has_text_frame:
        txt = sh.text_frame.text
        if txt.strip():
          if "<a:ea " not in sh._element.xml and "<a:ea>" not in sh._element.xml:
            missing_ea_fonts.append({"slide": sidx, "shape": sh.name, "snippet": txt[:32]})
          for lt in leak_terms:
            if lt in txt:
              leaks.append({"slide": sidx, "shape": sh.name, "term": lt, "snippet": txt[:60]})
          for ph in placeholders:
            if ph.lower() in txt.lower():
              typos.append({"slide": sidx, "shape": sh.name, "issue": f"placeholder '{ph}'"})
          for m in re.findall(r"\[(\d+)\]", txt):
            cited_nums.add(m)
            if sidx == len(prs.slides):
              ref_nums.add(m)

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
                "slide": sidx,
                "shape": sh.name,
                "est_h_pt": round(est_h_pt, 1),
                "box_h_pt": round(box_h_pt, 1),
                "text": txt.replace("\n", " / ")[:48],
            })

  for si, sl in enumerate(prs.slides, 1):
    scan_shapes(sl.shapes, si)
    xml_str = sl._element.xml
    if target_player == "wps" and "p159:morph" in xml_str:
      wps_morph_hits.append(si)

  # Inspect embedded media file bloat (#26, #29)
  oversized_media: list[dict[str, Any]] = []
  with zipfile.ZipFile(pptx_path) as zf:
    for zi in zf.infolist():
      if zi.filename.startswith("ppt/media/") and zi.file_size > 2_000_000:
        oversized_media.append({"file": zi.filename, "mb": round(zi.file_size / (1024 * 1024), 2)})
  pptx_mb = round(pptx_path.stat().st_size / (1024 * 1024), 2)

  c_light = _contrast_ratio(render_engine.hex_to_tuple(tpl["bg_light"]), render_engine.hex_to_tuple(tpl["ink_light"]))
  c_dark = _contrast_ratio(render_engine.hex_to_tuple(tpl["bg_dark"]), render_engine.hex_to_tuple(tpl["ink_dark"]))

  # Optional Windows PowerPoint COM real bounding-box audit + PNG export (isolated inside .ppt-no-ai!)
  com_result: dict[str, Any] = {"engine": "geometric_cross_platform", "ran": False}
  if os.name == "nt" and not args.no_com:
    ps1 = SCRIPTS_DIR / "win_ppt_com.ps1"
    com_json = wd / "com_audit_raw.json"
    render_dir = wd / "rendered_slides"
    try:
      proc = subprocess.run(
          ["powershell", "-ExecutionPolicy", "Bypass", "-File", str(ps1), "-Mode", "audit", "-PptxPath", str(pptx_path), "-OutJson", str(com_json), "-RenderDir", str(render_dir)],
          capture_output=True, text=True, timeout=35, check=False,
      )
      if proc.returncode == 0 and com_json.exists():
        com_data = json.loads(com_json.read_text(encoding="utf-8-sig"))
        com_result = {
            "engine": "powerpoint_com",
            "ran": True,
            "overflow_count": com_data.get("overflow_count", 0),
            "overflows": com_data.get("overflows", []),
            "tight_box_count": com_data.get("tight_count", 0),
            "tight_boxes": com_data.get("tight_items", []),
            "rendered_dir": str(render_dir),
        }
      else:
        com_result["error"] = (proc.stderr or proc.stdout)[:400]
    except Exception as e:
      com_result["error"] = str(e)

  qa_level = "full_com" if com_result.get("ran") else "geometry_only"
  com_skipped = [] if com_result.get("ran") else ["PowerPoint BoundWidth/BoundHeight pixel check", "Slide PNG export", "COM Timeline injection"]
  overflow_total = com_result.get("overflow_count", len(geo_overflows)) if com_result.get("ran") else len(geo_overflows)

  empty_slots = (build_meta or {}).get("empty_image_slots", [])
  visual_warnings: list[str] = []
  if serious_vinyl_leaks:
    visual_warnings.append(f"Playful vinyl sticker found on serious register slides: {serious_vinyl_leaks}")
  if dimmed_spotlight_warnings:
    visual_warnings.append(f"Standalone spotlight_steps dimmed veil on slides: {dimmed_spotlight_warnings}")
  if empty_slots:
    visual_warnings.append(f"{len(empty_slots)} image placeholder slots have no photo path (pure card frame rendered).")
  if oversized_media:
    visual_warnings.append(f"{len(oversized_media)} embedded media assets exceed 2 MB.")

  passed = (
      len(leaks) == 0
      and len(typos) == 0
      and len(wps_morph_hits) == 0
      and len(missing_ea_fonts) == 0
      and overflow_total == 0
      and len(serious_vinyl_leaks) == 0
      and len(dimmed_spotlight_warnings) == 0
  )
  report = {
      "passed": passed,
      "qa_level": qa_level,
      "com_skipped_checks": com_skipped,
      "visual_review_required": bool(not com_result.get("ran") or empty_slots or oversized_media or com_result.get("tight_box_count", 0) > 0),
      "pptx_size_mb": pptx_mb,
      "slide_count": len(prs.slides),
      "leak_hits": len(leaks),
      "leaks": leaks,
      "typo_or_placeholder_hits": len(typos),
      "typos": typos,
      "missing_ea_font_count": len(missing_ea_fonts),
      "missing_ea_fonts": missing_ea_fonts[:10],
      "overflow_count": overflow_total,
      "tight_box_count": com_result.get("tight_box_count", 0),
      "geometric_overflows": geo_overflows,
      "com_audit": com_result,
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
      "wcag_contrast": {"light_ratio": round(c_light, 2), "dark_ratio": round(c_dark, 2), "pass_aa": c_light >= 4.5 and c_dark >= 4.5},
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
    tpl = find_template(bp.get("template_id"))

  exported: dict[str, Any] = {}
  errors: dict[str, str] = {}

  if "html" in fmts:
    if not bp:
      errors["html"] = "--blueprint is required for html export"
    else:
      exported["html"] = render_engine.build_standalone_html(bp, tpl, out_dir / "presentation_16x9.html")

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


def main() -> None:
  import signal

  def _on_sigint(_sig, _frm):
    _emit_stage("abort", "Interrupted by user (SIGINT). Workspace root left clean.")
    sys.exit(130)

  try:
    signal.signal(signal.SIGINT, _on_sigint)
  except Exception:
    pass

  parser = argparse.ArgumentParser(description="PPT — No AI Deterministic CLI")
  sub = parser.add_subparsers(dest="command", required=True)

  p_doc = sub.add_parser("doctor", help="Check Python/Store stub, uv, packages, CJK fonts, COM & ACL permissions")
  p_doc.add_argument("--workdir", default="")
  p_doc.add_argument("--network", action="store_true")
  p_doc.add_argument("--skip-com", action="store_true")
  p_doc.add_argument("--output", default="")

  p_dbg = sub.add_parser("debug", help="Inspect compiled PPTX + .ppt-no-ai build report without reading source code")
  p_dbg.add_argument("--pptx", required=True)
  p_dbg.add_argument("--workdir", default="")
  p_dbg.add_argument("--output", default="")

  p_init = sub.add_parser("init-card", help="Create canonical requirement_card.json")
  p_init.add_argument("--input", required=False, default="")
  p_init.add_argument("--output", required=True)

  p_tpl = sub.add_parser("list-templates", help="Filter 70 parameterized templates (40 base + 30 Global Color Atlas curated)")
  p_tpl.add_argument("--discipline", default="")
  p_tpl.add_argument("--family", default="")
  p_tpl.add_argument("--theme", default="")
  p_tpl.add_argument("--query", default="")
  p_tpl.add_argument("--gallery-out", default="")
  p_tpl.add_argument("--compact", action="store_true")
  p_tpl.add_argument("--output", required=True)

  p_eff = sub.add_parser("list-effects", help="Filter 60 5-stage artistic, GIF & native motion effects")
  p_eff.add_argument("--category", default="")
  p_eff.add_argument("--stage", default="")
  p_eff.add_argument("--delivery", default="", choices=["", "gif", "native"])
  p_eff.add_argument("--player", default="")
  p_eff.add_argument("--query", default="")
  p_eff.add_argument("--gallery-out", default="")
  p_eff.add_argument("--compact", action="store_true")
  p_eff.add_argument("--output", required=True)

  p_med = sub.add_parser("fetch-media", help="Fetch commercial-safe high-res photography")
  p_med.add_argument("--query", required=True)
  p_med.add_argument("--limit", type=int, default=5)
  p_med.add_argument("--min-width", type=int, default=1200)
  p_med.add_argument("--out-dir", default="")
  p_med.add_argument("--workdir", default="")
  p_med.add_argument("--task-id", default="")
  p_med.add_argument("--output", required=True)

  p_val = sub.add_parser("validate-blueprint", help="Read-only validator (use --fix to emit applied copy)")
  p_val.add_argument("--blueprint", required=True)
  p_val.add_argument("--requirement", default="")
  p_val.add_argument("--fix", action="store_true")
  p_val.add_argument("--auto-fix", action="store_true")
  p_val.add_argument("--in-place", action="store_true")
  p_val.add_argument("--output", required=True)

  p_bld = sub.add_parser("build-pptx", help="Compile deterministic 1920x1080 PPTX")
  p_bld.add_argument("--blueprint", required=True)
  p_bld.add_argument("--requirement", default="")
  p_bld.add_argument("--template", default="")
  p_bld.add_argument("--family", default="")
  p_bld.add_argument("--media", default="")
  p_bld.add_argument("--seed", type=int, default=None)
  p_bld.add_argument("--transition", default="auto", choices=["auto", "morph", "fade", "mixed"])
  p_bld.add_argument("--transition-duration", type=int, default=None)
  p_bld.add_argument("--workdir", default="")
  p_bld.add_argument("--task-id", default="")
  p_bld.add_argument("--output", required=True)

  p_auto = sub.add_parser("auto-build", help="Isolated one-shot validate + build PPTX only + audit")
  p_auto.add_argument("--blueprint", required=True)
  p_auto.add_argument("--requirement", default="")
  p_auto.add_argument("--template", default="")
  p_auto.add_argument("--family", default="")
  p_auto.add_argument("--media", default="")
  p_auto.add_argument("--player", default="")
  p_auto.add_argument("--seed", type=int, default=None)
  p_auto.add_argument("--transition", default="auto", choices=["auto", "morph", "fade", "mixed"])
  p_auto.add_argument("--transition-duration", type=int, default=None)
  p_auto.add_argument("--workdir", default="")
  p_auto.add_argument("--task-id", default="")
  p_auto.add_argument("--editable-titles", action="store_true")
  p_auto.add_argument("--allow-playful", action="store_true")
  p_auto.add_argument("--auto-trim", action="store_true")
  p_auto.add_argument("--strict", action="store_true")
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
  p_pat.add_argument("--transition", default="auto", choices=["auto", "morph", "fade", "mixed"])
  p_pat.add_argument("--transition-duration", type=int, default=None)
  p_pat.add_argument("--workdir", default="")
  p_pat.add_argument("--task-id", default="")
  p_pat.add_argument("--output", required=True)

  p_aud = sub.add_parser("audit-pptx", help="7-dimension PPTX inspection")
  p_aud.add_argument("--pptx", required=True)
  p_aud.add_argument("--blueprint", default="")
  p_aud.add_argument("--requirement", default="")
  p_aud.add_argument("--workdir", default="")
  p_aud.add_argument("--task-id", default="")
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
