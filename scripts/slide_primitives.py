# -*- coding: utf-8 -*-
"""Shared OOXML drawing primitives, SlideContext contract, 3D scene helpers & animation recorder for PPT — No AI v2.0.

All Wave 1/Wave 2 modules (chrome_styles, morph_fx, animation_engine, archetypes/*) depend on these
stable contracts so parallel development integrates cleanly with zero signature mismatch.
"""

from __future__ import annotations

import colorsys
import hashlib
import html as html_lib
import math
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Pt

import typography_engine as typo

PIL_OK = False
try:
  from PIL import Image, ImageFont
  PIL_OK = True
except ImportError:
  pass

PX_TO_EMU = 6350  # 1920 * 6350 = 12,192,000 EMU (13.333 in wide, 16:9)
CANVAS_W = 1920.0
CANVAS_H = 1080.0


def px(v: float) -> int:
  return int(round(float(v) * PX_TO_EMU))


def hex_to_tuple(hx: str) -> tuple[int, int, int]:
  s = str(hx or "#111111").strip().lstrip("#")
  if len(s) == 3:
    s = "".join(ch * 2 for ch in s)
  if len(s) < 6:
    return (17, 17, 17)
  return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def tuple_to_hex(t: tuple[int, int, int]) -> str:
  return f"#{max(0, min(255, int(t[0]))):02X}{max(0, min(255, int(t[1]))):02X}{max(0, min(255, int(t[2]))):02X}"


def rgb(hx: str) -> RGBColor:
  return RGBColor(*hex_to_tuple(hx))


def clamp_text(text: Any, limit: int) -> str:
  s = " ".join(str(text or "").split())
  if len(s) <= limit:
    return s
  return s[: max(0, limit - 3)].rstrip() + "..."


def _load_pil_font(size_px: int, style_hint: str = ""):
  if not PIL_OK:
    return None
  fpath = typo.resolve_font_path(style_hint)
  if fpath:
    try:
      return ImageFont.truetype(fpath, size=max(8, int(round(size_px))))
    except OSError:
      pass
  return ImageFont.load_default()


def autofit_font_pt(
    text: str,
    w_px: float,
    h_px: float,
    base_pt: float,
    ls: float = 1.44,
    font_hint: str = "",
    min_pt: float = 10.5,
    spc: int = 0,
) -> float:
  """Measure real PowerPoint CJK/Latin bounding box on 1920x1080 (1pt=2px) grid and step pt down cleanly."""
  clean = re.sub(r"\*\*(.+?)\*\*", r"\1", str(text or "")).strip()
  if not clean or w_px <= 14 or h_px <= 10:
    return float(base_pt)
  usable_w_px = max(12.0, w_px - 10.0)
  usable_h_px = max(10.0, (h_px - 6.0) * 0.93)
  pt = float(base_pt)
  floor = min(pt, max(8.5, float(min_pt)))
  use_pil = PIL_OK and (typo.resolve_font_path(font_hint) is not None)
  spc_px_per_gap = (float(spc) / 100.0) * 2.0 if spc else 0.0
  has_cjk = any(ord(ch) > 127 for ch in clean)
  # PowerPoint DirectWrite ascent+descent bounding box is ~1.62*pt for CJK and ~1.54*pt for bold Latin KPI numerals
  single_line_factor = 1.62 if has_cjk else 1.54
  while pt > floor:
    px_size = pt * 2.0
    total_lines = 0
    max_para_w = 0.0
    if use_pil:
      fnt = _load_pil_font(int(round(px_size)), font_hint)
      for para in clean.split("\n"):
        if not para:
          total_lines += 1
          continue
        extra_spc = max(0, len(para) - 1) * spc_px_per_gap
        line_w = fnt.getlength(para) * 1.08 + extra_spc
        max_para_w = max(max_para_w, line_w)
        total_lines += max(1, math.ceil(line_w / usable_w_px))
    else:
      eff_units = max(1.0, usable_w_px / px_size)
      for para in clean.split("\n"):
        u = sum(1.08 if ord(ch) > 127 else 0.60 for ch in para)
        extra_u = (max(0, len(para) - 1) * spc_px_per_gap) / max(1.0, px_size)
        max_para_w = max(max_para_w, (u + extra_u) * px_size)
        total_lines += max(1, math.ceil((u + extra_u) / eff_units))
    if total_lines == 1:
      needed_h_px = px_size * single_line_factor
    else:
      needed_h_px = px_size * single_line_factor + (total_lines - 1) * px_size * max(1.28, ls * 1.08)
    # Prevent single-token horizontal overflow (e.g. giant numerals/issue tags)
    fits_w = (max_para_w <= usable_w_px) or (total_lines > 1 and max_para_w > usable_w_px)
    if needed_h_px <= usable_h_px and (fits_w or len(clean) > 6):
      break
    pt = round(pt - 0.5, 1)
  return pt


def cover_crop_pil(img: Any, tw: int, th: int) -> Any:
  """Aspect-ratio preserving center cover crop (prevents image stretching)."""
  iw, ih = img.size
  src_ar = iw / max(1, ih)
  dst_ar = tw / max(1, th)
  if src_ar > dst_ar:
    nh = ih
    nw = max(1, int(round(nh * dst_ar)))
    x0 = (iw - nw) // 2
    y0 = 0
  else:
    nw = iw
    nh = max(1, int(round(nw / dst_ar)))
    x0 = 0
    y0 = (ih - nh) // 2
  cropped = img.crop((x0, y0, x0 + nw, y0 + nh))
  return cropped.resize((max(1, tw), max(1, th)), Image.Resampling.LANCZOS)


def resolve_and_downsample_image(
    raw_path: str | None,
    asset_dir: Path,
    bp_dir: Path | None = None,
    max_dim: int = 1600,
    quality: int = 86,
    target_ar: float | None = None,
    stats_sink: list[dict[str, Any]] | None = None,
) -> str | None:
  """Resolve image path, optionally center-crop to target aspect ratio, and downsample heavy photos."""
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
      ar_diff = abs((w0 / max(1, h0)) - target_ar) if target_ar else 0.0
      need_crop = bool(target_ar and ar_diff > 0.14)
      need_shrink = max(w0, h0) > max_dim or orig_bytes > 560_000
      if not need_crop and not need_shrink:
        return str(p)

      work = im.copy()
      if need_crop and target_ar:
        src_ar = w0 / max(1, h0)
        if src_ar > target_ar:
          nw = max(1, int(round(h0 * target_ar)))
          x0 = (w0 - nw) // 2
          work = work.crop((x0, 0, x0 + nw, h0))
        else:
          nh = max(1, int(round(w0 / target_ar)))
          y0 = (h0 - nh) // 2
          work = work.crop((0, y0, w0, y0 + nh))

      cw, ch = work.size
      scale = min(1.0, max_dim / float(max(cw, ch)))
      nw, nh = max(1, int(round(cw * scale))), max(1, int(round(ch * scale)))
      has_alpha = work.mode in ("RGBA", "LA") or (work.mode == "P" and "transparency" in work.info)
      ar_key = f"{target_ar:.3f}" if target_ar else "raw"
      key = hashlib.md5(f"{p.resolve()}:{orig_bytes}:{max_dim}:{ar_key}".encode("utf-8")).hexdigest()[:12]
      ext = ".png" if has_alpha else ".jpg"
      dest = asset_dir / f"opt_{key}{ext}"
      if not dest.exists():
        asset_dir.mkdir(parents=True, exist_ok=True)
        resized = work.resize((nw, nh), Image.Resampling.LANCZOS) if scale < 1.0 else work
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


@dataclass
class ThemeColors:
  """Resolved color tokens for a single slide surface ('light' | 'dark' | 'hero')."""
  mode: str
  bg: RGBColor
  bg_hx: str
  surf: RGBColor
  surf_hx: str
  surf_alt: RGBColor
  surf_alt_hx: str
  ink: RGBColor
  ink_hx: str
  muted: RGBColor
  muted_hx: str
  line: RGBColor
  line_hx: str
  acc: RGBColor
  acc_hx: str
  acc_soft: RGBColor
  acc_soft_hx: str
  sec: RGBColor
  sec_hx: str
  on_acc: RGBColor
  on_acc_hx: str
  is_dark: bool
  is_hero: bool = False

  def __getitem__(self, key: str) -> Any:
    return getattr(self, key)


@dataclass
class SafeBox:
  """Usable content bounding box on the 1920x1080 canvas provided by chrome_styles."""
  x: float = 96.0
  y: float = 84.0
  w: float = 1728.0
  h: float = 908.0

  @property
  def right(self) -> float:
    return self.x + self.w

  @property
  def bottom(self) -> float:
    return self.y + self.h

  @property
  def cx(self) -> float:
    return self.x + self.w / 2.0

  @property
  def cy(self) -> float:
    return self.y + self.h / 2.0

  def inset(self, dx: float = 0.0, dy: float = 0.0) -> "SafeBox":
    return SafeBox(self.x + dx, self.y + dy, max(64.0, self.w - 2 * dx), max(64.0, self.h - 2 * dy))


@dataclass
class MorphContext:
  """Cross-slide choreography metadata passed from Pass 1 planning into Pass 2 slide rendering."""
  incoming_fx: str = ""
  outgoing_fx: str = ""
  shared_anchors_in: set[str] = field(default_factory=set)
  shared_anchors_out: set[str] = field(default_factory=set)
  section_index: int = 1
  section_num_str: str = "01"
  prev_theme_mode: str = "light"
  next_theme_mode: str = "light"
  transition_preset: str = "cinema_morph"
  extra: dict[str, Any] = field(default_factory=dict)


def extract_shape_spid(shape: Any) -> str:
  """Extract the OOXML integer spid string from any python-pptx shape (sp/pic/graphicFrame)."""
  el = shape._element
  for path in (
      "./p:nvSpPr/p:cNvPr",
      "./p:nvPicPr/p:cNvPr",
      "./p:nvGraphicFramePr/p:cNvPr",
      "./p:nvGrpSpPr/p:cNvPr",
      "./p:nvCxnSpPr/p:cNvPr",
  ):
    hits = el.xpath(path)
    if hits:
      sid = hits[0].get("id")
      if sid:
        return str(sid)
  cnv = el.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
  if cnv is not None and cnv.get("id"):
    return str(cnv.get("id"))
  return ""


@dataclass
class AnimEntry:
  spid: str
  name: str
  role: str
  group: int = 0
  effect_hint: str = ""


class AnimRecorder:
  """Records semantic animation roles for shapes so animation_engine can inject valid <p:timing>."""
  SKIP_ROLES = {None, "", "chrome", "bg", "morph_anchor", "static"}

  def __init__(self) -> None:
    self.entries: list[AnimEntry] = []
    self._seen_spids: set[str] = set()

  def record(self, shape: Any, role: str | None, group: int = 0, effect_hint: str = "") -> None:
    if role in self.SKIP_ROLES:
      return
    name = str(getattr(shape, "name", "") or "")
    # CRITICAL: Never hide/animate !! Morph anchors with entrance animations or Morph breaks!
    if name.startswith("!!"):
      return
    spid = extract_shape_spid(shape)
    if not spid or spid in self._seen_spids:
      return
    self._seen_spids.add(spid)
    self.entries.append(AnimEntry(spid=spid, name=name, role=str(role), group=int(group), effect_hint=effect_hint))


def _strip_default_shape_style(shape: Any) -> None:
  """Remove PowerPoint default <p:style> so Accent1 blue fills/shadows never leak onto custom shapes."""
  style_el = shape._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}style")
  if style_el is not None:
    shape._element.remove(style_el)


def apply_3d_rotation(
    shape: Any,
    lat: float = 0.0,
    lon: float = 0.0,
    rev: float = 0.0,
    camera_preset: str = "perspectiveRelaxed",
    extrusion_pt: float = 0.0,
    material: str = "matte",
) -> Any:
  """Inject schema-valid DrawingML <a:scene3d> + optional <a:sp3d> for true 3D Morph transitions."""
  spPr = shape._element.spPr
  for tag in ("a:scene3d", "a:sp3d"):
    for node in spPr.findall(qn(tag)):
      spPr.remove(node)

  def _ang(deg: float) -> int:
    # Normalize to [0, 360) degrees in 60,000ths of a degree
    d = float(deg) % 360.0
    return int(round(d * 60000))

  scene_xml = (
      f'<a:scene3d {nsdecls("a")}>'
      f'  <a:camera prst="{camera_preset}">'
      f'    <a:rot lat="{_ang(lat)}" lon="{_ang(lon)}" rev="{_ang(rev)}"/>'
      f'  </a:camera>'
      f'  <a:lightRig rig="threePt" dir="t">'
      f'    <a:rot lat="0" lon="0" rev="1200000"/>'
      f'  </a:lightRig>'
      f'</a:scene3d>'
  )
  spPr.append(parse_xml(scene_xml))
  if extrusion_pt > 0:
    ext_emu = int(round(extrusion_pt * 12700))
    sp3d_xml = f'<a:sp3d {nsdecls("a")} extrusionH="{ext_emu}" prstMaterial="{material}"/>'
    spPr.append(parse_xml(sp3d_xml))
  return shape


def apply_image_crop(pic_shape: Any, left: float = 0.0, top: float = 0.0, right: float = 0.0, bottom: float = 0.0) -> Any:
  """Set exact DrawingML <a:srcRect> crop percentages (0.0..0.45) for Ken Burns Morph zoom/pan."""
  blipFill = pic_shape._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}blipFill")
  if blipFill is None:
    return pic_shape
  for old in list(blipFill.findall(qn("a:srcRect"))):
    blipFill.remove(old)
  attrs = []
  for k, v in (("l", left), ("t", top), ("r", right), ("b", bottom)):
    if v:
      attrs.append(f'{k}="{int(round(max(-0.4, min(0.48, float(v))) * 100000))}"')
  attr_str = (" " + " ".join(attrs)) if attrs else ""
  src_rect = parse_xml(f'<a:srcRect {nsdecls("a")}{attr_str}/>')
  stretch = blipFill.find(qn("a:stretch"))
  if stretch is not None:
    stretch.addprevious(src_rect)
  else:
    blipFill.append(src_rect)
  return pic_shape


def _set_run_fonts_and_spacing(
    run: Any,
    cjk_font: str,
    latin_font: str,
    spc: int | None = None,
    lang: str = "zh-CN",
) -> None:
  """Bind dual-track <a:latin> + <a:ea> + <a:cs> and optional character spacing (spc) on a run."""
  rPr = run._r.get_or_add_rPr()
  rPr.set("lang", lang)
  rPr.set("altLang", "en-US")
  if spc is not None and int(spc) != 0:
    rPr.set("spc", str(int(spc)))

  # Remove any stale font tags to keep strict schema order: latin -> ea -> cs
  for tag in ("a:latin", "a:ea", "a:cs"):
    for old in list(rPr.findall(qn(tag))):
      rPr.remove(old)

  latin_el = parse_xml(f'<a:latin {nsdecls("a")} typeface="{html_lib.escape(latin_font)}"/>')
  ea_el = parse_xml(f'<a:ea {nsdecls("a")} typeface="{html_lib.escape(cjk_font)}"/>')
  cs_el = parse_xml(f'<a:cs {nsdecls("a")} typeface="{html_lib.escape(cjk_font)}"/>')
  rPr.append(latin_el)
  rPr.append(ea_el)
  rPr.append(cs_el)


def _apply_run_text_effects(
    run: Any,
    *,
    grad_top_hex: str | None = None,
    grad_bot_hex: str | None = None,
    outline_hex: str | None = None,
    outline_pt: float = 0.0,
    shadow_alpha: int = 0,
    shadow_blur_pt: float = 10.0,
    shadow_dist_pt: float = 3.5,
) -> None:
  """Inject strict ECMA-376 DrawingML WordArt styling (<a:ln> -> <a:gradFill> -> <a:effectLst>) before fonts."""
  rPr = run._r.get_or_add_rPr()

  # Clean any prior style children we manage so repeated calls stay schema-valid
  for tag in ("a:ln", "a:effectLst"):
    for old in list(rPr.findall(qn(tag))):
      rPr.remove(old)

  if grad_top_hex and grad_bot_hex:
    for tag in ("a:solidFill", "a:gradFill", "a:noFill"):
      for old in list(rPr.findall(qn(tag))):
        rPr.remove(old)

  # Anchor insertion strictly BEFORE a:latin / a:ea / a:cs (ECMA-376 CT_TextCharacterProperties order)
  first_font = None
  for ftag in ("a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill", "a:latin", "a:ea", "a:cs", "a:extLst"):
    cand = rPr.find(qn(ftag))
    if cand is not None:
      first_font = cand
      break

  def _insert_before_fonts(node: Any) -> None:
    if first_font is not None:
      first_font.addprevious(node)
    else:
      rPr.append(node)

  # 1. Optional delicate rim outline (<a:ln>) must come BEFORE fill
  if outline_hex and outline_pt > 0:
    w_emu = max(3175, int(round(outline_pt * 12700)))
    ohx = outline_hex.strip().lstrip("#").upper()
    ln_el = parse_xml(
        f'<a:ln {nsdecls("a")} w="{w_emu}" cap="rnd">'
        f'  <a:solidFill><a:srgbClr val="{ohx}"><a:alpha val="62000"/></a:srgbClr></a:solidFill>'
        f'</a:ln>'
    )
    # Insert ln before any existing solidFill as well
    existing_fill = rPr.find(qn("a:solidFill")) or rPr.find(qn("a:gradFill"))
    if existing_fill is not None:
      existing_fill.addprevious(ln_el)
    else:
      _insert_before_fonts(ln_el)

  # 2. Optional luminous gradient fill (<a:gradFill>) for genuine native WordArt
  if grad_top_hex and grad_bot_hex:
    thx = grad_top_hex.strip().lstrip("#").upper()
    bhx = grad_bot_hex.strip().lstrip("#").upper()
    gf_el = parse_xml(
        f'<a:gradFill {nsdecls("a")} flip="none" rotWithShape="1">'
        f'  <a:gsLst>'
        f'    <a:gs pos="0"><a:srgbClr val="{thx}"/></a:gs>'
        f'    <a:gs pos="62000"><a:srgbClr val="{thx}"/></a:gs>'
        f'    <a:gs pos="100000"><a:srgbClr val="{bhx}"/></a:gs>'
        f'  </a:gsLst>'
        f'  <a:lin ang="5400000" scaled="1"/>'
        f'</a:gradFill>'
    )
    _insert_before_fonts(gf_el)

  # 3. Optional cinema drop shadow (<a:effectLst><a:outerShdw>)
  if shadow_alpha > 0:
    blur_emu = max(12700, int(round(shadow_blur_pt * 12700)))
    dist_emu = max(0, int(round(shadow_dist_pt * 12700)))
    eff_el = parse_xml(
        f'<a:effectLst {nsdecls("a")}>'
        f'  <a:outerShdw blurRad="{blur_emu}" dist="{dist_emu}" dir="5400000" algn="ctr" rotWithShape="0">'
        f'    <a:srgbClr val="080A0C"><a:alpha val="{max(10000, min(90000, int(shadow_alpha)))}"/></a:srgbClr>'
        f'  </a:outerShdw>'
        f'</a:effectLst>'
    )
    _insert_before_fonts(eff_el)


class SlideContext:
  """Unified drawing & metadata context passed into every Chrome, Morph FX, and Archetype renderer."""

  def __init__(
      self,
      slide: Any,
      slide_idx: int,
      total: int,
      sdata: dict[str, Any],
      template: dict[str, Any],
      colors: ThemeColors,
      typography: dict[str, str],
      asset_dir: Path,
      *,
      safe_box: SafeBox | None = None,
      morph: MorphContext | None = None,
      is_wps: bool = False,
      editable_titles: bool = True,
      chrome_style: str = "editorial_minimal",
      density: str = "rich",
      wordart_mode: str = "all",
      active_effects: set[str] | None = None,
      bp_dir: Path | None = None,
      attribution_map: dict[str, str] | None = None,
      downsample_stats: list[dict[str, Any]] | None = None,
      empty_image_slots: list[dict[str, Any]] | None = None,
      credits: list[str] | None = None,
      group_members: list[str] | None = None,
      spotlight_standalone: bool = False,
      colors_resolver: Any = None,
  ) -> None:
    self.slide = slide
    self.slide_idx = slide_idx
    self.slide_num = slide_idx + 1
    self.total = total
    self.sdata = sdata
    self.content = sdata.get("content", {})
    self.template = template
    self.colors = colors
    self.c = colors  # concise alias
    self.typography = typography
    self.asset_dir = asset_dir
    self.safe_box = safe_box or SafeBox()
    self.morph = morph or MorphContext()
    self.anim = AnimRecorder()
    self.is_wps = is_wps
    self.editable_titles = editable_titles
    self.chrome_style = chrome_style
    d_raw = str(density or "rich").strip().lower()
    self.density = d_raw if d_raw in ("rich", "balanced", "minimal") else "rich"
    wa_raw = str(wordart_mode or "all").strip().lower()
    self.wordart_mode = wa_raw if wa_raw in ("all", "hero", "off") else "all"
    self.active_effects = set(active_effects or ())
    self.bp_dir = bp_dir
    self.attribution_map = attribution_map or {}
    self.downsample_stats = downsample_stats
    self.empty_image_slots = empty_image_slots
    self.credits = credits
    self.group_members = group_members or []
    self.spotlight_standalone = spotlight_standalone
    self._colors_resolver = colors_resolver

  def colors_for(self, mode: str | bool) -> ThemeColors:
    """Resolve alternate surface colors ('light' | 'dark' | 'hero' or legacy bool is_dark)."""
    if self._colors_resolver is not None:
      return self._colors_resolver(mode)
    return self.colors

  def font_pair(self, role: str = "body") -> tuple[str, str]:
    """Return (cjk_font, latin_font) pair for semantic text role."""
    t = self.typography
    r = (role or "body").lower()
    if r in ("hero", "display"):
      return t["cjk_display"], t["latin_display"]
    if r in ("serif", "title", "heading", "quote"):
      return t["cjk_serif"], t["latin_serif"]
    if r in ("kpi", "metric", "section_num"):
      return t["cjk_display"], t["latin_kpi"]
    if r in ("mono", "code", "eyebrow", "label"):
      return t["cjk_body"], t["latin_mono"] if r in ("mono", "code") else t["latin_display"]
    if r == "light":
      return t["cjk_light"], t["latin_body"]
    return t["cjk_body"], t["latin_body"]

  def add_shape_kind(
      self,
      mso_shape: MSO_SHAPE,
      x: float,
      y: float,
      w: float,
      h: float,
      *,
      fill: RGBColor | str | None = None,
      alpha: int = 100,
      border: RGBColor | str | None = None,
      border_pt: float = 1.0,
      name: str | None = None,
      rot: float = 0.0,
      anim_role: str | None = None,
      anim_group: int = 0,
      effect_hint: str = "",
  ) -> Any:
    shp = self.slide.shapes.add_shape(mso_shape, px(x), px(y), px(w), px(h))
    _strip_default_shape_style(shp)
    if fill is not None:
      col = rgb(fill) if isinstance(fill, str) else fill
      shp.fill.solid()
      shp.fill.fore_color.rgb = col
      if alpha < 100:
        srgb = shp._element.spPr.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
        if srgb is not None:
          srgb.append(parse_xml(f'<a:alpha {nsdecls("a")} val="{max(0, min(100000, int(alpha * 1000)))}"/>'))
    else:
      shp.fill.background()
    if border is not None:
      bcol = rgb(border) if isinstance(border, str) else border
      shp.line.color.rgb = bcol
      shp.line.width = Pt(border_pt)
    else:
      shp.line.fill.background()
    if rot:
      shp.rotation = float(rot)
    if name:
      shp.name = name
    self.anim.record(shp, anim_role, group=anim_group, effect_hint=effect_hint)
    return shp

  def add_rect(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      *,
      fill: RGBColor | str | None = None,
      alpha: int = 100,
      border: RGBColor | str | None = None,
      border_pt: float = 1.0,
      rounded: bool = False,
      corner_radius: float | None = None,
      name: str | None = None,
      rot: float = 0.0,
      anim_role: str | None = None,
      anim_group: int = 0,
      effect_hint: str = "",
  ) -> Any:
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shp = self.add_shape_kind(
        kind, x, y, w, h,
        fill=fill, alpha=alpha, border=border, border_pt=border_pt,
        name=name, rot=rot, anim_role=anim_role, anim_group=anim_group, effect_hint=effect_hint,
    )
    if rounded:
      if corner_radius is not None:
        shp.adjustments[0] = max(0.0, min(0.5, float(corner_radius)))
      else:
        shp.adjustments[0] = 0.45 if h <= 64 else 0.05
    return shp

  def add_oval(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      *,
      fill: RGBColor | str | None = None,
      alpha: int = 100,
      border: RGBColor | str | None = None,
      border_pt: float = 1.2,
      name: str | None = None,
      anim_role: str | None = None,
      anim_group: int = 0,
      effect_hint: str = "",
  ) -> Any:
    return self.add_shape_kind(
        MSO_SHAPE.OVAL, x, y, w, h,
        fill=fill, alpha=alpha, border=border, border_pt=border_pt,
        name=name, anim_role=anim_role, anim_group=anim_group, effect_hint=effect_hint,
    )

  def add_line(
      self,
      x: float,
      y: float,
      w: float,
      h: float = 1.2,
      *,
      color: RGBColor | str | None = None,
      alpha: int = 100,
      name: str | None = None,
      anim_role: str | None = None,
      anim_group: int = 0,
  ) -> Any:
    return self.add_rect(
        x, y, w, h,
        fill=(color if color is not None else self.c.line),
        alpha=alpha, border=None, name=name,
        anim_role=anim_role, anim_group=anim_group, effect_hint="wipe",
    )

  def add_gradient_fade_rect(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      hx: str,
      a_start: int = 86000,
      a_mid: int = 38000,
      ang: int = 0,
      name: str | None = None,
  ) -> Any:
    shp = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    _strip_default_shape_style(shp)
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(hx)
    shp.line.fill.background()
    clean_hex = hx.strip().lstrip("#").upper()
    spPr = shp._element.spPr
    grad_xml = (
        f'<a:gradFill {nsdecls("a")} flip="none" rotWithShape="1">'
        f'  <a:gsLst>'
        f'    <a:gs pos="0"><a:srgbClr val="{clean_hex}"><a:alpha val="{a_start}"/></a:srgbClr></a:gs>'
        f'    <a:gs pos="55000"><a:srgbClr val="{clean_hex}"><a:alpha val="{a_mid}"/></a:srgbClr></a:gs>'
        f'    <a:gs pos="100000"><a:srgbClr val="{clean_hex}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        f'  </a:gsLst>'
        f'  <a:lin ang="{int(ang) * 60000}" scaled="1"/>'
        f'</a:gradFill>'
    )
    grad_el = parse_xml(grad_xml)
    solid_el = spPr.find(qn("a:solidFill"))
    if solid_el is not None:
      solid_el.addprevious(grad_el)
      spPr.remove(solid_el)
    else:
      spPr.append(grad_el)
    if name:
      shp.name = name
    return shp

  def add_tb(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      text: Any,
      *,
      pt: float = 15.0,
      col: RGBColor | str | None = None,
      role: str = "body",
      cjk_font: str | None = None,
      latin_font: str | None = None,
      bold: bool = False,
      italic: bool = False,
      align: PP_ALIGN = PP_ALIGN.LEFT,
      valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
      ls: float = 1.48,
      spc: int | None = None,
      name: str | None = None,
      autofit: bool = True,
      min_pt: float = 10.5,
      rot: float = 0.0,
      anim_role: str | None = None,
      anim_group: int = 0,
      effect_hint: str = "",
      highlight_col: RGBColor | str | None = None,
      text_shadow: bool = False,
  ) -> Any:
    def_cjk, def_lat = self.font_pair(role)
    eff_cjk = cjk_font or def_cjk
    eff_lat = latin_font or def_lat
    eff_spc = spc if spc is not None else typo.SPACING_PRESETS.get(role, 0)
    raw_text = str(text or "")
    eff_min = min(float(min_pt), 9.0) if h <= 36 else float(min_pt)
    eff_pt = autofit_font_pt(raw_text, w, h, pt, ls=ls, font_hint=eff_cjk, min_pt=eff_min, spc=eff_spc) if autofit else float(pt)

    # Zero vertical text-frame padding on compact boxes & ensure single-line CJK ascent height never clips
    compact = h <= 96
    eff_h = float(h)
    if "\n" not in raw_text and len(raw_text) <= 44:
      has_cjk_txt = any(ord(ch) > 127 for ch in raw_text)
      min_single_h = eff_pt * (3.28 if has_cjk_txt else 3.16) + (4.0 if compact else 8.0)
      if eff_h < min_single_h and (min_single_h - eff_h) <= max(22.0, eff_h * 0.48):
        eff_h = round(min_single_h, 1)

    tb = self.slide.shapes.add_textbox(px(x), px(y), px(w), px(eff_h))
    if name:
      tb.name = name
    if rot:
      tb.rotation = float(rot)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = px(3)
    tf.margin_right = px(3)
    tf.margin_top = px(0 if compact else 2)
    tf.margin_bottom = px(0 if compact else 2)

    base_col = (rgb(col) if isinstance(col, str) else col) if col is not None else self.c.ink
    hi_col = (rgb(highlight_col) if isinstance(highlight_col, str) else highlight_col) if highlight_col is not None else self.c.acc

    lines = raw_text.split("\n")
    for li, ln in enumerate(lines):
      p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
      p.alignment = align
      p.line_spacing = ls
      # Support **inline emphasis** cleanly
      parts = re.split(r"(\*\*.+?\*\*)", ln) if "**" in ln else [ln]
      for part in parts:
        if not part:
          continue
        is_hi = part.startswith("**") and part.endswith("**") and len(part) > 4
        seg = part[2:-2] if is_hi else part
        r = p.add_run()
        r.text = seg
        r.font.name = eff_lat
        r.font.size = Pt(eff_pt)
        r.font.bold = True if is_hi else bold
        r.font.italic = italic
        r.font.color.rgb = hi_col if is_hi else base_col
        _set_run_fonts_and_spacing(r, eff_cjk, eff_lat, spc=eff_spc)
        if text_shadow:
          _apply_run_text_effects(r, shadow_alpha=58000, shadow_blur_pt=8.0, shadow_dist_pt=2.5)

    self.anim.record(tb, anim_role, group=anim_group, effect_hint=effect_hint)
    return tb

  def mix_hex(self, hx_a: str, hx_b: str, t: float) -> str:
    ra, ga, ba = hex_to_tuple(hx_a)
    rb, gb, bb = hex_to_tuple(hx_b)
    tt = max(0.0, min(1.0, float(t)))
    return tuple_to_hex((
        int(round(ra + (rb - ra) * tt)),
        int(round(ga + (gb - ga) * tt)),
        int(round(ba + (bb - ba) * tt)),
    ))

  def pop_palette(self) -> list[str]:
    """Return 4 vibrant, harmonious human-craft hues [acc, sec, pop_a, pop_b] derived from active palette."""
    def _rotate(hx: str, deg: float, sat_boost: float = 0.08) -> str:
      r, g, b = hex_to_tuple(hx)
      h, l, s = colorsys.rgb_to_hls(r / 255.0, g / 255.0, b / 255.0)
      nh = (h + deg / 360.0) % 1.0
      ns = max(0.28, min(0.84, s + sat_boost))
      if self.c.is_dark or self.c.is_hero:
        nl = max(0.56, min(0.78, l + 0.08))
      else:
        nl = max(0.32, min(0.56, l))
      # Avoid cliché cyber purple-cyan neon by gently nudging pure violet hues warmer
      deg_h = nh * 360.0
      if 262.0 <= deg_h <= 306.0:
        nh = (deg_h + 38.0) / 360.0
      nr, ng, nb = colorsys.hls_to_rgb(nh, nl, ns)
      return tuple_to_hex((round(nr * 255), round(ng * 255), round(nb * 255)))

    pop_a = _rotate(self.c.acc_hx, 44.0, sat_boost=0.10)
    pop_b = _rotate(self.c.acc_hx, -138.0, sat_boost=0.06)
    sec_use = self.c.sec_hx if self.c.sec_hx.upper() != self.c.acc_hx.upper() else _rotate(self.c.acc_hx, -46.0)
    return [self.c.acc_hx, sec_use, pop_a, pop_b]

  def is_rich(self) -> bool:
    return self.density == "rich"

  def use_wordart(self, is_hero_level: bool = False) -> bool:
    if self.wordart_mode == "off":
      return False
    if self.wordart_mode == "hero":
      return is_hero_level
    return True

  def add_highlight_strip(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      color: str | None = None,
      *,
      alpha: int = 28,
      rot: float = -1.4,
      name: str | None = None,
      anim_role: str | None = "bg",
      anim_group: int = 0,
  ) -> Any:
    """Painterly angled highlighter marker / washi-tape slash (borderless, handmade human flavor!)."""
    col = color or self.pop_palette()[2]
    shp = self.add_shape_kind(
        MSO_SHAPE.RECTANGLE, x, y, w, h,
        fill=col, alpha=alpha, border=None, rot=rot,
        name=name or "fx_highlighter", anim_role=anim_role, anim_group=anim_group,
    )
    return shp

  def add_organic_wash(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      color: str | None = None,
      *,
      alpha: int = 12,
      border: str | None = None,
      border_pt: float = 1.6,
      name: str | None = None,
      anim_role: str | None = "bg",
      anim_group: int = 0,
  ) -> Any:
    """Soft translucent organic circle/ellipse wash or subtle editorial ring (zero harsh line clash)."""
    col = color or self.pop_palette()[0]
    eff_border = self.mix_hex(self.c.bg_hx, border, 0.34) if (border and self.is_rich() and alpha <= 0) else border
    return self.add_shape_kind(
        MSO_SHAPE.OVAL, x, y, w, h,
        fill=(None if eff_border and alpha <= 0 else col),
        alpha=alpha, border=eff_border, border_pt=border_pt,
        name=name or "fx_wash", anim_role=anim_role, anim_group=anim_group,
    )

  def add_stamp_tag(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      text: str,
      *,
      color: str | None = None,
      rot: float = -2.2,
      pt: float = 12.0,
      align: PP_ALIGN = PP_ALIGN.LEFT,
      anim_role: str | None = "header",
      anim_group: int = 0,
  ) -> Any:
    """Borderless tilted human stamp / highlighter label (NO rectangle border box!)."""
    txt = str(text or "").strip()
    if not txt:
      return None
    col = color or self.c.acc_hx
    eff_h = max(float(h), float(pt) * 4.9 + 6.0)
    if self.is_rich():
      # Soft tilted brush underline behind bare colored label
      ul_w = min(w * 0.92, max(64.0, len(txt) * pt * 1.18))
      ul_x = x if align == PP_ALIGN.LEFT else (x + (w - ul_w) * 0.5 if align == PP_ALIGN.CENTER else x + w - ul_w)
      self.add_highlight_strip(
          ul_x - 6, y + eff_h * 0.50, ul_w + 12, max(10.0, min(14.0, eff_h * 0.28)),
          color=col, alpha=20 if not self.c.is_dark else 32, rot=rot, anim_role=anim_role,
      )
    return self.add_tb(
        x, y, w, eff_h, txt,
        pt=pt, col=col, role="eyebrow", bold=True,
        align=align, valign=MSO_ANCHOR.MIDDLE,
        rot=(rot if self.is_rich() else 0.0),
        anim_role=anim_role, anim_group=anim_group,
    )

  def add_human_flourish_layer(self) -> None:
    """Deterministic lively human-collage background richness (zero boxes, strictly behind content!)."""
    if not self.is_rich():
      return
    arch = str(self.sdata.get("archetype") or "").strip().lower()
    if arch.startswith("cover_") or arch in ("gif_ending", "spotlight_steps"):
      return

    c = self.c
    pals = self.pop_palette()
    p0, p1, p2, p3 = pals[0], pals[1], pals[2], pals[3]
    is_dark_like = c.is_dark or c.is_hero
    wash_a = 15 if is_dark_like else 11
    ring_a = 30 if is_dark_like else 24
    variant = self.slide_num % 5

    # Giant bleeding translucent oval washes + hollow rings + playful angled slashes
    if variant == 0:
      self.add_organic_wash(1480, -180, 680, 680, p0, alpha=wash_a)
      self.add_organic_wash(1380, 740, 480, 480, p2, alpha=wash_a)
      self.add_organic_wash(-140, 680, 420, 420, p1, alpha=wash_a)
      self.add_organic_wash(1540, -60, 460, 460, None, alpha=0, border=p3, border_pt=2.0)
      self.add_highlight_strip(-40, 968, 360, 12, p2, alpha=38, rot=-8.0)
    elif variant == 1:
      self.add_organic_wash(-200, -160, 640, 640, p2, alpha=wash_a)
      self.add_organic_wash(1520, 560, 620, 620, p1, alpha=wash_a)
      self.add_organic_wash(1460, -120, 360, 360, p3, alpha=wash_a)
      self.add_organic_wash(-100, 740, 340, 340, None, alpha=0, border=p0, border_pt=2.2)
      self.add_highlight_strip(1620, 88, 360, 11, p0, alpha=36, rot=-14.0)
    elif variant == 2:
      self.add_organic_wash(1420, 120, 720, 720, p3, alpha=wash_a)
      self.add_organic_wash(-160, 560, 620, 620, p0, alpha=wash_a)
      self.add_organic_wash(760, -240, 520, 520, p2, alpha=max(7, wash_a - 3))
      self.add_organic_wash(120, 820, 260, 260, None, alpha=0, border=p1, border_pt=1.8)
      self.add_highlight_strip(1640, 980, 340, 11, p2, alpha=38, rot=12.0)
    elif variant == 3:
      self.add_organic_wash(-180, 220, 660, 660, p1, alpha=wash_a)
      self.add_organic_wash(1460, -180, 600, 600, p2, alpha=wash_a)
      self.add_organic_wash(1180, 760, 540, 540, p0, alpha=wash_a)
      self.add_organic_wash(1580, 420, 300, 300, None, alpha=0, border=p3, border_pt=2.0)
      self.add_highlight_strip(-30, 120, 300, 10, p0, alpha=34, rot=11.0)
    else:
      self.add_organic_wash(1500, 640, 640, 640, p0, alpha=wash_a)
      self.add_organic_wash(880, -220, 580, 580, p3, alpha=max(7, wash_a - 3))
      self.add_organic_wash(-160, -120, 560, 560, p1, alpha=wash_a)
      self.add_organic_wash(1520, 100, 320, 320, None, alpha=0, border=p2, border_pt=2.0)
      self.add_highlight_strip(1600, 960, 360, 12, p3, alpha=ring_a, rot=-10.0)

    # Subtle giant bleeding tilted numeral / section watermark (generous box so 0 COM overflow!)
    wm_skip = {"fan_overview", "section_hero", "big_statement", "references_grid", "data_table_clean"}
    if arch not in wm_skip:
      wm_txt = f"{self.slide_num:02d}"
      wm_col = self.mix_hex(c.bg_hx, p0 if variant % 2 == 0 else p1, 0.11 if is_dark_like else 0.08)
      wm_x = 1180.0 if variant % 2 == 0 else -40.0
      wm_y = -60.0 if variant in (0, 2, 4) else 520.0
      wm_align = PP_ALIGN.RIGHT if variant % 2 == 0 else PP_ALIGN.LEFT
      self.add_tb(
          wm_x, wm_y, 780, 560, wm_txt,
          pt=184.0, col=wm_col, role="kpi", bold=True,
          align=wm_align, valign=MSO_ANCHOR.MIDDLE, ls=0.95,
          rot=(-7.0 if variant % 2 == 0 else 6.0),
          autofit=False, name="fx_wm_num", anim_role="bg",
      )

  def add_art_heading(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      text: Any,
      *,
      pt: float = 38.0,
      col_hex: str | None = None,
      accent_hex: str | None = None,
      role: str = "title",
      style_variant: str = "section",
      align: PP_ALIGN = PP_ALIGN.LEFT,
      valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
      ls: float = 1.16,
      min_pt: float = 20.0,
      rot: float = 0.0,
      name: str | None = None,
      anim_role: str | None = "header",
      anim_group: int = 0,
      spc: int | None = None,
  ) -> Any:
    """Universal editable DrawingML WordArt heading helper (used everywhere when wordart_mode=='all')."""
    txt = str(text or "").strip()
    if not txt:
      return None
    base_top = col_hex or self.c.ink_hx
    pals = self.pop_palette()
    is_hero_lvl = style_variant in ("hero", "kpi_hero", "giant")
    if not self.use_wordart(is_hero_level=is_hero_lvl):
      return self.add_tb(
          x, y, w, h, txt, pt=pt, col=base_top, role=role, bold=True,
          align=align, valign=valign, ls=ls, min_pt=min_pt, rot=rot,
          name=name, anim_role=anim_role, anim_group=anim_group, spc=spc,
      )

    # Harmonious dual-tone gradient that keeps crisp contrast on light, dark, and hero surfaces
    if self.c.is_hero:
      bot = accent_hex or self.mix_hex(base_top, pals[2], 0.28)
      outline = base_top
    elif self.c.is_dark:
      bot = accent_hex or self.mix_hex(base_top, pals[self.slide_num % len(pals)], 0.34)
      outline = self.mix_hex(base_top, "#FFFFFF", 0.35)
    else:
      bot = accent_hex or self.mix_hex(base_top, pals[self.slide_num % 2], 0.58)
      outline = self.mix_hex(base_top, pals[0], 0.45)

    return self.add_wordart_tb(
        x, y, w, h, txt,
        pt=pt, top_hex=base_top, bot_hex=bot, outline_hex=outline,
        align=align, valign=valign, ls=ls, min_pt=min_pt, spc=spc,
        rot=rot, style_variant=style_variant,
        name=name or f"wordart_{style_variant}",
        anim_role=anim_role, anim_group=anim_group,
    )

  def add_wordart_tb(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      text: Any,
      *,
      pt: float = 76.0,
      top_hex: str = "#FFFFFF",
      bot_hex: str = "#E6DCCB",
      outline_hex: str = "#FFFFFF",
      outline_pt: float = 0.65,
      align: PP_ALIGN = PP_ALIGN.CENTER,
      valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
      ls: float = 1.14,
      min_pt: float = 38.0,
      spc: int | None = None,
      rot: float = 0.0,
      style_variant: str = "hero",
      name: str = "wordart_hero_title",
      anim_role: str | None = "header",
      anim_group: int = 0,
      prefer_calligraphy: bool = False,
  ) -> Any:
    """Create 100% natively editable DrawingML WordArt (borderless, zero box, gradient + shadow + rim stroke)."""
    fam = str(self.template.get("family") or self.sdata.get("style_family") or "").strip().lower()
    use_callig = prefer_calligraphy or fam in ("eastern-epigraphy", "eastern-civic", "editorial-magazine", "museum-botanical")
    if style_variant == "kpi" or style_variant == "kpi_hero":
      cjk_font = self.typography.get("cjk_display", "Noto Sans SC Black")
      lat_font = self.typography.get("latin_kpi", "Bahnschrift SemiBold")
    elif style_variant == "accent":
      cjk_font = self.typography.get("cjk_serif", "Noto Serif SC SemiBold")
      lat_font = self.typography.get("latin_display", "Georgia")
    else:
      cjk_font = self.typography.get("cjk_display", "Noto Serif SC Black")
      if use_callig and typo.is_font_installed("STXingkai") and fam in ("eastern-epigraphy", "eastern-civic"):
        cjk_font = "STXingkai"
      elif use_callig and typo.is_font_installed("Noto Serif SC Black"):
        cjk_font = "Noto Serif SC Black"
      lat_font = self.typography.get("latin_display", "Georgia")

    if spc is not None:
      eff_spc = spc
    elif style_variant in ("kpi", "kpi_hero"):
      eff_spc = -25
    elif style_variant == "hero":
      eff_spc = 60 if len(str(text or "").strip()) <= 12 else 25
    else:
      eff_spc = 15

    # Tune outline & drop shadow per scale AND ink lightness (dark ink -> crisp light shadow even on dark/split slides!)
    _r, _g, _b = hex_to_tuple(top_hex)
    _ink_lum = (0.2126 * _r + 0.7152 * _g + 0.0722 * _b) / 255.0
    is_light_ink = _ink_lum >= 0.52
    if style_variant == "hero" or style_variant == "giant":
      if is_light_ink:
        use_out_pt, sh_a, sh_b, sh_d = outline_pt, 70000, 11.0, 3.8
      else:
        use_out_pt, sh_a, sh_b, sh_d = min(outline_pt, 0.25), 28000, 5.0, 2.0
    elif style_variant in ("kpi", "kpi_hero"):
      if is_light_ink:
        use_out_pt, sh_a, sh_b, sh_d = 0.42, 46000, 7.5, 2.6
      else:
        use_out_pt, sh_a, sh_b, sh_d = 0.22, 24000, 4.2, 1.6
    elif style_variant == "section":
      if is_light_ink:
        use_out_pt, sh_a, sh_b, sh_d = 0.32, 42000, 6.5, 2.4
      else:
        use_out_pt, sh_a, sh_b, sh_d = 0.0, 22000, 3.8, 1.5
    else:  # "accent"
      use_out_pt, sh_a, sh_b, sh_d = 0.0, (28000 if is_light_ink else 16000), 3.0, 1.2

    tb = self.add_tb(
        x, y, w, h, text,
        pt=pt, col=top_hex, role=("kpi" if style_variant in ("kpi", "kpi_hero") else "hero"),
        cjk_font=cjk_font, latin_font=lat_font,
        bold=True, align=align, valign=valign,
        ls=ls, spc=eff_spc, min_pt=min_pt, rot=rot,
        name=name, anim_role=anim_role, anim_group=anim_group,
    )
    for p in tb.text_frame.paragraphs:
      for r in p.runs:
        _apply_run_text_effects(
            r,
            grad_top_hex=top_hex,
            grad_bot_hex=bot_hex,
            outline_hex=(outline_hex if use_out_pt > 0 else None),
            outline_pt=use_out_pt,
            shadow_alpha=sh_a,
            shadow_blur_pt=sh_b,
            shadow_dist_pt=sh_d,
        )
    return tb

  def add_photo_backdrop(
      self,
      image_path: str | None,
      *,
      scrim_style: str = "cinema_center",
      name: str = "!!backdrop_photo",
  ) -> bool:
    """Place a full-bleed 16:9 individually editable <p:pic> photo + soft edge-to-edge cinema scrim (ZERO boxes)."""
    resolved = resolve_and_downsample_image(
        image_path, self.asset_dir, bp_dir=self.bp_dir,
        max_dim=1920, quality=88, target_ar=(CANVAS_W / CANVAS_H),
        stats_sink=self.downsample_stats,
    ) if image_path else None
    if not resolved or not Path(resolved).exists():
      return False

    pic = self.slide.shapes.add_picture(resolved, px(0), px(0), px(CANVAS_W), px(CANVAS_H))
    pic.name = name
    attr_txt = self.attribution_map.get(str(image_path)) or self.attribution_map.get(Path(str(image_path)).name)
    if attr_txt:
      cnv = pic._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
      if cnv is not None:
        cnv.set("descr", clamp_text(f"Backdrop Photo | {attr_txt}", 255))

    # Soft edge-to-edge camera vignette scrim (covers full 1920x1080 canvas so it is NEVER a floating box!)
    dark_hex = "0B0D10"
    if scrim_style == "cinema_left":
      self.add_gradient_fade_rect(0, 0, CANVAS_W, CANVAS_H, dark_hex, a_start=74000, a_mid=42000, ang=0, name="backdrop_scrim")
    elif scrim_style == "cinema_bottom":
      self.add_gradient_fade_rect(0, 0, CANVAS_W, CANVAS_H, dark_hex, a_start=72000, a_mid=46000, ang=270, name="backdrop_scrim")
    elif scrim_style == "paper_veil":
      # Soft surface-matched veil keeping ~16-18% real photo texture visible behind razor-sharp typography/citations
      self.add_rect(0, 0, CANVAS_W, CANVAS_H, fill=self.c.bg_hx, alpha=82, name="backdrop_scrim", anim_role="bg")
    else:
      # Balanced cinema dark veil keeping 48%+ real photo texture visible while guaranteeing crisp white WordArt contrast
      self.add_rect(0, 0, CANVAS_W, CANVAS_H, fill=f"#{dark_hex}", alpha=48, name="backdrop_scrim", anim_role="bg")
    return True

  def add_pic_or_placeholder(
      self,
      path: str | None,
      x: float,
      y: float,
      w: float,
      h: float,
      *,
      label: str = "",
      rot: float = 0.0,
      name: str | None = None,
      is_chart: bool = False,
      anim_role: str | None = "visual",
      anim_group: int = 0,
      crop: tuple[float, float, float, float] | None = None,
      cover_fit: bool = True,
      placeholder_style: str = "architectural",
  ) -> Any:
    target_ar = (w / max(1.0, h)) if (cover_fit and not is_chart and not crop) else None
    resolved = resolve_and_downsample_image(
        path, self.asset_dir, bp_dir=self.bp_dir,
        target_ar=target_ar, stats_sink=self.downsample_stats,
    ) if path else None
    if resolved and Path(resolved).exists():
      pic = self.slide.shapes.add_picture(resolved, px(x), px(y), px(w), px(h))
      if rot:
        pic.rotation = float(rot)
      if name:
        pic.name = name
      if crop:
        apply_image_crop(pic, *crop)
      attr_txt = self.attribution_map.get(str(path)) or self.attribution_map.get(Path(str(path)).name)
      if attr_txt or label:
        cnv = pic._element.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}cNvPr")
        if cnv is not None:
          raw_desc = f"{label} | {attr_txt}".strip(" |") if attr_txt else str(label)
          cnv.set("descr", clamp_text(raw_desc, 255))
      self.anim.record(pic, anim_role, group=anim_group, effect_hint="fade")
      return pic

    if not is_chart and self.empty_image_slots is not None:
      self.empty_image_slots.append({"slide": self.slide_num, "archetype": self.sdata.get("archetype", ""), "slot": name or label or "image"})

    # Borderless soft tonal placeholder (NO harsh wireframe box!)
    fill_c = self.c.acc_soft if self.is_rich() else (self.c.surf_alt if placeholder_style == "architectural" else self.c.surf)
    box = self.add_rect(x, y, w, h, fill=fill_c, alpha=(55 if self.is_rich() else 100), border=None, name=name, rot=rot, anim_role=anim_role, anim_group=anim_group)
    if w >= 200 and h >= 140 and rot == 0.0:
      self.add_organic_wash(x + w * 0.25, y + h * 0.12, min(w, h) * 0.72, min(w, h) * 0.72, self.c.acc_hx, alpha=20)
      self.add_highlight_strip(x + 24, y + 26, min(88.0, w * 0.24), 8.0, color=self.c.acc_hx, alpha=58, rot=-2.0)
      if label:
        self.add_tb(x + 24, y + h - 56, w - 48, 38, label, pt=12.5, col=self.c.ink, role="label", bold=True, valign=MSO_ANCHOR.BOTTOM)
    return box

  def add_native_three_line_table(
      self,
      x: float,
      y: float,
      w: float,
      h: float,
      headers: list[str],
      rows: list[list[str]],
      *,
      highlight_col: int | None = None,
      anim_role: str | None = "visual",
  ) -> Any:
    """Create a publication-grade 3-line native PowerPoint table (NO ugly vertical gridlines or blue fill)."""
    n_cols = max(1, len(headers))
    n_rows = 1 + len(rows)
    tbl_shape = self.slide.shapes.add_table(n_rows, n_cols, px(x), px(y), px(w), px(h))
    tbl = tbl_shape.table
    tbl.first_row = False
    tbl.horz_banding = False
    tbl.vert_banding = False

    # Distribute widths: first column slightly wider for metric/label names
    if n_cols >= 3:
      first_w = w * 0.28
      rest_w = (w - first_w) / (n_cols - 1)
      widths = [first_w] + [rest_w] * (n_cols - 1)
    else:
      widths = [w / n_cols] * n_cols
    for ci, cw in enumerate(widths):
      tbl.columns[ci].width = px(cw)

    row_h_header = min(72.0, h * 0.19)
    row_h_body = max(44.0, (h - row_h_header) / max(1, len(rows)))
    tbl.rows[0].height = px(row_h_header)
    for ri in range(1, n_rows):
      tbl.rows[ri].height = px(row_h_body)

    cjk_body, lat_body = self.font_pair("body")
    cjk_hdr, lat_hdr = self.font_pair("serif")

    def _style_cell_borders(cell: Any, top_hex: str | None, top_pt: float, bot_hex: str | None, bot_pt: float) -> None:
      tcPr = cell._tc.get_or_add_tcPr()
      for side in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for old in list(tcPr.findall(qn(side))):
          tcPr.remove(old)
      # Strict OOXML a:tcPr schema order: lnL, lnR, lnT, lnB MUST precede solidFill/noFill!
      lnL = parse_xml(f'<a:lnL {nsdecls("a")} w="0"><a:noFill/></a:lnL>')
      lnR = parse_xml(f'<a:lnR {nsdecls("a")} w="0"><a:noFill/></a:lnR>')
      if top_hex and top_pt > 0:
        w_emu = int(round(top_pt * 12700))
        lnT = parse_xml(f'<a:lnT {nsdecls("a")} w="{w_emu}"><a:solidFill><a:srgbClr val="{top_hex.lstrip("#").upper()}"/></a:solidFill></a:lnT>')
      else:
        lnT = parse_xml(f'<a:lnT {nsdecls("a")} w="0"><a:noFill/></a:lnT>')
      if bot_hex and bot_pt > 0:
        w_emu = int(round(bot_pt * 12700))
        lnB = parse_xml(f'<a:lnB {nsdecls("a")} w="{w_emu}"><a:solidFill><a:srgbClr val="{bot_hex.lstrip("#").upper()}"/></a:solidFill></a:lnB>')
      else:
        lnB = parse_xml(f'<a:lnB {nsdecls("a")} w="0"><a:noFill/></a:lnB>')
      for idx_ln, node_ln in enumerate((lnL, lnR, lnT, lnB)):
        tcPr.insert(idx_ln, node_ln)

    for ci, htxt in enumerate(headers):
      cell = tbl.cell(0, ci)
      is_hi = (highlight_col is not None and ci == int(highlight_col))
      if is_hi:
        cell.fill.solid()
        cell.fill.fore_color.rgb = self.c.acc_soft
      else:
        cell.fill.background()
      _style_cell_borders(cell, self.c.ink_hx, 2.0, self.c.ink_hx, 1.2)
      cell.vertical_anchor = MSO_ANCHOR.MIDDLE
      cell.margin_left = px(12)
      cell.margin_right = px(12)
      p = cell.text_frame.paragraphs[0]
      p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
      r = p.add_run()
      r.text = str(htxt)
      r.font.size = Pt(14.5)
      r.font.bold = True
      r.font.color.rgb = self.c.acc if is_hi else self.c.ink
      _set_run_fonts_and_spacing(r, cjk_hdr, lat_hdr, spc=20)

    for ri, rvals in enumerate(rows):
      is_last = (ri == len(rows) - 1)
      for ci in range(n_cols):
        cell = tbl.cell(ri + 1, ci)
        val = str(rvals[ci]) if ci < len(rvals) else ""
        is_hi = (highlight_col is not None and ci == int(highlight_col))
        if is_hi:
          cell.fill.solid()
          cell.fill.fore_color.rgb = self.c.acc_soft
        else:
          cell.fill.background()
        _style_cell_borders(cell, None, 0.0, self.c.ink_hx if is_last else self.c.line_hx, 1.8 if is_last else 0.6)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = px(12)
        cell.margin_right = px(12)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = val
        r.font.size = Pt(13.5 if len(rows) <= 5 else 12.0)
        r.font.bold = (ci == 0 or is_hi)
        r.font.color.rgb = self.c.acc if is_hi else (self.c.ink if ci == 0 else self.c.muted)
        _set_run_fonts_and_spacing(r, cjk_body, lat_body)

    self.anim.record(tbl_shape, anim_role, group=1, effect_hint="fade")
    return tbl_shape
