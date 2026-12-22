# -*- coding: utf-8 -*-
"""Closing, takeaways, cinematic finale & bibliography archetypes (3 layouts) for PPT — No AI v2.0.

Anti-box philosophy: unboxed oversized numeric takeaways with thin horizontal rules, one bold
contrast CTA monolith, pure vector cinema ending by default (GIF only when explicitly activated),
and auto-dual-column academic references supporting up to 14 entries cleanly.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from chrome_styles import _blend_hex, auto_ink_on, render_chrome
from slide_primitives import (
    CANVAS_H,
    CANVAS_W,
    SlideContext,
    clamp_text,
    px,
)


def _try_visual_assets() -> Any:
  try:
    import visual_assets  # type: ignore
    return visual_assets
  except Exception:
    return None


def _chrome_palette(ctx: SlideContext) -> tuple[str, str, str, str]:
  c = ctx.c
  if c.is_hero:
    return (
        c.ink_hx,
        _blend_hex(c.ink_hx, c.bg_hx, 0.28),
        _blend_hex(c.ink_hx, c.bg_hx, 0.64),
        c.ink_hx,
    )
  return c.ink_hx, c.muted_hx, c.line_hx, c.acc_hx


def _cta_panel_colors(ctx: SlideContext) -> tuple[str, str, str]:
  c = ctx.c
  if c.is_hero:
    dark_c = ctx.colors_for("dark")
    bg = dark_c.bg_hx if dark_c.bg_hx.upper() != c.bg_hx.upper() else "#141413"
    ink = auto_ink_on(bg, dark_ink="#141413", light_ink="#FAF8F4")
  elif c.is_dark:
    bg = c.acc_hx
    ink = c.on_acc_hx or auto_ink_on(bg)
  else:
    hero_c = ctx.colors_for("hero")
    bg = hero_c.bg_hx if hero_c.bg_hx.upper() != c.bg_hx.upper() else c.ink_hx
    ink = auto_ink_on(bg, dark_ink="#141413", light_ink="#FAF8F4")
  muted = _blend_hex(ink, bg, 0.26)
  return bg, ink, muted


def render_summary_takeaways(ctx: SlideContext) -> None:
  """Left 62% unboxed oversized 01/02/03 takeaways + right 34% single high-contrast CTA monolith."""
  ct = ctx.content
  sb = render_chrome(ctx)
  ink_hx, muted_hx, line_hx, acc_hx = _chrome_palette(ctx)

  # Top header spanning full left zone — WordArt!
  eyebrow = str(ct.get("eyebrow") or "SUMMARY · 核心结论").strip()
  title = str(ct.get("title") or "核心结论与下一步行动").strip()
  pals = ctx.pop_palette()
  ctx.add_stamp_tag(sb.x, sb.y + 2, sb.w * 0.72, 38, eyebrow.upper(), color=acc_hx, rot=-1.2, pt=12.5 if ctx.is_rich() else 10.5, anim_role="header")
  ctx.add_art_heading(
      sb.x, sb.y + 40, sb.w * 0.80, 92, title,
      pt=46.0 if ctx.is_rich() else 38.0, col_hex=ink_hx, accent_hex=pals[0],
      style_variant="section", ls=1.14, min_pt=24.0, anim_role="header",
  )

  # Left 62%: completely open unboxed rows with multi-hue WordArt numerals & larger copy
  left_w = sb.w * 0.615
  takeaways = list(ct.get("takeaways") or ct.get("items") or [])[:4]
  if not takeaways:
    takeaways = [{"heading": "核心洞察", "body": "请补充 3–4 条关键结论。"}]

  list_top = sb.y + (146.0 if ctx.is_rich() else 158.0)
  list_h = sb.bottom - list_top - 10.0
  row_step = list_h / float(len(takeaways))
  num_col_w = 118.0 if ctx.is_rich() else 104.0

  for i, tk in enumerate(takeaways):
    if isinstance(tk, dict):
      t_head = str(tk.get("heading") or tk.get("title") or "").strip()
      t_body = str(tk.get("body") or tk.get("desc") or "").strip()
      t_num = str(tk.get("num") or f"{i + 1:02d}").strip()
    else:
      t_head = str(tk or "").strip()
      t_body = ""
      t_num = f"{i + 1:02d}"

    ry = list_top + i * row_step
    tcol = ink_hx if ctx.c.is_hero else pals[i % len(pals)]
    ctx.add_art_heading(
        sb.x, ry + 8, num_col_w, min(102.0, row_step - 16), t_num,
        pt=56.0 if (ctx.is_rich() and len(takeaways) <= 3) else 44.0,
        col_hex=tcol, style_variant="kpi", valign=MSO_ANCHOR.TOP, ls=0.98,
        anim_role=f"item_{i}",
    )
    ctx.add_art_heading(
        sb.x + num_col_w + 14, ry + 10, left_w - num_col_w - 22, min(62.0, row_step * 0.44), t_head,
        pt=24.0 if (ctx.is_rich() and len(takeaways) <= 3) else 20.0,
        col_hex=ink_hx, accent_hex=tcol, style_variant="accent",
        valign=MSO_ANCHOR.TOP, ls=1.22, min_pt=14.5, anim_role=f"item_{i}",
    )
    if t_body:
      ctx.add_tb(
          sb.x + num_col_w + 14, ry + min(68.0, row_step * 0.42), left_w - num_col_w - 22, max(54.0, row_step * 0.48), t_body,
          pt=16.5 if (ctx.is_rich() and len(takeaways) <= 3) else 14.5, col=muted_hx, role="body",
          valign=MSO_ANCHOR.TOP, ls=1.48, min_pt=11.5, anim_role=f"item_{i}",
      )
    if i < len(takeaways) - 1:
      ctx.add_line(sb.x, ry + row_step - 4, left_w, 0.85, color=tcol, alpha=45, anim_role=f"item_{i}")

  # Right 34%: ZERO monolith rectangle box in rich mode! Open vibrant CTA over soft organic circle wash!
  cta_w = sb.w * 0.345
  cta_x = sb.right - cta_w
  cta_y = sb.y + 132.0
  cta_h = sb.bottom - cta_y - 12.0
  cta_bg, cta_ink, cta_muted = _cta_panel_colors(ctx)

  if ctx.is_rich():
    ctx.add_organic_wash(cta_x - 36, cta_y + 10, cta_w + 90, cta_h + 40, pals[0], alpha=16, anim_role="callout")
    ctx.add_organic_wash(cta_x + 40, cta_y + cta_h * 0.45, cta_w * 0.90, cta_w * 0.90, pals[2], alpha=15, anim_role="callout")
    ctx.add_highlight_strip(cta_x + 12, cta_y + 14, 12.0, cta_h - 32, color=pals[0], alpha=72, rot=0.0, anim_role="callout")
    use_ink = ink_hx
    use_muted = muted_hx
    use_kicker = pals[0]
    pad = 44.0
  else:
    ctx.add_rect(cta_x, cta_y, cta_w, cta_h, fill=cta_bg, anim_role="callout")
    pad = 54.0
    ctx.add_rect(cta_x + pad, cta_y + pad, 62, 4.0, fill=cta_ink, anim_role="callout")
    use_ink = cta_ink
    use_muted = cta_muted
    use_kicker = cta_muted

  cta_kicker = str(ct.get("cta_kicker") or "NEXT STEP · 下一步行动").strip()
  cta_title = str(ct.get("cta_title") or "立即启动").strip()
  cta_body = str(ct.get("cta_body") or "").strip()
  cta_meta = str(ct.get("cta_meta") or ct.get("contact") or "").strip()

  ctx.add_stamp_tag(
      cta_x + pad, cta_y + pad + 14, cta_w - pad - 12, 48, cta_kicker.upper(),
      color=use_kicker, rot=-1.8, pt=12.5 if ctx.is_rich() else 10.5, anim_role="callout",
  )
  ctx.add_art_heading(
      cta_x + pad, cta_y + pad + 72, cta_w - pad - 12, 174, cta_title,
      pt=44.0 if ctx.is_rich() else 31.0, col_hex=use_ink, accent_hex=pals[0],
      style_variant="hero", ls=1.18, min_pt=22.0, anim_role="callout",
  )
  if cta_body:
    ctx.add_tb(
        cta_x + pad, cta_y + pad + 258, cta_w - pad - 12, max(160.0, cta_h - 400.0), cta_body,
        pt=17.5 if ctx.is_rich() else 15.0, col=use_muted, role="body",
        ls=1.56, min_pt=12.5, anim_role="callout",
    )
  if cta_meta:
    ctx.add_line(cta_x + pad, cta_y + cta_h - 92, cta_w - pad - 12, 0.9, color=use_kicker, alpha=45, anim_role="callout")
    ctx.add_tb(
        cta_x + pad, cta_y + cta_h - 78, cta_w - pad - 12, 48, cta_meta,
        pt=13.0 if ctx.is_rich() else 11.5, col=use_muted, role="mono", bold=True,
        valign=MSO_ANCHOR.MIDDLE, ls=1.25, anim_role="callout",
    )


def _try_render_ending_gif(ctx: SlideContext) -> str:
  """Render GIF finale ONLY when 41-gif-luminous-finale or 59-rolling-credits-gif is explicitly active."""
  effs = ctx.active_effects
  want_credits = "59-rolling-credits-gif" in effs
  want_luminous = "41-gif-luminous-finale" in effs
  if not (want_credits or want_luminous):
    return ""
  va = _try_visual_assets()
  if va is None:
    return ""
  ct = ctx.content
  # Build a v1-compatible template view using ThemeColors so dark/hero tones match seamlessly
  tpl_proxy = dict(ctx.template)
  if want_credits:
    fn = getattr(va, "render_rolling_credits_gif", None)
    if callable(fn):
      try:
        out_p = ctx.asset_dir / f"credits_{ctx.slide_num:02d}.gif"
        return str(fn(ct, out_p, tpl_proxy, group_members=ctx.group_members) or "")
      except Exception:
        return ""
  if want_luminous:
    fn = getattr(va, "render_gif_ending", None)
    if callable(fn):
      try:
        out_p = ctx.asset_dir / f"ending_{ctx.slide_num:02d}.gif"
        return str(fn(ct, out_p, tpl_proxy, ct.get("image_path")) or "")
      except Exception:
        return ""
  return ""


def render_gif_ending(ctx: SlideContext) -> None:
  """Borderless full-bleed real photo backdrop + 100% editable DrawingML WordArt closing (ZERO boxes)."""
  ct = ctx.content
  img_path = ct.get("image_path") or ct.get("bg_image_path")
  has_photo = ctx.add_photo_backdrop(img_path, scrim_style="cinema_center", name="!!backdrop_photo") if img_path else False
  if not has_photo:
    render_chrome(ctx, bg_img=None, draw_bg=True, force_style="full_bleed_cinema", show_page_num=False)

  ink_hx, muted_hx, line_hx, acc_hx = _chrome_palette(ctx)
  if has_photo:
    wa_top = "#FFFFFF"
    wa_bot = _blend_hex("#FFFFFF", ctx.c.acc_hx, 0.16)
    wa_out = "#FFFFFF"
    ink_hx = "#FAF8F4"
    muted_hx = "#E6E2D8"
    line_hx = "#D8D4CC"
    acc_hx = _blend_hex(ctx.c.acc_hx, "#FFFFFF", 0.34)
  else:
    wa_top = ink_hx
    wa_bot = _blend_hex(ink_hx, acc_hx, 0.24)
    wa_out = ink_hx if (ctx.c.is_dark or ctx.c.is_hero) else acc_hx

  eyebrow = str(ct.get("eyebrow") or "FINALE · 致谢").strip()
  hero_title = str(ct.get("hero_title") or "感谢聆听").strip()
  subtitle = str(ct.get("subtitle") or "").strip()
  footer_line = str(ct.get("footer_line") or "").strip()

  ctx.add_tb(
      240, 260, 1440, 44, eyebrow.upper(),
      pt=12.0, col=acc_hx, role="eyebrow", bold=True,
      align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
      anim_role="header", text_shadow=has_photo,
  )
  ctx.add_wordart_tb(
      140, 318, 1640, 214, hero_title,
      pt=82.0, top_hex=wa_top, bot_hex=wa_bot, outline_hex=wa_out,
      outline_pt=0.7 if has_photo else 0.35,
      align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.12,
      min_pt=42.0, name="wordart_closing_title", anim_role="header",
  )
  ctx.add_rect(912, 552, 96, 4.0, fill=acc_hx, name="!!morph_accent_bar", anim_role="morph_anchor")

  if subtitle:
    ctx.add_tb(
        220, 592, 1480, 96, subtitle,
        pt=24.0, col=ink_hx if has_photo else muted_hx, role="serif",
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.42, min_pt=15.0,
        anim_role="item_0", text_shadow=has_photo,
    )

  # Optional ultra-clean team / credits line (strictly borderless, zero boxes!)
  credits_lines = [str(x).strip() for x in (ct.get("credits_lines") or []) if str(x).strip()]
  if not credits_lines and ctx.group_members:
    for m in ctx.group_members[:6]:
      if isinstance(m, dict):
        nm = str(m.get("name") or "").strip()
        rl = str(m.get("role") or "").strip()
        if nm:
          credits_lines.append(f"{nm} · {rl}" if rl else nm)
      elif str(m).strip():
        credits_lines.append(str(m).strip())
  if credits_lines:
    ctx.add_tb(
        200, 744, 1520, 76, "    ·    ".join(credits_lines[:6]),
        pt=13.0, col=muted_hx, role="body",
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.48,
        anim_role="item_1", text_shadow=has_photo,
    )

  if footer_line:
    ctx.add_line(240, 916, 1440, 0.85, color=line_hx, alpha=70, anim_role="callout")
    ctx.add_tb(
        240, 932, 1440, 48, footer_line,
        pt=12.0, col=muted_hx, role="mono",
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, ls=1.2,
        anim_role="callout", text_shadow=has_photo,
    )


def _draw_ref_row(
    ctx: SlideContext,
    x: float,
    y: float,
    w: float,
    h: float,
    num: str,
    citation: str,
    *,
    font_pt: float,
    ink_hx: str,
    muted_hx: str,
    line_hx: str,
    acc_hx: str,
    draw_line: bool,
    anim_role: str,
) -> None:
  idx_w = 78.0 if len(num) <= 6 else 92.0
  ctx.add_tb(
      x, y + 6, idx_w, h - 14, num,
      pt=max(9.8, font_pt - 0.5), col=acc_hx, role="mono", bold=True,
      valign=MSO_ANCHOR.MIDDLE, ls=1.2, min_pt=9.5, anim_role=anim_role,
  )
  ctx.add_tb(
      x + idx_w, y + 4, w - idx_w, h - 10, citation,
      pt=font_pt, col=ink_hx if not num.startswith("[图") else muted_hx, role="body",
      valign=MSO_ANCHOR.MIDDLE, ls=1.34, min_pt=9.5, anim_role=anim_role,
  )
  if draw_line:
    ctx.add_line(x, y + h - 2, w, 0.65, color=line_hx, alpha=78, anim_role=anim_role)


def render_references_grid(ctx: SlideContext) -> None:
  """Academic bibliography & image credits (auto-switches to clean 2-column layout when items > 7, up to 14)."""
  ct = ctx.content
  img_path = ct.get("image_path") or ct.get("bg_image_path")
  has_photo = ctx.add_photo_backdrop(img_path, scrim_style="paper_veil", name="!!backdrop_photo") if img_path else False
  sb = render_chrome(
      ctx,
      draw_bg=not has_photo,
      force_style=("full_bleed_cinema" if has_photo else None),
  )
  ink_hx, muted_hx, line_hx, acc_hx = _chrome_palette(ctx)

  eyebrow = str(ct.get("eyebrow") or "REFERENCES · 学术溯源").strip()
  title = str(ct.get("title") or "参考文献与官方数据公报").strip()

  ctx.add_stamp_tag(
      sb.x, sb.y + 2, sb.w, 48, eyebrow.upper(),
      color=acc_hx, rot=-1.0, pt=11.5, anim_role="header",
  )
  ctx.add_art_heading(
      sb.x, sb.y + 54, sb.w, 78, title,
      pt=38.0 if ctx.is_rich() else 31.0, col_hex=ink_hx, accent_hex=acc_hx,
      style_variant="section", ls=1.14, min_pt=22.0, anim_role="header",
  )
  ctx.add_highlight_strip(sb.x, sb.y + 136, sb.w, 5.0 if ctx.is_rich() else 2.0, color=acc_hx, alpha=78, rot=0.0, anim_role="header")

  items: list[dict[str, str]] = []
  for idx_r, raw_it in enumerate(ct.get("items") or []):
    if isinstance(raw_it, dict):
      num = " ".join(str(raw_it.get("num") or f"[{idx_r + 1}]").split())
      cit = " ".join(str(raw_it.get("citation") or "").split())
    else:
      num = f"[{idx_r + 1}]"
      cit = " ".join(str(raw_it or "").split())
    if cit:
      items.append({"num": num, "citation": cit})

  # Auto-append Image Credits when present
  if ctx.credits:
    clean_cr = [" ".join(str(cr).split()) for cr in ctx.credits if str(cr).strip()]
    if clean_cr:
      items.append({
          "num": "[图源]",
          "citation": clamp_text("Image Credits: " + "; ".join(clean_cr), 180),
      })

  items = items[:14]
  if not items:
    ctx.add_tb(
        sb.x, sb.y + 150, sb.w, 80, "暂无参考文献条目。",
        pt=14.0, col=muted_hx, role="body", anim_role="item_0",
    )
    return

  body_y = sb.y + 156.0
  body_h = sb.bottom - body_y - 10.0

  if len(items) <= 7:
    # Single refined open editorial column
    row_h = min(100.0, body_h / float(len(items)))
    font_pt = 13.0 if len(items) <= 5 else 12.2
    for i, it in enumerate(items):
      _draw_ref_row(
          ctx, sb.x, body_y + i * row_h, sb.w, row_h,
          it["num"], it["citation"],
          font_pt=font_pt, ink_hx=ink_hx, muted_hx=muted_hx,
          line_hx=line_hx, acc_hx=acc_hx,
          draw_line=(i < len(items) - 1),
          anim_role=f"item_{min(i, 4)}",
      )
  else:
    # Balanced two-column layout (handles 8 to 14 entries with zero overflow!)
    gutter = 68.0
    col_w = (sb.w - gutter) / 2.0
    split_idx = (len(items) + 1) // 2
    left_items = items[:split_idx]
    right_items = items[split_idx:]
    rows_per_col = max(len(left_items), len(right_items))
    row_h = min(104.0, body_h / float(rows_per_col))
    font_pt = 11.4 if rows_per_col <= 6 else 10.6

    # Whisper-fine center vertical rule
    ctx.add_line(sb.x + col_w + gutter / 2.0, body_y + 10, 0.7, body_h - 20, color=line_hx, alpha=62, anim_role="chrome")

    for i, it in enumerate(left_items):
      _draw_ref_row(
          ctx, sb.x, body_y + i * row_h, col_w, row_h,
          it["num"], it["citation"],
          font_pt=font_pt, ink_hx=ink_hx, muted_hx=muted_hx,
          line_hx=line_hx, acc_hx=acc_hx,
          draw_line=(i < len(left_items) - 1),
          anim_role=f"item_{min(i, 3)}",
      )
    for i, it in enumerate(right_items):
      _draw_ref_row(
          ctx, sb.x + col_w + gutter, body_y + i * row_h, col_w, row_h,
          it["num"], it["citation"],
          font_pt=font_pt, ink_hx=ink_hx, muted_hx=muted_hx,
          line_hx=line_hx, acc_hx=acc_hx,
          draw_line=(i < len(right_items) - 1),
          anim_role=f"item_{min(i + 1, 4)}",
      )
