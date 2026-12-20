# -*- coding: utf-8 -*-
"""Unified 28-archetype registry, slot limits, aliases & metadata for PPT — No AI v2.0.

Single Source of Truth consumed by render_engine.py, ppt_no_ai_cli.py, and validation checks.
Exports:
  - ARCHETYPE_REGISTRY: dict[str, Callable[[SlideContext], None]] (all 28 layouts)
  - SLOT_LIMITS: dict[str, dict[str, int]] (top-level string slot weight limits; CJK=2, ASCII=1)
  - LIST_SLOT_LIMITS: dict[str, dict[str, int]] (list item field weight limits)
  - STRICT_SHORT_SLOTS: set[str]
  - ARCHETYPE_ALIASES: dict[str, str]
  - ARCHETYPE_META: dict[str, dict[str, Any]]
  - resolve_archetype(name: str) -> str
  - get_renderer(name: str) -> Callable[[SlideContext], None] | None
"""

from __future__ import annotations

from typing import Any, Callable

from slide_primitives import SlideContext

from .closings import (
    render_gif_ending,
    render_references_grid,
    render_summary_takeaways,
)
from .data_visuals import (
    render_bar_ranking_chart,
    render_data_table_clean,
    render_donut_breakdown,
    render_fan_chart_relay,
    render_fan_overview,
    render_kpi_dashboard,
)
from .frameworks import (
    render_cycle_flywheel,
    render_layered_architecture,
    render_process_chevron,
    render_quadrant_matrix,
    render_scroll_timeline,
    render_timeline_sequence,
)
from .narratives import (
    render_bento_grid,
    render_big_statement,
    render_editorial_gallery,
    render_polaroid_stack,
    render_split_compare,
    render_spotlight_steps,
    render_three_pillars,
    render_versus_matrix,
)
from .openers import (
    render_cover_bold_poster,
    render_cover_cutout,
    render_cover_editorial_split,
    render_section_hero,
    render_wave_bridge,
)

ArchetypeRenderer = Callable[[SlideContext], None]

# ======================================================================
# 1. ARCHETYPE_REGISTRY — All 28 layouts across 5 functional families
# ======================================================================

ARCHETYPE_REGISTRY: dict[str, ArchetypeRenderer] = {
    # Openers & chapter dividers (5)
    "cover_cutout": render_cover_cutout,
    "cover_editorial_split": render_cover_editorial_split,
    "cover_bold_poster": render_cover_bold_poster,
    "section_hero": render_section_hero,
    "wave_bridge": render_wave_bridge,
    # Narratives, editorial, grids & comparisons (8)
    "three_pillars": render_three_pillars,
    "bento_grid": render_bento_grid,
    "big_statement": render_big_statement,
    "editorial_gallery": render_editorial_gallery,
    "split_compare": render_split_compare,
    "versus_matrix": render_versus_matrix,
    "spotlight_steps": render_spotlight_steps,
    "polaroid_stack": render_polaroid_stack,
    # Data visuals, charts & native tables (6)
    "kpi_dashboard": render_kpi_dashboard,
    "fan_overview": render_fan_overview,
    "fan_chart_relay": render_fan_chart_relay,
    "bar_ranking_chart": render_bar_ranking_chart,
    "donut_breakdown": render_donut_breakdown,
    "data_table_clean": render_data_table_clean,
    # Frameworks, timelines, processes & architectures (6)
    "scroll_timeline": render_scroll_timeline,
    "timeline_sequence": render_timeline_sequence,
    "process_chevron": render_process_chevron,
    "quadrant_matrix": render_quadrant_matrix,
    "layered_architecture": render_layered_architecture,
    "cycle_flywheel": render_cycle_flywheel,
    # Closings & bibliography (3)
    "summary_takeaways": render_summary_takeaways,
    "gif_ending": render_gif_ending,
    "references_grid": render_references_grid,
}


# ======================================================================
# 2. SLOT_LIMITS — Top-level string weight caps (CJK=2, ASCII=1)
#    All 12 legacy v1 entries stay 100% backward-compatible.
# ======================================================================

SLOT_LIMITS: dict[str, dict[str, int]] = {
    # Openers (5)
    "cover_cutout": {"hero_title": 18, "eyebrow": 56, "subtitle": 52, "tagline": 88, "seal_text": 8},
    "cover_editorial_split": {"hero_title": 28, "eyebrow": 52, "subtitle": 68, "meta_line": 76, "issue_tag": 20},
    "cover_bold_poster": {"hero_title": 28, "kicker": 40, "subtitle": 72, "author_line": 72, "year_tag": 14},
    "section_hero": {"section_num": 10, "title": 28, "eyebrow": 48, "subtitle": 80},
    "wave_bridge": {"art_title": 16, "left_eyebrow": 44, "left_heading": 64, "left_body": 152, "right_eyebrow": 40, "right_title": 28, "right_body": 84},
    # Narratives (8)
    "three_pillars": {"art_title": 18, "title": 44, "eyebrow": 56, "subtitle": 68},
    "bento_grid": {"eyebrow": 52, "title": 42},
    "big_statement": {"eyebrow": 48, "statement": 96, "attribution": 76},
    "editorial_gallery": {"eyebrow": 48, "title": 42, "lead": 136, "caption": 48},
    "split_compare": {"art_title": 16, "eyebrow": 56, "heading": 56, "lead": 140, "caption_before": 32, "caption_after": 32},
    "versus_matrix": {"eyebrow": 52, "title": 46, "left_title": 28, "left_badge": 18, "right_title": 28, "right_badge": 18, "center_label": 8},
    "spotlight_steps": {"art_title": 16, "eyebrow": 72},
    "polaroid_stack": {"art_title": 18, "title": 44, "eyebrow": 56, "subtitle": 68},
    # Data visuals (6)
    "kpi_dashboard": {"eyebrow": 52, "title": 46, "insight_title": 28, "insight_body": 148},
    "fan_overview": {"art_title": 32, "eyebrow": 56, "ghost_word": 12, "lead": 164},
    "fan_chart_relay": {"eyebrow": 56, "title": 60, "takeaway": 164},
    "bar_ranking_chart": {"eyebrow": 52, "title": 48},
    "donut_breakdown": {"eyebrow": 52, "title": 48, "center_value": 16, "center_label": 24},
    "data_table_clean": {"eyebrow": 52, "title": 48, "takeaway": 140},
    # Frameworks (6)
    "scroll_timeline": {"art_title": 16, "title": 44, "eyebrow": 56, "subtitle": 68},
    "timeline_sequence": {"art_title": 18, "eyebrow": 52, "pill_title": 60},
    "process_chevron": {"eyebrow": 52, "title": 46, "subtitle": 72},
    "quadrant_matrix": {"eyebrow": 52, "title": 46, "x_axis_low": 24, "x_axis_high": 24, "y_axis_low": 24, "y_axis_high": 24, "summary_title": 28, "summary_body": 140},
    "layered_architecture": {"eyebrow": 52, "title": 46},
    "cycle_flywheel": {"eyebrow": 52, "title": 46, "center_title": 20, "center_sub": 28},
    # Closings (3)
    "summary_takeaways": {"eyebrow": 52, "title": 46, "cta_kicker": 28, "cta_title": 34, "cta_body": 120},
    "gif_ending": {"eyebrow": 44, "hero_title": 22, "subtitle": 36, "footer_line": 84},
    "references_grid": {"eyebrow": 48, "title": 76},
}


# ======================================================================
# 3. LIST_SLOT_LIMITS — Per-item weight caps inside list fields
# ======================================================================

LIST_SLOT_LIMITS: dict[str, dict[str, int]] = {
    "preview_points": {"_str": 44},
    "pillars": {"kicker": 32, "title": 56, "body": 210, "footer_tag": 24},
    "cells": {"tag": 24, "metric": 16, "heading": 34, "body": 104},
    "points": {"heading": 34, "body": 92},
    "cards": {"tag": 26, "title": 40, "desc": 120, "body": 140},
    "left_items": {"title": 34, "desc": 86},
    "right_items": {"title": 34, "desc": 86},
    "kpis": {"value": 16, "unit": 10, "delta": 18, "label": 32, "desc": 68},
    "fans": {"label": 28},
    "segments": {"name": 24, "pct_text": 12, "desc": 76},
    "steps": {"num": 8, "title": 24, "body": 92, "output_tag": 24},
    "quadrants": {"name": 24, "tag": 20, "items": 86},
    "layers": {"name": 22, "subtitle": 36, "_mod": 22},
    "nodes": {"title": 22, "desc": 58},
    "leverage_points": {"title": 28, "body": 92},
    "takeaways": {"title": 30, "heading": 36, "body": 92},
    "items": {"period": 36, "heading": 52, "body": 186, "label": 28, "num": 14, "citation": 204},
    "stages": {
        "badge": 56,
        "top_label": 32,
        "top_title": 56,
        "top_desc": 100,
        "bottom_label": 32,
        "bottom_title": 56,
        "bottom_desc": 100,
        "chip_label": 22,
        "dial_big": 12,
        "dial_sub": 24,
    },
}


# ======================================================================
# 4. STRICT_SHORT_SLOTS — Never auto-truncated during blueprint healing
# ======================================================================

STRICT_SHORT_SLOTS: set[str] = {
    "hero_title",
    "seal_text",
    "art_title",
    "heading",
    "right_title",
    "title",
    "pill_title",
    "section_num",
    "year_tag",
    "issue_tag",
    "ghost_word",
    "center_value",
    "center_label",
    "center_title",
    "left_title",
    "left_badge",
    "right_badge",
    "summary_title",
    "insight_title",
    "cta_title",
}


# ======================================================================
# 5. ARCHETYPE_ALIASES — Comprehensive v1 + v2 synonym map (zero dead links)
# ======================================================================

ARCHETYPE_ALIASES: dict[str, str] = {
    # Openers
    "cover": "cover_cutout",
    "title": "cover_cutout",
    "title_slide": "cover_cutout",
    "hero": "cover_cutout",
    "cover_split": "cover_editorial_split",
    "editorial_cover": "cover_editorial_split",
    "split_cover": "cover_editorial_split",
    "poster": "cover_bold_poster",
    "bold_cover": "cover_bold_poster",
    "poster_cover": "cover_bold_poster",
    "section": "section_hero",
    "section_divider": "section_hero",
    "chapter": "section_hero",
    "chapter_divider": "section_hero",
    "part": "section_hero",
    "bridge": "wave_bridge",
    "transition": "wave_bridge",
    "divider": "wave_bridge",
    # Narratives
    "pillars": "three_pillars",
    "three_columns": "three_pillars",
    "bullets": "three_pillars",
    "content": "three_pillars",
    "list": "three_pillars",
    "columns": "three_pillars",
    "bento": "bento_grid",
    "bento_box": "bento_grid",
    "grid": "bento_grid",
    "quote": "big_statement",
    "statement": "big_statement",
    "manifesto": "big_statement",
    "pull_quote": "big_statement",
    "big_quote": "big_statement",
    "editorial": "editorial_gallery",
    "photo_story": "editorial_gallery",
    "split_photo": "editorial_gallery",
    "compare": "split_compare",
    "comparison": "split_compare",
    "split": "split_compare",
    "two_column": "split_compare",
    "vs": "versus_matrix",
    "versus": "versus_matrix",
    "before_after": "versus_matrix",
    "pros_cons": "versus_matrix",
    "pk": "versus_matrix",
    "spotlight": "spotlight_steps",
    "focus": "spotlight_steps",
    "polaroid": "polaroid_stack",
    "photos": "polaroid_stack",
    "showcase": "polaroid_stack",
    "cards": "polaroid_stack",
    # Data visuals
    "kpi": "kpi_dashboard",
    "kpis": "kpi_dashboard",
    "metrics": "kpi_dashboard",
    "stats": "kpi_dashboard",
    "big_numbers": "kpi_dashboard",
    "dashboard": "kpi_dashboard",
    "fan": "fan_overview",
    "gallery": "fan_overview",
    "chart": "fan_chart_relay",
    "data": "fan_chart_relay",
    "trend": "fan_chart_relay",
    "line_chart": "fan_chart_relay",
    "bar": "bar_ranking_chart",
    "bars": "bar_ranking_chart",
    "ranking": "bar_ranking_chart",
    "bar_chart": "bar_ranking_chart",
    "donut": "donut_breakdown",
    "pie": "donut_breakdown",
    "ring": "donut_breakdown",
    "breakdown": "donut_breakdown",
    "share": "donut_breakdown",
    "table": "data_table_clean",
    "data_table": "data_table_clean",
    "three_line_table": "data_table_clean",
    # Frameworks
    "timeline": "scroll_timeline",
    "history": "scroll_timeline",
    "roadmap": "scroll_timeline",
    "sequence": "timeline_sequence",
    "steps": "timeline_sequence",
    "interactive_timeline": "timeline_sequence",
    "process": "process_chevron",
    "flow": "process_chevron",
    "pipeline": "process_chevron",
    "chevron": "process_chevron",
    "methodology": "process_chevron",
    "matrix": "quadrant_matrix",
    "quadrant": "quadrant_matrix",
    "2x2": "quadrant_matrix",
    "swot": "quadrant_matrix",
    "architecture": "layered_architecture",
    "arch": "layered_architecture",
    "layers": "layered_architecture",
    "stack": "layered_architecture",
    "layered": "layered_architecture",
    "flywheel": "cycle_flywheel",
    "cycle": "cycle_flywheel",
    "loop": "cycle_flywheel",
    "circular": "cycle_flywheel",
    # Closings
    "summary": "summary_takeaways",
    "conclusion": "summary_takeaways",
    "cta": "summary_takeaways",
    "action_plan": "summary_takeaways",
    "ending": "gif_ending",
    "thanks": "gif_ending",
    "outro": "gif_ending",
    "finale": "gif_ending",
    "closing": "gif_ending",
    "references": "references_grid",
    "bibliography": "references_grid",
    "sources": "references_grid",
    "refs": "references_grid",
}


# ======================================================================
# 6. ARCHETYPE_META — Catalog metadata for planning, CLI & transitions
# ======================================================================

ARCHETYPE_META: dict[str, dict[str, Any]] = {
    # Openers (5)
    "cover_cutout": {
        "category": "opener",
        "name_zh": "居中艺术封面",
        "theme_hint": "hero_or_light",
        "morph_anchors": ["!!morph_hero_panel", "!!morph_title"],
        "preferred_transitions": ["flythrough_in", "curtains", "drape_l"],
    },
    "cover_editorial_split": {
        "category": "opener",
        "name_zh": "非对称杂志分栏封面",
        "theme_hint": "light",
        "morph_anchors": ["!!morph_media_primary", "!!morph_accent_bar"],
        "preferred_transitions": ["drape_l", "pan_l", "reveal_l"],
    },
    "cover_bold_poster": {
        "category": "opener",
        "name_zh": "先锋海报巨字封面",
        "theme_hint": "hero",
        "morph_anchors": ["!!morph_hero_panel"],
        "preferred_transitions": ["uncover_u", "morph_diagonal_guillotine", "doors_vert"],
    },
    "section_hero": {
        "category": "opener",
        "name_zh": "高定章节分隔页",
        "theme_hint": "hero",
        "morph_anchors": ["!!morph_sec_num", "!!morph_hero_panel"],
        "preferred_transitions": ["doors_vert", "morph_giant_num_dock", "morph_hero_panel_sweep", "pageCurlDouble"],
    },
    "wave_bridge": {
        "category": "opener",
        "name_zh": "双面承转枢纽页",
        "theme_hint": "contrast_flip",
        "morph_anchors": ["!!wave_bridge", "!!morph_hero_panel"],
        "preferred_transitions": ["morph_hero_panel_sweep", "morph_liquid_wave_sweep", "switch_l"],
    },
    # Narratives (8)
    "three_pillars": {
        "category": "narrative",
        "name_zh": "三栏开放核心观点页",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["pan_l", "morph_object", "pageCurlSingle_l"],
    },
    "bento_grid": {
        "category": "narrative",
        "name_zh": "精简3格Bento布局",
        "theme_hint": "light",
        "morph_anchors": ["!!morph_bento_hero"],
        "preferred_transitions": ["morph_bento_explode", "morph_object", "pan_l"],
    },
    "big_statement": {
        "category": "narrative",
        "name_zh": "巨幅核心宣言页",
        "theme_hint": "hero_or_dark",
        "morph_anchors": [],
        "preferred_transitions": ["morph_word", "ripple_center", "reveal_blk_l"],
    },
    "editorial_gallery": {
        "category": "narrative",
        "name_zh": "全出血画册解读页",
        "theme_hint": "light_or_dark",
        "morph_anchors": ["!!morph_media_primary"],
        "preferred_transitions": ["morph_ken_burns_crop", "pageCurlSingle_l", "reveal_l"],
    },
    "split_compare": {
        "category": "narrative",
        "name_zh": "左右叙事+KPI对比页",
        "theme_hint": "light",
        "morph_anchors": ["!!morph_media_primary"],
        "preferred_transitions": ["pan_l", "switch_l", "morph_object"],
    },
    "versus_matrix": {
        "category": "narrative",
        "name_zh": "双栏强对比PK页",
        "theme_hint": "light",
        "morph_anchors": ["!!morph_focus_dot"],
        "preferred_transitions": ["switch_l", "flip_l", "morph_3d_card_flip"],
    },
    "spotlight_steps": {
        "category": "narrative",
        "name_zh": "全屏聚光灯漫游页",
        "theme_hint": "dark",
        "morph_anchors": ["!!spot_veil", "!!spot_ring"],
        "preferred_transitions": ["morph_focus_spotlight", "morph_object"],
    },
    "polaroid_stack": {
        "category": "narrative",
        "name_zh": "画册/拍立得案例矩阵",
        "theme_hint": "light",
        "morph_anchors": ["!!deal_0", "!!deal_1", "!!deal_2", "!!deal_3", "!!deal_4"],
        "preferred_transitions": ["morph_polaroid_deal", "gallery_l", "peelOff_l"],
    },
    # Data visuals (6)
    "kpi_dashboard": {
        "category": "data",
        "name_zh": "无框超大核心指标页",
        "theme_hint": "dark_or_light",
        "morph_anchors": [],
        "preferred_transitions": ["reveal_l", "pan_l", "morph_object"],
    },
    "fan_overview": {
        "category": "data",
        "name_zh": "折扇多卡片启幕页",
        "theme_hint": "dark",
        "morph_anchors": ["!!fan1", "!!fan2", "!!fan3", "!!fan4"],
        "preferred_transitions": ["morph_fan_relay", "morph_object", "flythrough_in"],
    },
    "fan_chart_relay": {
        "category": "data",
        "name_zh": "双曲线图+折扇接力页",
        "theme_hint": "dark",
        "morph_anchors": ["!!fan1", "!!fan2", "!!fan3", "!!fan4"],
        "preferred_transitions": ["morph_fan_relay", "morph_object"],
    },
    "bar_ranking_chart": {
        "category": "data",
        "name_zh": "横向排行对比图页",
        "theme_hint": "light_or_dark",
        "morph_anchors": [],
        "preferred_transitions": ["pan_l", "reveal_l", "push_l"],
    },
    "donut_breakdown": {
        "category": "data",
        "name_zh": "极细圆环构成图页",
        "theme_hint": "light_or_dark",
        "morph_anchors": [],
        "preferred_transitions": ["morph_iris_portal", "reveal_l", "pan_l"],
    },
    "data_table_clean": {
        "category": "data",
        "name_zh": "极简原生三线对比表",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["reveal_l", "fade_smooth", "pan_l"],
    },
    # Frameworks (6)
    "scroll_timeline": {
        "category": "framework",
        "name_zh": "三阶段演进时间轴/卷轴",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["pan_l", "conveyor_l", "pageCurlSingle_l"],
    },
    "timeline_sequence": {
        "category": "framework",
        "name_zh": "多阶段交互联动推演页",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["fade_smooth", "reveal_l"],
    },
    "process_chevron": {
        "category": "framework",
        "name_zh": "4-5步水平流程管道页",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["conveyor_l", "pan_l", "push_l"],
    },
    "quadrant_matrix": {
        "category": "framework",
        "name_zh": "2×2战略象限矩阵页",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["prism_content_l", "pan_l", "reveal_l"],
    },
    "layered_architecture": {
        "category": "framework",
        "name_zh": "3-5层横向架构堆栈页",
        "theme_hint": "dark_or_light",
        "morph_anchors": [],
        "preferred_transitions": ["pan_u", "flythrough_in", "reveal_l"],
    },
    "cycle_flywheel": {
        "category": "framework",
        "name_zh": "极坐标闭环飞轮页",
        "theme_hint": "light_or_dark",
        "morph_anchors": [],
        "preferred_transitions": ["ferris_l", "ripple_center", "morph_object"],
    },
    # Closings (3)
    "summary_takeaways": {
        "category": "closing",
        "name_zh": "核心结论与行动清单页",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["reveal_l", "pan_l", "prestige"],
    },
    "gif_ending": {
        "category": "closing",
        "name_zh": "电影级封底/致谢页",
        "theme_hint": "dark_or_hero",
        "morph_anchors": [],
        "preferred_transitions": ["prestige", "reveal_blk_l", "fade_thru_black"],
    },
    "references_grid": {
        "category": "closing",
        "name_zh": "规范参考文献与图源页",
        "theme_hint": "light",
        "morph_anchors": [],
        "preferred_transitions": ["fade_smooth", "pageCurlSingle_l"],
    },
}


# ======================================================================
# 7. Resolution helpers
# ======================================================================

def resolve_archetype(name: str, default: str = "three_pillars") -> str:
  """Resolve canonical archetype ID from raw or aliased blueprint name."""
  key = str(name or "").strip()
  if key in ARCHETYPE_REGISTRY:
    return key
  low = key.lower()
  if low in ARCHETYPE_REGISTRY:
    return low
  if low in ARCHETYPE_ALIASES:
    return ARCHETYPE_ALIASES[low]
  return default


def get_renderer(name: str) -> ArchetypeRenderer | None:
  """Return renderer callable for canonical or aliased archetype name."""
  key = str(name or "").strip()
  if key in ARCHETYPE_REGISTRY:
    return ARCHETYPE_REGISTRY[key]
  low = key.lower()
  if low in ARCHETYPE_REGISTRY:
    return ARCHETYPE_REGISTRY[low]
  target = ARCHETYPE_ALIASES.get(low)
  if target:
    return ARCHETYPE_REGISTRY.get(target)
  return None


__all__ = [
    "ARCHETYPE_REGISTRY",
    "SLOT_LIMITS",
    "LIST_SLOT_LIMITS",
    "STRICT_SHORT_SLOTS",
    "ARCHETYPE_ALIASES",
    "ARCHETYPE_META",
    "resolve_archetype",
    "get_renderer",
]
