"""型レジストリ（RENDERERS）とデッキ生成の入口（build / main）。"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from deck_spec import build_sources_workbook, resolve_deck, validate_deck  # noqa: E402,F401

from pptx import Presentation  # noqa: E402,F401

from .core import H, NO_FOOTER, Theme, W, apply_composition, apply_status_overlay, footer, set_bg  # noqa: E402,F401
from .core import Inches  # noqa: E402,F401
from .renderers_basic import render_agenda, render_appendix_divider, render_at_a_glance, render_back_cover, render_company_profile, render_contents_facts, render_cover, render_exec_summary, render_findings_columns, render_issue_evidence, render_issue_map, render_message_bullets, render_message_page, render_methodology, render_next_actions, render_panel_layout, render_profile_card, render_pyramid, render_question_page, render_section, render_section_agenda, render_three_cards
from .renderers_charts import render_allocation_donuts, render_argument_table, render_bar_chart, render_big_numbers, render_bubble_chart, render_calculation_bridge, render_chart_insight, render_cost_curve, render_donut_ratio, render_dumbbell, render_estimate_model, render_expanding_circles, render_experience_curve, render_football_field, render_heatmap, render_horizontal_bar, render_kpi, render_kpi_dashboard, render_line_chart, render_marimekko, render_numbers_grid, render_panel_chart, render_pareto, render_pie_chart, render_scatter, render_slope_chart, render_stacked_area, render_stacked_bar, render_survey_bars, render_survey_voices, render_table, render_tornado, render_waterfall
from .renderers_compare import render_as_is_to_be, render_axis_table, render_bar_table, render_comparison, render_do_dont_flow, render_evaluation_table, render_hypothesis_validation, render_landscape, render_mirrored_comparison, render_pricing_plans
from .renderers_diagrams import render_architecture_boundary, render_architecture_bridge, render_architecture_mesh, render_bcg_matrix, render_causal_loop, render_decomposition_tree, render_four_panel_grid, render_freeform, render_funnel, render_hub_spoke, render_issue_tree, render_kpi_tree, render_layers, render_logic_model, render_map_japan, render_matrix, render_matrix_plot, render_metaphor, render_nested_boxes, render_nine_box, render_org_chart, render_phase_detail, render_ranking, render_ring_framework, render_screenshot_guide, render_seven_s, render_three_c, render_value_chain, render_venn
from .renderers_domain import render_business_model, render_case_study, render_cash_allocation, render_decision, render_initiative_one_pager, render_materiality, render_mid_term_plan, render_photo_grid, render_pillars, render_qa, render_quote_page, render_segment_rows, render_team_grid, render_value_creation
from .renderers_flow import render_arrow_timeline, render_claim_panel, render_concentric_roadmap, render_customer_journey, render_cycle, render_decision_flow, render_effect_arrow, render_gantt, render_growth_arrow, render_growth_curve_roadmap, render_issue_action, render_phase_map, render_premise_conclusion, render_process, render_roadmap_matrix, render_sequence_diagram, render_stair_steps, render_swimlane, render_timeline, render_timetable, render_vertical_timeline, render_workflow_flow


RENDERERS = {
    "cover": render_cover,
    "agenda": render_agenda,
    "section": render_section,
    "message_bullets": render_message_bullets,
    "comparison": render_comparison,
    "three_cards": render_three_cards,
    "kpi": render_kpi,
    "process": render_process,
    "timeline": render_timeline,
    "table": render_table,
    "bar_chart": render_bar_chart,
    "layers": render_layers,
    "matrix": render_matrix,
    "next_actions": render_next_actions,
    "exec_summary": render_exec_summary,
    "pyramid": render_pyramid,
    "issue_tree": render_issue_tree,
    "kpi_tree": render_kpi_tree,
    "decomposition_tree": render_decomposition_tree,
    "workflow_flow": render_workflow_flow,
    "swimlane": render_swimlane,
    "logic_model": render_logic_model,
    "causal_loop": render_causal_loop,
    "venn": render_venn,
    "funnel": render_funnel,
    "three_c": render_three_c,
    "seven_s": render_seven_s,
    "value_chain": render_value_chain,
    "profile_card": render_profile_card,
    "customer_journey": render_customer_journey,
    "as_is_to_be": render_as_is_to_be,
    "survey_voices": render_survey_voices,
    "argument_table": render_argument_table,
    "hypothesis_validation": render_hypothesis_validation,
    "evaluation_table": render_evaluation_table,
    "heatmap": render_heatmap,
    "matrix_plot": render_matrix_plot,
    "bubble_chart": render_bubble_chart,
    "bcg_matrix": render_bcg_matrix,
    "nine_box": render_nine_box,
    "marimekko": render_marimekko,
    "line_chart": render_line_chart,
    "slope_chart": render_slope_chart,
    "stacked_bar": render_stacked_bar,
    "pie_chart": render_pie_chart,
    "scatter": render_scatter,
    "waterfall": render_waterfall,
    "pareto": render_pareto,
    "football_field": render_football_field,
    "tornado": render_tornado,
    "cost_curve": render_cost_curve,
    "roadmap_matrix": render_roadmap_matrix,
    "gantt": render_gantt,
    "arrow_timeline": render_arrow_timeline,
    "vertical_timeline": render_vertical_timeline,
    "phase_map": render_phase_map,
    "stair_steps": render_stair_steps,
    "cycle": render_cycle,
    "issue_map": render_issue_map,
    "section_agenda": render_section_agenda,
    "back_cover": render_back_cover,
    "chart_insight": render_chart_insight,
    "big_numbers": render_big_numbers,
    "axis_table": render_axis_table,
    "premise_conclusion": render_premise_conclusion,
    "issue_action": render_issue_action,
    "claim_panel": render_claim_panel,
    "pillars": render_pillars,
    "decision": render_decision,
    "appendix_divider": render_appendix_divider,
    "ring_framework": render_ring_framework,
    "hub_spoke": render_hub_spoke,
    "four_panel_grid": render_four_panel_grid,
    "mirrored_comparison": render_mirrored_comparison,
    "pricing_plans": render_pricing_plans,
    "message_page": render_message_page,
    "photo_grid": render_photo_grid,
    "donut_ratio": render_donut_ratio,
    "kpi_dashboard": render_kpi_dashboard,
    "segment_rows": render_segment_rows,
    "numbers_grid": render_numbers_grid,
    "contents_facts": render_contents_facts,
    "quote_page": render_quote_page,
    "methodology": render_methodology,
    "findings_columns": render_findings_columns,
    "panel_chart": render_panel_chart,
    "at_a_glance": render_at_a_glance,
    "dumbbell": render_dumbbell,
    "effect_arrow": render_effect_arrow,
    "expanding_circles": render_expanding_circles,
    "team_grid": render_team_grid,
    "screenshot_guide": render_screenshot_guide,
    "phase_detail": render_phase_detail,
    "metaphor": render_metaphor,
    "experience_curve": render_experience_curve,
    "concentric_roadmap": render_concentric_roadmap,
    "growth_curve_roadmap": render_growth_curve_roadmap,
    "growth_arrow": render_growth_arrow,
    "decision_flow": render_decision_flow,
    "do_dont_flow": render_do_dont_flow,
    "issue_evidence": render_issue_evidence,
    "question_page": render_question_page,
    "allocation_donuts": render_allocation_donuts,
    "freeform": render_freeform,
    "bar_table": render_bar_table,
    "calculation_bridge": render_calculation_bridge,
    "estimate_model": render_estimate_model,
    "initiative_one_pager": render_initiative_one_pager,
    "org_chart": render_org_chart,
    "landscape": render_landscape,
    "map_japan": render_map_japan,
    "stacked_area": render_stacked_area,
    "survey_bars": render_survey_bars,
    "panel_layout": render_panel_layout,
    "company_profile": render_company_profile,
    "case_study": render_case_study,
    "business_model": render_business_model,
    "qa": render_qa,
    "ranking": render_ranking,
    "horizontal_bar": render_horizontal_bar,
    "mid_term_plan": render_mid_term_plan,
    "cash_allocation": render_cash_allocation,
    "value_creation": render_value_creation,
    "materiality": render_materiality,
    "sequence_diagram": render_sequence_diagram,
    "architecture_mesh": render_architecture_mesh,
    "architecture_bridge": render_architecture_bridge,
    "architecture_boundary": render_architecture_boundary,
    "nested_boxes": render_nested_boxes,
    "timetable": render_timetable,
}


def build(deck, out_path):
    resolved = resolve_deck(deck)
    theme = Theme(resolved.get("theme"))
    prs = Presentation()
    prs.slide_width = Inches(W)
    prs.slide_height = Inches(H)
    blank = prs.slide_layouts[6]
    for page, data in enumerate(resolved["slides"], start=1):
        tid = data["template"]
        if tid not in RENDERERS:
            raise SystemExit(f"未知のテンプレート: {tid}（catalog.json を確認）")
        slide = prs.slides.add_slide(blank)
        set_bg(slide, theme.c["white"])
        RENDERERS[tid](slide, theme, data, resolved, page)
        apply_composition(slide, theme, data)
        apply_status_overlay(slide, theme, data)
        if tid not in NO_FOOTER:
            footer(slide, theme, resolved, page, data)
        if data.get("notes"):
            slide.notes_slide.notes_text_frame.text = data["notes"]
    prs.save(out_path)

def main():
    parser = argparse.ArgumentParser(description="デッキJSONからPPTXを生成する")
    parser.add_argument("deck")
    parser.add_argument("out")
    parser.add_argument("--sources-out", help="出典ワークブック（xlsx）の出力先")
    parser.add_argument("--strict", action="store_true",
                        help="コンサル任意機能の検査エラーがあれば生成しない")
    args = parser.parse_args()
    with open(args.deck, encoding="utf-8") as f:
        deck = json.load(f)
    errors, warnings = validate_deck(deck)
    for warning in warnings:
        print(f"WARN: {warning}")
    if errors:
        for error in errors:
            print(f"ERROR: {error}")
        if args.strict or deck.get("mode") in ("consulting", "deep"):
            raise SystemExit(1)
    build(deck, args.out)
    print(f"生成完了: {args.out}（{len(deck['slides'])}枚）")
    if args.sources_out:
        build_sources_workbook(deck, args.sources_out)
        print(f"出典Excel生成完了: {args.sources_out}")
