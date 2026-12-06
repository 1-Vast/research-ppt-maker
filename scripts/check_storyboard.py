#!/usr/bin/env python3
"""Advisory quality checks for a multi-paper journal-club storyboard.

Input schema (a compact subset of the internal storyboard):
{"papers": [{"name": "...", "paper_type": "original-method",
 "role": "primary", "available_original_overview": true,
 "budget": 7, "slides": [
   {"purpose": "cover", "visual": "paper-first-page"},
   {"purpose": "context"},
   {"purpose": "method-overview", "visual": "original-paper-figure",
    "source": "Fig. 1d"},
   {"purpose": "mechanism", "visual": "explainer"},
   {"purpose": "evidence", "experiment_id": "masking"},
 ]}]}

Optional mode="deep-reading" disables default topic/count advice, not the declared
budget or original-overview checks. density_reason (top-level or per paper)
records an exception to default density advice; overview_reason explains a
necessary redraw-first fallback without removing overview/source checks.
Legacy advice remains optional. An invalid scientific spec fails independently of --strict.
Top-level scope="paper-only" (default) disallows project_slides. Project scopes
expect a recorded user request and a source for each project slide.
Cross-paper comparison/synthesis is opt-in: record explicit user authorization
with cross_paper_comparison_authorized=true and list cross_paper_slides only if requested.
Usage: python scripts/check_storyboard.py work/storyboard.json [--strict]
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path

from paper_scope import is_cross_paper_slide
from scientific_spec import audit_spec

METHOD_TYPES = {"original-method", "method", "model"}
REVIEW_TYPES = {"review", "perspective", "conceptual"}
OVERVIEW_VISUAL = {"original-paper-figure", "original-figure", "paper-overview"}
EVIDENCE_PURPOSE = {"evidence", "experiment"}
OVERVIEW_PURPOSE = {"method-overview", "overview", "model-overview"}


def has_reason(value):
    return isinstance(value, str) and bool(value.strip())


def audit(data: dict) -> list[dict]:
    warnings: list[dict] = []
    if not isinstance(data, dict):
        return [{"code": "invalid_storyboard", "detail": "Expected a JSON object."}]
    scope = data.get("scope", "paper-only")
    valid_scope = scope in ("paper-only", "paper-plus-project", "project-only")
    if not valid_scope:
        warnings.append({"code": "invalid_scope", "detail": "Use paper-only, paper-plus-project or project-only."})
    papers = data.get("papers", [])
    if not isinstance(papers, list) or (not papers and scope != "project-only"):
        warnings.append({"code": "missing_papers", "detail": "Expected a nonempty papers list unless scope is project-only."})
        papers = []
    deck_slides = data.get('slides', [])
    by_id = {slide['id']: slide for slide in deck_slides if isinstance(slide, dict)
             and isinstance(slide.get('id'), str)} if isinstance(deck_slides, list) else {}

    def resolve(owner, default, label):
        if 'slide_ids' not in owner:
            return owner.get('slides', default)
        keys = owner['slide_ids']
        if (not isinstance(keys, list) or any(not isinstance(key, str) or key not in by_id for key in keys)
                or len(set(keys)) != len(keys)):
            warnings.append({'code': 'invalid_slide_references', 'detail': f'{label}: invalid or repeated slide_ids'})
            return []
        return [by_id[key] for key in keys]

    project_slides = (resolve({'slide_ids': data['project_slide_ids']}, [], 'project')
                      if 'project_slide_ids' in data else
                      data.get('project_slides', deck_slides if scope == 'project-only' else []))
    if not isinstance(project_slides, list):
        warnings.append({"code": "invalid_project_slides", "detail": "project_slides must be a list."})
        project_slides = []
    if project_slides and (scope == "paper-only" or not valid_scope):
        warnings.append({"code": "unrequested_project_slides",
                         "detail": "Default paper-only scope forbids project experiment pages; explicit user authorization is required."})
    if scope in ("paper-plus-project", "project-only"):
        if not project_slides:
            warnings.append({"code": "missing_project_slides", "detail": "Project scope requires sourced project_slides."})
        if data.get("project_authorized") is not True:
            warnings.append({"code": "missing_project_authorization",
                             "detail": "Mark project_authorized=true only after verifying explicit user request; the checker cannot verify permission itself."})
        if scope == "project-only" and papers:
            warnings.append({"code": "unexpected_papers_in_project_only", "detail": "Use paper-plus-project when papers and project work are both requested."})
        for i, slide in enumerate(project_slides, 1):
            source = slide.get("source") if isinstance(slide, dict) else None
            if not isinstance(source, str) or not source.strip():
                warnings.append({"code": "untraceable_project_evidence", "slide": i,
                                 "detail": "Every project progress page must identify a user-provided experiment/source; do not invent results."})
    comparison_authorized = data.get("cross_paper_comparison_authorized") is True
    cross_paper_slides = (resolve({'slide_ids': data['cross_paper_slide_ids']}, [], 'cross-paper')
                          if 'cross_paper_slide_ids' in data else data.get('cross_paper_slides', []))
    if not isinstance(cross_paper_slides, list):
        warnings.append({"code": "invalid_cross_paper_slides", "detail": "cross_paper_slides must be a list."})
        cross_paper_slides = []
    if cross_paper_slides and not comparison_authorized:
        warnings.append({"code": "unrequested_cross_paper_comparison",
                         "detail": "Multi-paper reports default to independent paper sections; omit cross-paper comparison/synthesis unless explicitly requested."})
    mode = data.get("mode", "journal-club")
    if mode not in ("journal-club", "deep-reading"):
        warnings.append({"code": "invalid_mode", "detail": "Use journal-club or deep-reading."})
    compact = mode == "journal-club" and not has_reason(data.get("density_reason"))
    valid_papers = []
    for idx, paper in enumerate(papers, 1):
        if not isinstance(paper, dict):
            warnings.append({"code": "invalid_paper", "detail": f"Paper {idx} must be an object."})
            continue
        name = paper.get("name") or f"paper {idx}"
        paper_type = str(paper.get("paper_type", "")).lower()
        if not paper_type:
            warnings.append({"paper": name, "code": "missing_paper_type", "detail": "Declare paper_type to select applicable checks."})
        if paper.get("role") not in ("primary", "supporting", "equal"):
            warnings.append({"paper": name, "code": "missing_or_invalid_role", "detail": "Declare role as primary, supporting or equal."})
        budget = paper.get("budget")
        if type(budget) is not int or budget <= 0:
            warnings.append({"paper": name, "code": "missing_or_invalid_budget", "detail": "Declare a positive integer budget, including covers."})
            budget = None
        slides = resolve(paper, [], name)
        if not isinstance(slides, list) or not slides:
            warnings.append({"paper": name, "code": "missing_slides", "detail": "No slides list; convert slide_plan to the checker schema."})
            continue
        if budget and len(slides) > budget:
            warnings.append({"paper": name, "code": "over_budget",
                             "detail": f"{len(slides)} slides exceed proposed budget {budget}; revise the budget with reasons or remove low-value pages."})
        valid_slides = []
        for i, slide in enumerate(slides, 1):
            if not isinstance(slide, dict) or not isinstance(slide.get("purpose"), str) or not slide["purpose"].strip():
                warnings.append({"paper": name, "slide": i, "code": "invalid_slide", "detail": "Each slide needs an object with a purpose."})
                continue
            if is_cross_paper_slide(slide) and not comparison_authorized:
                warnings.append({"paper": name, "slide": i, "code": "unrequested_cross_paper_comparison",
                                 "detail": "Remove the cross-paper comparison/synthesis unless explicitly requested; keep within-paper baselines."})
            if slide["purpose"].strip().lower() in ("project-progress", "project-experiment", "project-results"):
                warnings.append({"paper": name, "slide": i, "code": "project_slide_under_paper",
                                 "detail": "Place user-requested project pages in project_slides so project scope and sources are checked."})
                if scope == "paper-only" or not valid_scope:
                    warnings.append({"paper": name, "slide": i, "code": "unrequested_project_slides",
                                     "detail": "Verify that the user requested project content."})
                continue
            valid_slides.append((i, slide))
        valid_papers.append(dict(paper, slides=slides))
        available = paper.get("available_original_overview")
        if paper_type in METHOD_TYPES:
            if not isinstance(available, bool):
                warnings.append({"paper": name, "code": "missing_overview_availability", "detail": "Declare available_original_overview as true or false after checking sources."})
            overviews = [(i, slide) for i, slide in valid_slides if slide["purpose"] in OVERVIEW_PURPOSE]
            if not overviews:
                warnings.append({"paper": name, "code": "missing_method_overview", "detail": "No method overview in the plan."})
            else:
                first_index, first = overviews[0]
                if any(i < first_index and slide["purpose"] == "mechanism" for i, slide in valid_slides):
                    warnings.append({"paper": name, "code": "mechanism_before_overview", "detail": "Introduce the overall model before detailed mechanism pages."})
                if available is True and first.get("visual") not in OVERVIEW_VISUAL and not has_reason(paper.get("overview_reason")):
                    warnings.append({"paper": name, "code": "original_figure_not_first", "slide": first_index,
                                     "detail": "Use the original architecture first, or record overview_reason for a necessary fallback."})
                if not first.get("source"):
                    warnings.append({"paper": name, "code": "missing_overview_source", "slide": first_index,
                                     "detail": "An overview, including a redraw, needs a traceable source."})
        experiments = []
        for i, slide in valid_slides:
            if slide["purpose"] in EVIDENCE_PURPOSE:
                experiments.append(str(slide.get("experiment_id") or f"slide-{i}"))
            caption = (str(slide.get("title", "")) + " " + str(slide.get("eyebrow", ""))).lower()
            if any(x in caption for x in ("据原文重绘", "原始方法论文", "本次讲解标注", "完整模型 · 据原文")):
                warnings.append({"paper": name, "code": "production_meta_in_title", "slide": i,
                                 "detail": "Move production/source notes to compact references; keep a meaningful scientific title."})
        distinct = len(set(experiments))
        default_density = compact and not has_reason(paper.get("density_reason"))
        if default_density and paper_type in METHOD_TYPES and distinct > 2:
            warnings.append({"paper": name, "code": "too_many_evidence_topics",
                             "detail": f"{distinct} experiment topics; consider 1–2 decisive studies or record density_reason for the larger scope."})
        if default_density and paper_type in REVIEW_TYPES and paper.get("role") == "supporting" and distinct > 1:
            warnings.append({"paper": name, "code": "too_many_review_cases",
                             "detail": "A supporting review usually needs one representative cited study; record density_reason if multiple cases are necessary."})
    # This default is specific to one primary method paper plus one supporting review.
    paired_default = (len(papers) == len(valid_papers) == 2 and
                      any(p.get("paper_type") in METHOD_TYPES and p.get("role") == "primary" for p in valid_papers) and
                      any(p.get("paper_type") in REVIEW_TYPES and p.get("role") == "supporting" for p in valid_papers))
    if compact and paired_default and not any(has_reason(p.get("density_reason")) for p in valid_papers):
        total = sum(len(p["slides"]) for p in valid_papers) + len(cross_paper_slides)
        if total > 11:
            warnings.append({"code": "multi_paper_density", "detail": f"{total} slides; consider the 9–11 slide starting budget or record density_reason for the larger scope."})
    if 'slides' in data and isinstance(deck_slides, list):
        assigned = [slide for paper in valid_papers for slide in paper['slides']]
        assigned += project_slides + cross_paper_slides
        if sorted(map(id, assigned)) != sorted(map(id, deck_slides)):
            warnings.append({'code': 'unassigned_deck_slides',
                             'detail': 'Assign every deck slide to a paper, the project, or an authorized comparison once.'})
    scientific_slides = data.get('slides')
    if scientific_slides is None:
        scientific_slides = [slide for paper in valid_papers for slide in paper['slides']]
        scientific_slides += project_slides + cross_paper_slides
    try:
        audit_spec(data, scientific_slides)
    except (KeyError, TypeError, ValueError) as exc:
        warnings.append({'code': 'invalid_scientific_spec', 'detail': str(exc)})
    return warnings


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("storyboard", type=Path)
    p.add_argument("--strict", action="store_true", help="exit 1 on warnings (optional)")
    args = p.parse_args()
    data = json.loads(args.storyboard.read_text(encoding="utf-8"))
    problems = audit(data)
    print(json.dumps({"warning_count": len(problems), "warnings": problems},
                     ensure_ascii=False, indent=2))
    return int(any(p['code'] == 'invalid_scientific_spec' for p in problems)
               or (args.strict and bool(problems)))


if __name__ == "__main__":
    raise SystemExit(main())
