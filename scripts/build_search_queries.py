#!/usr/bin/env python3
"""Build search queries for AdPlan Auditor.

Input: compact_proposal.json or a small JSON object with extracted fields.
Output: JSON with queries and same-company exclusion terms.
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Dict, List

MODULE_TO_QUERY_PREFIX = {
    "core_campaign_concept": ["campaign case", "brand activation case", "营销案例", "品牌活动案例"],
    "insight_copy": ["consumer insight campaign", "strategy copy case", "消费者洞察 营销案例", "洞察文案 策划案"],
    "activity_mechanism": ["user participation campaign", "challenge campaign", "互动活动 案例", "挑战赛 营销案例"],
    "brand_cooperation": ["brand collaboration campaign", "co-branding case", "品牌联名 案例", "跨界合作 营销案例"],
    "visual_or_ip_design": ["campaign key visual", "IP marketing case", "主视觉 营销案例", "IP营销 案例"],
    "ppt_style_or_layout": ["campaign proposal deck style", "key visual layout case", "策划案 PPT 风格", "营销方案 版式 视觉 案例"],
    "short_video_or_social_content": ["short video campaign", "social media campaign", "短视频营销 案例", "小红书 种草 案例"],
    "offline_activation_or_store_design": ["pop-up store activation", "offline activation case", "快闪店 营销案例", "线下活动 案例"],
    "media_schedule": ["media plan campaign case", "KOL campaign media schedule", "媒介排期 案例", "达人投放 案例"],
    "budget_structure": ["campaign budget allocation", "KOL budget case", "营销预算 分配 案例", "达人报价 预算 案例"],
}


def load_input(path: Path) -> Dict:
    return json.loads(path.read_text("utf-8"))


def keywords(text: str, limit: int = 8) -> List[str]:
    text = re.sub(r"[|,，。；;:/\\()（）\[\]{}]", " ", text or "")
    parts = [p.strip() for p in re.split(r"\s+", text) if len(p.strip()) >= 2]
    seen, out = set(), []
    for p in parts:
        if p.lower() not in seen:
            out.append(p)
            seen.add(p.lower())
        if len(out) >= limit:
            break
    return out


def infer_exclusions(data: Dict) -> List[str]:
    md = data.get("metadata", {})
    candidates = [
        md.get("brand_or_project_name"),
        md.get("company_or_owner"),
        md.get("proposal_title"),
    ]
    candidates += data.get("exclusion_terms", []) or []
    out = []
    for c in candidates:
        if not c or "Infer" in str(c):
            continue
        for item in re.split(r"[/|,，;；]", str(c)):
            item = item.strip()
            if 2 <= len(item) <= 40 and item not in out:
                out.append(item)
    return out


def build_queries(data: Dict, max_queries: int = 24) -> Dict:
    md = data.get("metadata", {})
    industry = md.get("industry") or ""
    market = md.get("target_market") or ""
    modules = data.get("extracted_modules", {})
    exclusions = infer_exclusions(data)

    queries = []
    batch = 1
    for module, prefixes in MODULE_TO_QUERY_PREFIX.items():
        value = modules.get(module, {}).get("value", "")
        if not value or value == "Not clearly provided.":
            continue
        keys = keywords(value, 5)
        if not keys:
            continue
        base = " ".join(keys[:4])
        for prefix in prefixes[:2]:
            query = " ".join([industry, market, base, prefix]).strip()
            if query:
                queries.append({
                    "search_batch": f"B{batch:02d}",
                    "module": module,
                    "query": query,
                    "exclude_terms": exclusions,
                    "note": "Filter out same-company results after retrieval; use other-brand cases only.",
                })
                batch += 1
            if len(queries) >= max_queries:
                break
        if len(queries) >= max_queries:
            break

    return {"queries": queries, "same_company_exclusion_terms": exclusions}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("input_json")
    parser.add_argument("--out", default="search_queries.json")
    parser.add_argument("--max-queries", type=int, default=24)
    args = parser.parse_args()

    data = load_input(Path(args.input_json))
    result = build_queries(data, args.max_queries)
    Path(args.out).write_text(json.dumps(result, ensure_ascii=False, indent=2), "utf-8")
    print(json.dumps({"output": args.out, "query_count": len(result["queries"]), "exclusions": result["same_company_exclusion_terms"]}, ensure_ascii=False))


if __name__ == "__main__":
    main()
