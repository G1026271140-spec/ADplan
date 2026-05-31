import { access, readFile } from "node:fs/promises";
import path from "node:path";
import process from "node:process";

const root = process.argv[2] ? path.resolve(process.argv[2]) : process.cwd();

const required = [
  "SKILL.md",
  "README.md",
  "START_HERE.md",
  "AGENTS.md",
  "references/onboarding_guide.md",
  "references/input_file_requirements.md",
  "references/proposal_content_framework.md",
  "references/excel_report_structure.md",
  "references/document_compaction_policy.md",
  "references/search_strategy.md",
  "references/source_selection_policy.md",
  "references/planning_reference_scoring_rubric.md",
  "references/evidence_policy.md",
  "references/report_template.md",
  "references/flow_routing_policy.md",
  "references/report_addons.md",
  "references/report_addon_registry.md",
  "references/ppt_skill_routing_policy.md",
  "references/url_log_schema.json",
  "references/design_reference_generation_policy.md",
  "references/ppt_design_reference_policy.md",
  "references/image_generation_skill_integration.md",
  "references/design_reference_manifest_schema.json",
  "scripts/extract_compact.py",
  "scripts/build_search_queries.py",
  "scripts/print_onboarding_message.py",
  "scripts/preview_server.py",
  "scripts/generate_design_references.py",
  "scripts/apply_competitive_ads_addon.py",
  "scripts/planned_analysis_addon_core.py",
  "scripts/apply_market_environment_addon.py",
  "scripts/apply_competitor_brand_product_addon.py",
  "scripts/apply_consumer_insight_profile_addon.py",
  "scripts/apply_concept_goal_summary_addon.py",
  "scripts/apply_strategy_stage_plan_addon.py",
  "scripts/apply_media_schedule_budget_addon.py",
  "scripts/apply_questionnaire_design_addon.py",
  "scripts/apply_short_video_script_design_addon.py",
  "scripts/build_creative_design_addon.py",
  "scripts/specialized_design_addon_profiles.py",
  "scripts/build_ip_character_design_reference_addon.py",
  "scripts/build_key_visual_design_reference_addon.py",
  "scripts/build_merchandise_design_reference_addon.py",
  "scripts/build_retail_terminal_design_reference_addon.py",
  "scripts/ppt_reference_addon_core.py",
  "scripts/build_report_to_ppt_reference_addon.py",
  "scripts/build_addon_to_ppt_reference_addon.py",
  "scripts/build_design_images_to_ppt_reference_addon.py",
  "scripts/check_addon_skill_availability.py",
  "agents/openai.yaml"
];

const issues = [];

async function exists(rel) {
  try { await access(path.join(root, rel)); return true; }
  catch { return false; }
}

async function read(rel) {
  return readFile(path.join(root, rel), "utf8").catch(() => "");
}

for (const rel of required) {
  if (!(await exists(rel))) issues.push(`missing required file: ${rel}`);
}

const skill = await read("SKILL.md");
const requiredSkillPhrases = [
  "Startup / Onboarding Mode",
  "Same-Company Exclusion",
  "Balanced 1:1 Local + Web Search",
  "balanced_1to1",
  "local_cases",
  "策划参考值",
  "可参考案例",
  "创意修改建议",
  "Token-Saving Extraction",
  "onboarding_guide.md",
  "Phase 4. 设计参考, Optional",
  "设计参考图_PROMPTS.txt",
  "image-generation-sh-imgref-gpt-image-2",
  "PPT设计参考",
  "ppt-master-main",
  "Global PPT Generation Rule",
  "Any task that creates, edits, exports, regenerates, or demonstrates a PPT/PPTX must be routed through the external PPT skill routing policy",
  "Do not use local adplan-auditor scripts",
  "guizang-ppt-skill-main",
  "ppt_skill_routing_policy.md",
  "A 固定流程",
  "B 半固定流程",
  "C 自定义流程",
  "检测到您在默认报告之外还希望增加专项分析",
  "检测到您希望跳过标准完整流程",
  "当前已经生成策划参考报告"
];

for (const phrase of requiredSkillPhrases) {
  if (!skill.includes(phrase)) issues.push(`SKILL.md missing required phrase: ${phrase}`);
}

const scoring = await read("references/planning_reference_scoring_rubric.md");
for (const phrase of ["整体创意", "洞察文案", "视觉设计", "活动创新", "0.3", "0.1", "未提供，不计分"]) {
  if (!scoring.includes(phrase)) issues.push(`planning_reference_scoring_rubric.md missing required phrase: ${phrase}`);
}

const search = await read("references/search_strategy.md");
for (const phrase of ["Default mode: `balanced_1to1`", "1:1 Source Ratio Rule", "Local MCP Search Rules", "Public Web Search Rules"]) {
  if (!search.includes(phrase)) issues.push(`search_strategy.md missing required phrase: ${phrase}`);
}

const sourcePolicy = await read("references/source_selection_policy.md");
for (const phrase of ["balanced_1to1", "Default source mode", "local_only", "web_only"]) {
  if (!sourcePolicy.includes(phrase)) issues.push(`source_selection_policy.md missing required phrase: ${phrase}`);
}

const excel = await read("references/excel_report_structure.md");
for (const sheet of ["策划参考值评估", "可参考案例", "创意修改建议"]) {
  if (!excel.includes(sheet)) issues.push(`excel_report_structure.md missing sheet: ${sheet}`);
}
for (const phrase of ["总策划参考值", "高参考重合", "来源链接/本地ID", "是否纳入评分"]) {
  if (!excel.includes(phrase)) issues.push(`excel_report_structure.md missing required phrase: ${phrase}`);
}

const addons = await read("references/report_addons.md");
for (const phrase of ["Report Add-ons", "竞品广告分析", "competitive-ads-extractor", "apply_competitive_ads_addon.py", "默认不改变主评分", "report_addon_registry.md", "check_addon_skill_availability.py"]) {
  if (!addons.includes(phrase)) issues.push(`report_addons.md missing required phrase: ${phrase}`);
}

const addonRegistry = await read("references/report_addon_registry.md");
for (const phrase of [
  "Report Add-on Registry",
  "competitive_ads_analysis",
  "market_environment_analysis",
  "consumer_insight_profile",
  "strategy_stage_plan",
  "media_schedule_budget",
  "questionnaire_design",
  "ip_character_design_reference",
  "report_to_ppt_reference",
  "competitive-ads-extractor",
  "content-research-writer",
  "spreadsheet-formula-helper",
  "canvas-design",
  "guizang-ppt-skill-main",
  "ppt-master-main"
]) {
  if (!addonRegistry.includes(phrase)) issues.push(`report_addon_registry.md missing required phrase: ${phrase}`);
}

const addonAvailability = await read("scripts/check_addon_skill_availability.py");
for (const phrase of ["AWESOME_CODEX_SKILLS_ROOT", "OPTIONAL_SKILLS", "competitive-ads-extractor", "content-research-writer", "canvas-design", "guizang-ppt-skill-main"]) {
  if (!addonAvailability.includes(phrase)) issues.push(`check_addon_skill_availability.py missing required phrase: ${phrase}`);
}

const flow = await read("references/flow_routing_policy.md");
for (const phrase of ["A 固定流程", "B 半固定流程", "C 自定义流程", "Flow Transition Policy", "A -> B -> C", "At most two", "module-order", "guizang-ppt-skill-main"]) {
  if (!flow.includes(phrase)) issues.push(`flow_routing_policy.md missing required phrase: ${phrase}`);
}

const preview = await read("scripts/preview_server.py");
for (const phrase of ["--module-order", "normalize_module_order", "module_order", "moduleOrder()", "serve_ppt_asset", "html_entry"]) {
  if (!preview.includes(phrase)) issues.push(`preview_server.py missing module order phrase: ${phrase}`);
}

const pptRouting = await read("references/ppt_skill_routing_policy.md");
for (const phrase of ["guizang-ppt-skill-main", "ppt-master-main", "Default choice", "at most 30 pages", "Conversion Before Call"]) {
  if (!pptRouting.includes(phrase)) issues.push(`ppt_skill_routing_policy.md missing required phrase: ${phrase}`);
}

const onboarding = await read("references/onboarding_guide.md");
for (const phrase of ["Chinese Startup Message Template", "Supported formats", "Do not start web search in onboarding mode", "策划参考值评估"]) {
  if (!onboarding.includes(phrase)) issues.push(`onboarding_guide.md missing required phrase: ${phrase}`);
}

const inputReq = await read("references/input_file_requirements.md");
for (const phrase of ["PDF", "PPTX", "DOCX", "Same-Company Rule"]) {
  if (!inputReq.includes(phrase)) issues.push(`input_file_requirements.md missing required phrase: ${phrase}`);
}

const framework = await read("references/proposal_content_framework.md");
for (const phrase of ["Project Basics", "Creative Direction", "Activity Design", "Media and Budget"]) {
  if (!framework.includes(phrase)) issues.push(`proposal_content_framework.md missing required phrase: ${phrase}`);
}

const designPolicy = await read("references/design_reference_generation_policy.md");
for (const phrase of ["Design Reference Policy", "创意设计参考", "PPT设计参考", "设计参考图_PROMPTS.txt", "策划参考值", "Naming Rule", "PPT skill routing policy"]) {
  if (!designPolicy.includes(phrase)) issues.push(`design_reference_generation_policy.md missing required phrase: ${phrase}`);
}

const pptPolicy = await read("references/ppt_design_reference_policy.md");
for (const phrase of ["GUIZANG_PPT_ROOT", "guizang-ppt-skill-main", "PPT_MASTER_ROOT", "ppt-master-main", "PPT_MASTER_SKILL", "explicitly asked", "PPT设计参考", "Global PPT Rule", "approved routes", "Do not use local AdPlan Auditor scripts"]) {
  if (!pptPolicy.includes(phrase)) issues.push(`ppt_design_reference_policy.md missing required phrase: ${phrase}`);
}

const imageIntegration = await read("references/image_generation_skill_integration.md");
for (const phrase of ["image-generation-sh-imgref-gpt-image-2", "generate_image.py", "--prompt", "msg.dst_url"]) {
  if (!imageIntegration.includes(phrase)) issues.push(`image_generation_skill_integration.md missing required phrase: ${phrase}`);
}

const readme = await read("README.md");
for (const phrase of ["V7 Changes", "Optional Design Reference", "PPT设计参考", "设计参考图_PROMPTS.txt", "generate_design_references.py", "策划参考值评估", "guizang-ppt-skill-main", "ppt-master-main"]) {
  if (!readme.includes(phrase)) issues.push(`README.md missing V7 phrase: ${phrase}`);
}

for (const phrase of ["Preview and Final Packaging", "preview_server.py", "确认生成统一产出文件夹", "final_manifest.json", "PPT creation still belongs to the external PPT-skill workflow"]) {
  if (!readme.includes(phrase)) issues.push(`README.md missing preview packaging phrase: ${phrase}`);
}

if (issues.length) {
  console.log(JSON.stringify({ ok: false, requiredFiles: required.length, checkedRoot: root }, null, 2));
  for (const issue of issues) console.error(`ERROR: ${issue}`);
  process.exit(1);
}

console.log(JSON.stringify({ ok: true, requiredFiles: required.length, checkedRoot: root }, null, 2));
console.log("OK: AdPlan Auditor V7 planning reference value workflow is structurally valid.");
