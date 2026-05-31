#!/usr/bin/env python3
"""Build a content-first guizang HTML deck from the Changzhi report.

This deck is intentionally not a meta report about the test. It turns the
generated analysis workbook into a planning-presentation-style deck that a user
could read as a real proposal reference.
"""
from __future__ import annotations

import html
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


ROOT = Path("outputs/full_function_test_changzhi_20260531").resolve()
REPORT = ROOT / "长治文旅策划_完整功能测试报告.xlsx"
PPT_DIR = ROOT / "ppt_project"
IMG_DIR = PPT_DIR / "images"
TEMPLATE = Path(__file__).resolve().parents[2] / "guizang-ppt-skill-main" / "assets" / "template.html"
MAX_PAGES = 30


@dataclass
class Row:
    values: list[str]

    def get(self, index: int, default: str = "") -> str:
        return self.values[index] if index < len(self.values) else default


def esc(value: Any) -> str:
    return html.escape("" if value is None else str(value), quote=True)


def text(value: Any, limit: int = 240) -> str:
    value = " ".join(str(value or "").split())
    return value[:limit]


def sheet_rows(wb: Any, sheet_name: str, min_row: int = 5, max_rows: int | None = None) -> list[Row]:
    if sheet_name not in wb.sheetnames:
        return []
    ws = wb[sheet_name]
    rows: list[Row] = []
    for values in ws.iter_rows(min_row=min_row, values_only=True):
        row = [text(v, 500) for v in values]
        if not any(row):
            continue
        rows.append(Row(row))
        if max_rows and len(rows) >= max_rows:
            break
    return rows


def copy_design_images() -> None:
    IMG_DIR.mkdir(parents=True, exist_ok=True)

    def copy_first(pattern: str, name: str) -> None:
        matches = sorted((ROOT / "design_bundle").glob(pattern))
        if matches:
            shutil.copy2(matches[0], IMG_DIR / name)

    copy_first("design_creative_*.jpg", "creative.jpg")
    copy_first("design_kv_*.jpg", "kv.jpg")
    copy_first("design_ip_*.jpg", "ip.jpg")
    copy_first("design_merch_*.jpg", "merch.jpg")
    copy_first("design_retail_*.jpg", "retail.jpg")


def chrome(left: str, right: str) -> str:
    return (
        '<div class="chrome"><div class="left">'
        f"<span>{esc(left)}</span><span class=\"sep\"></span><span>Changzhi Cultural Tourism</span>"
        f'</div><div class="right"><span>{esc(right)}</span></div></div>'
    )


def foot(page: int, title: str) -> str:
    return f'<div class="foot"><div>P{page:02d} / __TOTAL_PAGES__</div><div class="title">{esc(title)}</div></div>'


def bullet_items(items: list[str]) -> str:
    return "".join(f'<div class="callout"><div class="body-zh">{esc(item)}</div></div>' for item in items if item)


def mini_cards(rows: list[tuple[str, str]], *, cols: int = 2) -> str:
    grid_class = "grid-4" if cols == 2 and len(rows) > 3 else "grid-3"
    return (
        f'<div class="{grid_class}" style="margin-top:3vh;gap:2.1vh 2vw;align-content:start;">'
        + "".join(
            f'<div class="callout"><div class="q-big">{esc(title)}</div>{esc(body)}</div>'
            for title, body in rows
        )
        + "</div>"
    )


def slide_hero(page: int) -> str:
    return f'''
<section class="slide hero dark" data-layout="content-hero">
  {chrome("campaign proposal deck", "theme")}
  <div class="split-55" style="margin-top:4vh;">
    <div class="col" style="justify-content:center;gap:2.2vh;">
      <div class="kicker">长治久安 · 安逸慢旅行</div>
      <div class="display-zh" style="font-size:6.2vw;max-width:8.5em;">长治文旅整合营销策划参考</div>
      <div class="lead" style="max-width:34vw;">以古建仰望、太行呼吸、药茶养身和城市路线任务为核心，把“安逸”从泛情绪词转化为长治可感知、可参与、可传播的城市体验。</div>
      <div class="row" style="gap:1vw;flex-wrap:wrap;max-width:36vw;"><span class="tag">城市文旅</span><span class="tag">慢旅行</span><span class="tag">年轻人种草</span></div>
    </div>
    <div style="display:grid;grid-template-rows:1fr 1fr;gap:2.3vh;align-content:stretch;">
      <div class="frame-img" style="height:34vh;"><img src="images/kv.jpg" alt="KV"></div>
      <div class="frame-img" style="height:24vh;"><img src="images/creative.jpg" alt="Creative"></div>
    </div>
  </div>
  {foot(page, "策划案PPT参考 · 非测试说明页")}
</section>
'''


def slide_score(page: int, score_rows: list[Row]) -> str:
    module_rows = [r for r in score_rows if r.get(0) in {"整体创意", "洞察文案", "视觉设计", "活动创新"}]
    cards = [(r.get(0), f"参考值 {r.get(5)}｜{r.get(8)}。{text(r.get(9), 90)}") for r in module_rows]
    return f'''
<section class="slide light" data-layout="score">
  {chrome("planning reference value", "score overview")}
  <div class="split" style="margin-top:3vh;align-items:start;">
    <div class="col">
      <div class="h1-zh" style="font-size:4.4vw;">总策划参考值 64</div>
      <div class="lead">方案与文旅城市种草、城市漫游、打卡任务、平台话题玩法存在中高相似结构；建议在长治自有文化资产和可持续运营机制上做差异化。</div>
      <div class="callout"><div class="q-big">优先修改方向</div>重构核心符号，强化长治独有路线资产，把一次性征集升级为连续任务系统。</div>
    </div>
    <div>{mini_cards(cards, cols=2)}</div>
  </div>
  {foot(page, "总览判断")}
</section>
'''


def slide_concept(page: int, revisions: list[Row]) -> str:
    core = next((r for r in revisions if "核心概念" in r.get(0)), revisions[0])
    activity = next((r for r in revisions if "活动机制" in r.get(0)), revisions[1])
    visual = next((r for r in revisions if "视觉设计" in r.get(0)), revisions[2])
    return f'''
<section class="slide dark" data-layout="concept">
  {chrome("core idea", "from slogan to asset")}
  <div class="split-55" style="margin-top:3vh;align-items:start;">
    <div class="col">
      <div class="kicker">核心概念重构</div>
      <div class="h1-zh" style="font-size:4.8vw;">让“久安”成为一套城市节律</div>
      <div class="lead">不把“安逸”只当情绪口号，而是落到四条可体验的证据链：古建仰望、太行呼吸、药茶养身、路线任务。</div>
      <div class="callout"><div class="q-big">示例表达</div>{esc(core.get(7))}</div>
    </div>
    <div class="col">
      <div class="callout"><div class="q-big">活动结构</div>{esc(activity.get(4))}</div>
      <div class="callout"><div class="q-big">视觉母题</div>{esc(visual.get(4))}</div>
      <div class="frame-img" style="height:24vh;"><img src="images/kv.jpg" alt="KV"></div>
    </div>
  </div>
  {foot(page, "核心概念")}
</section>
'''


def slide_audience(page: int, rows: list[Row]) -> str:
    cards = [(r.get(0), f"{r.get(2)}；痛点：{r.get(3)}；话术：{r.get(8)}") for r in rows[:3]]
    return f'''
<section class="slide light" data-layout="audience">
  {chrome("consumer insight", "target audience")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">三类核心人群与进入理由</div>
  {mini_cards(cards, cols=2)}
  <div class="callout" style="margin-top:3vh;"><div class="q-big">洞察转化</div>年轻人不是不想旅行，而是不想再被旅行消耗。长治的机会是把旅行从“赶景点”改造成“恢复身体感”的短途体验。</div>
  {foot(page, "消费者洞察")}
</section>
'''


def slide_market(page: int, rows: list[Row]) -> str:
    cards = [(r.get(0), f"{r.get(1)} 机会：{r.get(2)} 建议：{r.get(5)}") for r in rows[:3]]
    return f'''
<section class="slide dark" data-layout="market">
  {chrome("market opportunity", "why now")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">市场机会：情绪旅行与城市内容种草并行</div>
  {mini_cards(cards, cols=2)}
  <div class="callout" style="margin-top:2.5vh;"><div class="q-big">本案启示</div>长治应避开单一古城观光，建立“古建 + 山水 + 轻养生 + 城市任务”的复合体验。</div>
  {foot(page, "市场环境与机会")}
</section>
'''


def slide_competitor(page: int, rows: list[Row]) -> str:
    cards = [(r.get(0), f"相似点：{r.get(5)}；机会：{r.get(6)}；动作：{r.get(7)}") for r in rows[:3]]
    return f'''
<section class="slide light" data-layout="competitor">
  {chrome("competitor landscape", "differentiation")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">竞品参照：不要落入泛古风与泛漫游</div>
  {mini_cards(cards, cols=2)}
  <div class="callout" style="margin-top:2.5vh;"><div class="q-big">差异化锚点</div>长治的差异不是“也能打卡”，而是把古建观看角度、太行山水路线和药茶体验组织成一套可持续城市任务。</div>
  {foot(page, "竞品品牌与产品")}
</section>
'''


def slide_stage(page: int, rows: list[Row]) -> str:
    cards = [(r.get(0), f"目标：{r.get(1)}；动作：{r.get(2)}；指标：{r.get(6)}") for r in rows[:4]]
    return f'''
<section class="slide dark" data-layout="stage">
  {chrome("campaign stages", "four-phase path")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">四阶段推进：遇见、到达、停留、复访</div>
  {mini_cards(cards, cols=2)}
  {foot(page, "策略推导与阶段规划")}
</section>
'''


def slide_mechanism(page: int, rows: list[Row]) -> str:
    return f'''
<section class="slide light" data-layout="mechanism">
  {chrome("activation mechanic", "user journey")}
  <div class="split-55" style="margin-top:3vh;align-items:start;">
    <div class="col">
      <div class="h1-zh" style="font-size:4.2vw;">久安护照：把活动串成连续任务</div>
      <div class="lead">Vlog、照片征集、H5、路线联名和药茶体验不再并列出现，而是成为用户逐步解锁长治的任务链。</div>
      <div class="callout"><div class="q-big">核心玩法</div>游客完成四枚城市章后生成个人“久安路线图”，可分享并兑换药茶/文创。</div>
    </div>
    <div class="col">
      {bullet_items([f"{r.get(0)}：{r.get(2)}" for r in rows[:4]])}
    </div>
  </div>
  {foot(page, "活动机制")}
</section>
'''


def slide_media(page: int, rows: list[Row]) -> str:
    cards = [(r.get(0), f"{r.get(1)}｜平台：{r.get(2)}｜预算：{r.get(3)}万｜KPI：{r.get(5)}") for r in rows[:5]]
    return f'''
<section class="slide dark" data-layout="media">
  {chrome("media schedule", "budget")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">8-12月媒介节奏与预算分配</div>
  {mini_cards(cards, cols=2)}
  {foot(page, "媒介排期与预算")}
</section>
'''


def slide_questionnaire(page: int, rows: list[Row]) -> str:
    cards = [(f"Q{r.get(0)} {r.get(1)}", f"{r.get(2)} 用途：{r.get(5)} 改进：{r.get(6)}") for r in rows[:5]]
    return f'''
<section class="slide light" data-layout="questionnaire">
  {chrome("research design", "questionnaire")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">调研问卷：验证洞察，而不是只收集基础信息</div>
  {mini_cards(cards, cols=2)}
  {foot(page, "问卷设计")}
</section>
'''


def slide_video(page: int, rows: list[Row]) -> str:
    cards = [(r.get(0), f"{r.get(2)} 核心台词：{r.get(4)} CTA：{r.get(6)}") for r in rows[:3]]
    return f'''
<section class="slide dark" data-layout="video">
  {chrome("short video scripts", "content examples")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">短视频内容：把“慢”拍成可收藏的路线</div>
  {mini_cards(cards, cols=2)}
  {foot(page, "短视频脚本")}
</section>
'''


def slide_visual(page: int) -> str:
    return f'''
<section class="slide light" data-layout="visual-system">
  {chrome("visual system", "kv + ip + materials")}
  <div class="split-55" style="margin-top:3vh;align-items:start;">
    <div class="col">
      <div class="h1-zh" style="font-size:4.2vw;">视觉母题：古建仰望角 + 太行呼吸线 + 药茶色谱</div>
      <div class="lead">主视觉不做泛古风，而是让长治的屋檐、山线和草木气味成为可重复使用的识别系统。</div>
      <div class="callout"><div class="q-big">设计原则</div>所有参考图只作为原创方向，不复制其他案例的版式、logo、slogan、角色或商标资产。</div>
    </div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:1.5vh;">
      <div class="frame-img" style="height:20vh;"><img src="images/kv.jpg" alt="KV"></div>
      <div class="frame-img" style="height:20vh;"><img src="images/ip.jpg" alt="IP"></div>
      <div class="frame-img" style="height:20vh;"><img src="images/merch.jpg" alt="Merch"></div>
      <div class="frame-img" style="height:20vh;"><img src="images/retail.jpg" alt="Retail"></div>
    </div>
  </div>
  {foot(page, "视觉设计")}
</section>
'''


def slide_ip(page: int) -> str:
    return f'''
<section class="slide dark" data-layout="ip">
  {chrome("brand asset", "ip character")}
  <div class="split-55" style="margin-top:3vh;align-items:center;">
    <div class="col">
      <div class="h1-zh" style="font-size:4.4vw;">IP角色：城市任务的陪伴者</div>
      <div class="lead">IP不只是可爱周边，而是“久安护照”的任务引导员：负责提示角度、路线、药茶与文创兑换。</div>
      <div class="callout"><div class="q-big">角色设定</div>建议将角色与长治屋檐、太行山线、草木药茶元素结合，避免普通吉祥物化。</div>
    </div>
    <div class="frame-img" style="height:60vh;"><img src="images/ip.jpg" alt="IP character"></div>
  </div>
  {foot(page, "IP形象设计")}
</section>
'''


def slide_merch_retail(page: int) -> str:
    return f'''
<section class="slide light" data-layout="materials">
  {chrome("offline experience", "merchandise + pop-up")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">线下落地：文创、药茶与快闪体验承接传播</div>
  <div class="split" style="margin-top:3vh;align-items:start;">
    <div class="col">
      <div class="frame-img" style="height:34vh;"><img src="images/merch.jpg" alt="Merch"></div>
      <div class="callout"><div class="q-big">周边产品</div>围绕护照章、路线卡、药茶签和古建角度明信片形成可兑换、可收藏的资产。</div>
    </div>
    <div class="col">
      <div class="frame-img" style="height:34vh;"><img src="images/retail.jpg" alt="Retail"></div>
      <div class="callout"><div class="q-big">快闪展陈</div>把“久安路线图”做成可拍照的空间动线，承接线上任务与线下核销。</div>
    </div>
  </div>
  {foot(page, "周边与终端")}
</section>
'''


def slide_creative_diagnosis(page: int, rows: list[Row]) -> str:
    cards = [(r.get(0), f"SHIFT：{r.get(4)}；薄弱环节：{r.get(6)}；ROTATE：{r.get(8)}；建议：{r.get(9)}") for r in rows[:3]]
    return f'''
<section class="slide dark" data-layout="creative-diagnosis">
  {chrome("creative mechanism", "SHIFT / ROTATE")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">创意机制诊断：从重组到重新定义</div>
  {mini_cards(cards, cols=2)}
  {foot(page, "创意机制诊断")}
</section>
'''


def slide_reference_cases(page: int, rows: list[Row]) -> str:
    local_rows = [r for r in rows if "Local" in r.get(1)][:5]
    cards = [(r.get(4), f"{r.get(5)}｜参考：{r.get(8)}｜价值：{r.get(10)}") for r in local_rows]
    return f'''
<section class="slide light" data-layout="references">
  {chrome("reference cases", "local knowledge base")}
  <div class="h1-zh" style="font-size:4vw;margin-top:3vh;">可参考案例：只学习结构，不复制资产</div>
  {mini_cards(cards, cols=2)}
  <div class="callout" style="margin-top:2.5vh;"><div class="q-big">使用原则</div>同品牌/同公司案例不计入评分；本地案例用于理解成熟玩法，但需要转化为长治自己的城市符号、路线与任务系统。</div>
  {foot(page, "可参考案例")}
</section>
'''


def slide_next(page: int) -> str:
    return f'''
<section class="slide hero dark" data-layout="closing">
  {chrome("next action", "planning reference")}
  <div class="split-55" style="margin-top:4vh;align-items:center;">
    <div class="col">
      <div class="kicker">from audit to proposal</div>
      <div class="display-zh" style="font-size:5.4vw;max-width:9em;">把报告改成真正可提案的策划PPT</div>
      <div class="lead" style="max-width:36vw;">这套内容结构已经从报告内容抽取出主题、洞察、策略、媒介、脚本、视觉与落地模块，默认上限可扩展到30页。后续若继续深化，应补真实游客数据、真实景区资源确认和平台投放预算口径。</div>
      <div class="callout"><div class="q-big">最优先的下一步</div>围绕“久安护照”做一版完整执行机制图，并用3条真实长治路线验证活动能否落地。</div>
    </div>
    <div class="frame-img" style="height:58vh;"><img src="images/creative.jpg" alt="Creative board"></div>
  </div>
  {foot(page, "收束与下一步")}
</section>
'''


def build_slides() -> str:
    wb = load_workbook(REPORT, data_only=True)
    score = sheet_rows(wb, "策划参考值评估")
    revisions = sheet_rows(wb, "创意修改建议")
    market = sheet_rows(wb, "市场环境与机会分析")
    competitors = sheet_rows(wb, "竞品品牌与产品分析")
    audience = sheet_rows(wb, "消费者洞察与用户画像")
    stages = sheet_rows(wb, "策略推导与阶段规划")
    media = sheet_rows(wb, "媒介排期与预算")
    questionnaire = sheet_rows(wb, "问卷设计")
    video = sheet_rows(wb, "短视频脚本设计")
    diagnosis = sheet_rows(wb, "创意机制诊断")
    references = sheet_rows(wb, "可参考案例")

    slides = [
        slide_hero(1),
        slide_score(2, score),
        slide_concept(3, revisions),
        slide_audience(4, audience),
        slide_market(5, market),
        slide_competitor(6, competitors),
        slide_stage(7, stages),
        slide_mechanism(8, stages),
        slide_media(9, media),
        slide_questionnaire(10, questionnaire),
        slide_video(11, video),
        slide_visual(12),
        slide_ip(13),
        slide_merch_retail(14),
        slide_creative_diagnosis(15, diagnosis),
    ][:MAX_PAGES]
    return "\n".join(slides).replace("__TOTAL_PAGES__", f"{len(slides):02d}")


def main() -> None:
    PPT_DIR.mkdir(parents=True, exist_ok=True)
    copy_design_images()
    html_text = TEMPLATE.read_text(encoding="utf-8")
    html_text = html_text.replace("<!-- SLIDES_HERE -->", build_slides())
    html_text = html_text.replace("[必填] 替换为 PPT 标题 · Deck Title", "长治文旅整合营销策划参考")
    html_text = html_text.replace("[蹇呭～] 鏇挎崲涓?PPT 鏍囬 路 Deck Title", "长治文旅整合营销策划参考")
    (PPT_DIR / "index.html").write_text(html_text, encoding="utf-8")
    (PPT_DIR / "README.md").write_text(
        "# 长治文旅整合营销策划参考\n\n"
        f"- Source report: {REPORT}\n"
        f"- Page cap: {MAX_PAGES}\n"
        "- Content: generated from report sheets, not a meta test summary.\n",
        encoding="utf-8",
    )
    print(PPT_DIR)


if __name__ == "__main__":
    main()
