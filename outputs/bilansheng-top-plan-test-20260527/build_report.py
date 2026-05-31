from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


OUT = Path(__file__).resolve().parent
REPORT = OUT / "碧莲盛置顶计划_策划参考值评估报告.xlsx"
summary = json.loads((OUT / "proposal_summary.json").read_text(encoding="utf-8"))
local_search = json.loads((OUT / "local_search_results.json").read_text(encoding="utf-8"))

web_cases = [
    {
        "id": "W01",
        "title": "雅萌 x 丁香医生：深度 IP 赋能，共创健康营销标杆案例",
        "brand": "雅萌 / 丁香医生",
        "url": "https://www.adquan.com/article/290814",
        "module": "医生IP/专业背书/线下快闪",
        "note": "专业护肤教育、丁香医生背书、线上话题+线下皮肤颜究院快闪，可参考其“专业内容降低疑虑”的链路。",
    },
    {
        "id": "W02",
        "title": "丁香园「明星医生」计划",
        "brand": "丁香园 / 丁香医生",
        "url": "https://commercial.dxy.cn/article/745323",
        "module": "医生IP",
        "note": "从临床医生科普到个人IP塑造，强调专业性、通俗表达和方法论驱动，适合作为董医生IP的参考。",
    },
    {
        "id": "W03",
        "title": "丁香「营销赋能」商业产品解读",
        "brand": "丁香医生",
        "url": "https://www.adquan.com/article/304388",
        "module": "健康营销/内容IP",
        "note": "品牌与健康内容IP共创知识内容、联名主题活动、联名礼盒，说明专业背书如何转化为信任。",
    },
    {
        "id": "W04",
        "title": "小红书医美行业营销增长白皮书",
        "brand": "来鼓 / 小红书生态资料",
        "url": "https://pdf.dfcfw.com/pdf/H3_AP202512101797434884_1.pdf",
        "module": "医美决策链路",
        "note": "提到当代医美决策从困惑触发、内容搜索、信任构建到私信咨询，能校准本案从话题到咨询的转化路径。",
    },
    {
        "id": "W05",
        "title": "小红书医美专项治理报道",
        "brand": "小红书 / 界面新闻",
        "url": "https://www.jiemian.com/article/7115647.html",
        "module": "合规风险",
        "note": "医美内容治理要求专业内容、正规机构与执业医师背书，提示本案UGC和种草内容需严控合规。",
    },
]

evaluation_rows = [
    [
        "整体创意",
        64,
        "中高可参考",
        "“置顶”概念与发际线焦虑有记忆点，但话题分享、医生科普、小程序、H5、音乐合作和公益活动的组合方式与健康/医美平台通用打法接近。",
        "小红书医美破圈进行时；雅萌x丁香医生；小红书早知道大会",
        "把“置顶”从泛社交动作升级为毛发健康专属诊断体验，例如“发际线置顶指数”“头顶压力地图”“90天毛囊管理计划”，形成更不可替代的品牌资产。",
        "local://cd025430a2b458c7#chunk-1; https://www.adquan.com/article/290814",
    ],
    [
        "洞察文案",
        58,
        "中等可参考",
        "方案抓到外貌评价、脱发焦虑和自我接纳，但文案更像情绪诗/歌词，缺少对植发决策顾虑、价格安全恢复周期的具体穿透。",
        "小红书医美增长白皮书；丁香医生内容营销",
        "增加“怕假、怕贵、怕疼、怕恢复尴尬”的真实阻碍，用问答式文案替代空泛情绪，如“发际线不是一夜退后，决策也不该一眼冲动”。",
        "https://pdf.dfcfw.com/pdf/H3_AP202512101797434884_1.pdf",
    ],
    [
        "视觉设计",
        72,
        "高参考重合",
        "浅蓝米黄网格、手账边框、卡通医生IP与社交平台拼贴，年轻友好但医疗可信度不足，和小红书美尚/健康科普类提案视觉语汇接近。",
        "小红书营销IP通案；丁香医生健康营销；医美破圈进行时",
        "建立“专业医疗白+毛囊微观绿+发丝黑”的视觉系统，使用诊断界面、毛囊显微图形和真实服务触点替代学生手账风，避免与普通社交种草PPT同质化。",
        "local://cd025430a2b458c7#chunk-1; local://cd025430a2b458c7#chunk-86",
    ],
    [
        "活动创新",
        68,
        "高参考重合",
        "医生IP、H5问答、话题UGC、公益日和线上线下矩阵是成熟健康营销常用组件，当前缺少一个能把用户数据、咨询线索和内容传播串成闭环的核心机制。",
        "小红书医美破圈进行时；早知道大会；雅萌皮肤颜究院",
        "将各阶段统一到“置顶档案”机制：用户完成头皮风险自测、医生答疑、服务预约和恢复记录后获得不同等级的可分享档案，既便于UGC也便于转化追踪。",
        "local://cd025430a2b458c7#chunk-27; https://www.adquan.com/article/290814",
    ],
    [
        "媒介排期及预算",
        61,
        "中高可参考",
        "微博、小红书、抖音、B站、知乎、H5和朋友圈广告矩阵完整，但预算表更多按物料/事件罗列，缺少不同平台在认知、信任、咨询转化中的角色分工。",
        "小红书医美增长白皮书；本地平台营销通案",
        "把46W拆成认知曝光、专业信任、线索转化、复访沉淀四类预算，并为每类设定KPI：搜索增长、医生问答完成率、咨询点击率、到院预约率。",
        "https://pdf.dfcfw.com/pdf/H3_AP202512101797434884_1.pdf; page 27",
    ],
]

creative_rows = [
    ["视觉设计", 72, "高参考重合", "小红书营销IP通案 / 丁香医生健康营销", "医疗可信视觉不足，手账风和卡通医生容易弱化专业感。", "改为“头皮检测实验室+毛囊档案界面+真人服务触点”的视觉方向。", "local://cd025430a2b458c7#chunk-1"],
    ["活动机制", 68, "高参考重合", "医美破圈进行时 / 早知道大会", "活动组件较多但主线松散，缺少可沉淀用户资产的核心机制。", "将所有互动收束到“置顶档案”，让自测、问答、预约、恢复记录成为统一链路。", "local://cd025430a2b458c7#chunk-27"],
    ["医生IP", 66, "中高可参考", "丁香园明星医生计划", "董医生设定亲和但专业人格不够具体，容易沦为通用卡通医生。", "明确医生人格：毛囊侦探/发际线修复规划师，用专业栏目、诊断表和避坑话术建立信任。", "https://commercial.dxy.cn/article/745323"],
    ["情绪文案", 58, "中等可参考", "丁香医生 / PDI健康营销", "情绪表达有共鸣但偏泛化，缺少脱发决策的具体顾虑。", "围绕安全、价格、恢复期、效果预期写“先回答再种草”的问答式主文案。", "https://www.adquan.com/article/304388"],
]


def style_sheet(ws):
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="356B7D")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    widths = [16, 12, 16, 45, 32, 45, 40, 18, 18, 18]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width


wb = Workbook()
ws = wb.active
ws.title = "策划参考值评估"
ws.append(["design part", "score", "label", "finding", "reference brand", "recommendation", "evidence"])
for row in evaluation_rows:
    ws.append(row)
style_sheet(ws)

ws = wb.create_sheet("可参考案例")
ws.append(["id", "source", "search query", "case title", "brand/company", "url/local_ref", "include status", "used in scoring", "note/snippet"])
for idx, batch in enumerate(local_search, start=1):
    for j, item in enumerate(batch.get("results", []), start=1):
        ws.append([
            f"L{idx:02d}-{j:02d}",
            "Local",
            batch.get("query", ""),
            item.get("file_name", ""),
            item.get("file_name", "").split("】")[0].replace("【", ""),
            item.get("local_ref", ""),
            item.get("include_status", ""),
            "Yes" if idx <= 4 and j <= 2 else "Candidate log",
            item.get("snippet", "")[:900],
        ])
for case in web_cases:
    ws.append([case["id"], "Web", "公开网络检索", case["title"], case["brand"], case["url"], "Included", "Yes", case["note"]])
style_sheet(ws)

ws = wb.create_sheet("创意修改建议")
ws.append(["design", "score", "label", "case", "finding", "recommend", "url"])
for row in creative_rows:
    ws.append(row)
style_sheet(ws)

readme = wb.create_sheet("测试说明")
readme.append(["项目", "内容"])
readme.append(["输入文件", summary["metadata"]["source_file"]])
readme.append(["抽取方式", "原PDF为扫描图像型，文本抽取为空；本报告基于页面渲染图进行视觉读取和人工整理。"])
readme.append(["同品牌排除", "碧莲盛 / Biliansheng / BLS / 植发医院默认排除，不纳入评分。"])
readme.append(["本地案例库", "local_cases_relocated.sqlite"])
readme.append(["网络案例", "丁香医生/小红书医美相关公开资料"])
style_sheet(readme)

wb.save(REPORT)
print(REPORT)
