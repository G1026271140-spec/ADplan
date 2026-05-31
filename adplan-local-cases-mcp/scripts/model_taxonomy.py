#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import re
import sqlite3
import time
from typing import Dict, Iterable, List, Tuple


SHIFT_DIMENSIONS = [
    {
        "id": "S",
        "label": "Surprise 打破预期",
        "short": "打破预期",
        "english": "Surprise",
        "description": "让人停下来：异常、冲突、震撼、超现实、字面化反常。",
        "guide": [
            "来自《SHIFT广告创意飞轮模型》：让人停下来的创意，异常比正常更容易被记住。",
            "夸张 exaggeration：放大感知。",
            "悖论与视错觉 paradoxes and optical illusions：制造认知冲突。",
            "挑衅与震撼 provocation and shock tactics：刺激情绪。",
            "荒诞、超现实、离奇 absurd / surreal / bizarre：形成超现实冲击。",
            "所言即所见 take it literally：把语言字面化，制造反常。",
            "冲破束缚 break out of the frame：打破物理或认知边界。",
        ],
        "keywords": [
            "打破预期", "惊喜", "反常", "异常", "夸张", "放大", "悖论", "视错觉", "冲突",
            "挑衅", "震撼", "荒诞", "离奇", "古怪", "超现实", "所言即所见", "字面化",
            "冲破束缚", "破框", "出圈", "爆点", "反差", "颠覆", "猎奇",
        ],
    },
    {
        "id": "H",
        "label": "Hybrid 元素重组",
        "short": "元素重组",
        "english": "Hybrid",
        "description": "把不相关事物连接起来：混合、并置、重复、戏仿、隐喻、类比。",
        "guide": [
            "来自《SHIFT广告创意飞轮模型》：新奇常来自不相关事物的连接。",
            "混合与匹配 mixing and matching：异质元素组合。",
            "比较性并置 compare and contrast：强化差异性。",
            "重复与累积 repetition and accumulation：强化同质性。",
            "恶搞与戏仿 spoofs and parodies：跨文化重组。",
            "隐喻与类比 metaphor and analogy：跨领域映射。",
        ],
        "keywords": [
            "混合", "匹配", "跨界", "联名", "并置", "比较", "对比", "重复", "累积", "叠加",
            "恶搞", "戏仿", "模仿", "隐喻", "类比", "融合", "组合", "重组", "共创", "碰撞",
        ],
    },
    {
        "id": "I",
        "label": "Immersion 沉浸参与",
        "short": "沉浸参与",
        "english": "Immersion",
        "description": "让广告被参与：互动游戏、故事、时间、视角、另类媒体和环境互动。",
        "guide": [
            "来自《SHIFT广告创意飞轮模型》：广告需要被参与，参与越强，记忆越深。",
            "互动游戏 come and play：让用户参与。",
            "讲故事 telling story：营造情境。",
            "时间游戏 playing with time：穿越时间。",
            "视角转换 a change of perspective：让主体代入。",
            "另类媒体 alternative media：形成环境互动。",
        ],
        "keywords": [
            "参与", "互动", "游戏", "玩法", "挑战", "打卡", "任务", "体验", "沉浸", "故事",
            "叙事", "剧情", "时间", "穿越", "视角", "代入", "第一人称", "场景", "装置",
            "快闪", "线下", "UGC", "共创", "用户参与", "互动媒体",
        ],
    },
    {
        "id": "F",
        "label": "Frame Shift 框架重构",
        "short": "框架重构",
        "english": "Frame Shift",
        "description": "改变理解世界的方式：逆转、省略暗示、双关多义、重建框架、符号编码。",
        "guide": [
            "来自《SHIFT广告创意飞轮模型》：最高级的创意都在改变理解世界的方式。",
            "彻底逆转 turn it right around：反向认知。",
            "省略与暗示 omission and suggestion：留白想象。",
            "双关/多义 double meanings：多维解释。",
            "重建框架 reframing：改变认知结构。",
            "符号与标志 symbols and signs：进行文化意义编码。",
        ],
        "keywords": [
            "框架", "重构", "逆转", "反转", "省略", "暗示", "留白", "双关", "多义",
            "重新理解", "重新定义", "认知", "洞察", "符号", "标志", "文化意义", "意义编码",
            "换个角度", "观念", "价值主张",
        ],
    },
    {
        "id": "T",
        "label": "Transformation 产品转化",
        "short": "产品转化",
        "english": "Transformation",
        "description": "回到产品和品牌：改变产品、新用途、无字表达、文字游戏、文案赋义。",
        "guide": [
            "来自《SHIFT广告创意飞轮模型》：创意最终要回到重新定义产品和品牌上。",
            "改变产品 change the products：产品再定义。",
            "新的用途 alternative use：使用场景再定义。",
            "无字表达 without words：纯视觉表达。",
            "文字游戏 play with words：语言巧妙化。",
            "语言的力量 in the beginning of the word：用文案赋予意义。",
        ],
        "keywords": [
            "产品", "品牌", "重新定义", "改变产品", "新用途", "使用场景", "场景再定义",
            "无字", "纯视觉", "视觉表达", "文字游戏", "文案", "slogan", "口号", "命名",
            "卖点", "功能", "利益点", "品类", "产品力",
        ],
    },
]


ROTATE_DIMENSIONS = [
    {
        "id": "R",
        "label": "Replace 替换",
        "short": "替换",
        "english": "Replace",
        "description": "替换元素、混合配合，为产品找到新的用武之地。",
        "guide": ["来自《ROTATE模型》：替换对应混合与配合、为产品找到新的用武之地。"],
        "keywords": ["替换", "置换", "代替", "换成", "混合", "配合", "新用途", "新场景", "迁移", "借用", "跨界"],
    },
    {
        "id": "O",
        "label": "Opposite 颠倒",
        "short": "颠倒",
        "english": "Opposite",
        "description": "逆向思维、时间游戏、改变视角。",
        "guide": ["来自《ROTATE模型》：颠倒对应逆向思维、时间游戏、改变视角。"],
        "keywords": ["颠倒", "反向", "逆向", "反转", "时间游戏", "穿越", "倒叙", "改变视角", "换位", "对立"],
    },
    {
        "id": "T1",
        "label": "Twist 扭曲",
        "short": "扭曲",
        "english": "Twist",
        "description": "夸张、悖论、视错觉、荒诞离奇。",
        "guide": ["来自《ROTATE模型》：扭曲对应夸张、悖论与视错觉、荒诞离奇。"],
        "keywords": ["扭曲", "夸张", "悖论", "视错觉", "错觉", "荒诞", "离奇", "古怪", "超现实", "变形", "反常"],
    },
    {
        "id": "A",
        "label": "Add 添加",
        "short": "添加",
        "english": "Add",
        "description": "重复、累加、混合与配合。",
        "guide": ["来自《ROTATE模型》：添加对应重复与累加、混合与配合。"],
        "keywords": ["添加", "增加", "叠加", "累加", "重复", "组合", "混合", "放大", "强化", "加码"],
    },
    {
        "id": "T2",
        "label": "Take away 剥离",
        "short": "剥离",
        "english": "Take away",
        "description": "省略、建议、不着一字、以少胜多。",
        "guide": ["来自《ROTATE模型》：剥离对应省略与建议、不着一字。"],
        "keywords": ["剥离", "去掉", "减少", "省略", "暗示", "留白", "无字", "极简", "隐藏", "悬念", "不着一字"],
    },
    {
        "id": "E",
        "label": "Exchange 交换",
        "short": "交换",
        "english": "Exchange",
        "description": "解构重组、滑稽模仿、符号与标志。",
        "guide": ["来自《ROTATE模型》：交换对应解构重组、滑稽模仿、符号与标志。"],
        "keywords": ["交换", "互换", "解构", "重组", "模仿", "戏仿", "恶搞", "符号", "标志", "角色互换", "身份交换"],
    },
]


CONTEXT_DIMENSIONS = [
    {
        "id": "media",
        "label": "媒体/视觉环境",
        "short": "媒体",
        "english": "Media",
        "description": "通过视觉媒体、空间媒介、另类媒体或装置让创意落地。",
        "guide": [
            "来自《ROTATE模型》环境要素环：媒体是创意落地/执行的背景之一。",
            "同样的创意操作可以通过视觉媒体、空间媒介、另类媒体或装置呈现，最终结果会随媒介环境而变化。",
        ],
        "keywords": ["媒体", "视觉", "海报", "视频", "短视频", "直播", "户外", "装置", "大屏", "快闪", "线下", "场景", "媒介"],
    },
    {
        "id": "language",
        "label": "语言/文案环境",
        "short": "语言",
        "english": "Language",
        "description": "通过文字、双关、命名、口号、文案结构完成创意表达。",
        "guide": [
            "来自《ROTATE模型》环境要素环：语言是创意落地/执行的背景之一。",
            "通过文字、双关、命名、口号、标题和文案结构，让操作动作转化成可传播的表达。",
        ],
        "keywords": ["语言", "文字", "文案", "双关", "多义", "口号", "slogan", "命名", "标语", "金句", "话题", "标题"],
    },
    {
        "id": "game",
        "label": "游戏/参与环境",
        "short": "游戏",
        "english": "Game",
        "description": "通过互动、任务、挑战、玩法、积分和用户参与完成创意。",
        "guide": [
            "来自《ROTATE模型》环境要素环：游戏是创意落地/执行的背景之一。",
            "同一个操作可以让受众通过互动、任务、挑战和玩法亲身体验，从而获得不同的广告呈现效果。",
        ],
        "keywords": ["游戏", "互动", "玩法", "任务", "挑战", "打卡", "积分", "抽奖", "参与", "活动机制", "闯关", "收集"],
    },
]


TAXONOMIES = {
    "SHIFT": SHIFT_DIMENSIONS,
    "ROTATE": ROTATE_DIMENSIONS,
    "CONTEXT": CONTEXT_DIMENSIONS,
}


def init_taxonomy_tables(conn: sqlite3.Connection) -> None:
    conn.executescript(
        """
CREATE TABLE IF NOT EXISTS model_dimensions(
  model TEXT NOT NULL,
  dimension_id TEXT NOT NULL,
  label TEXT NOT NULL,
  short_label TEXT NOT NULL,
  description TEXT NOT NULL,
  keywords_json TEXT NOT NULL,
  PRIMARY KEY(model, dimension_id)
);
CREATE TABLE IF NOT EXISTS file_model_scores(
  file_id TEXT NOT NULL,
  model TEXT NOT NULL,
  dimension_id TEXT NOT NULL,
  score REAL NOT NULL,
  evidence_terms TEXT NOT NULL,
  evidence_snippet TEXT NOT NULL,
  updated_at REAL NOT NULL,
  PRIMARY KEY(file_id, model, dimension_id)
);
CREATE INDEX IF NOT EXISTS idx_file_model_scores_lookup
  ON file_model_scores(model, dimension_id, score DESC);
CREATE TABLE IF NOT EXISTS file_model_summary(
  file_id TEXT PRIMARY KEY,
  primary_shift TEXT,
  primary_rotate TEXT,
  primary_context TEXT,
  shift_scores_json TEXT NOT NULL,
  rotate_scores_json TEXT NOT NULL,
  context_scores_json TEXT NOT NULL,
  updated_at REAL NOT NULL
);
"""
    )
    for model, dims in TAXONOMIES.items():
        for d in dims:
            conn.execute(
                """
INSERT INTO model_dimensions(model, dimension_id, label, short_label, description, keywords_json)
VALUES(?,?,?,?,?,?)
ON CONFLICT(model, dimension_id) DO UPDATE SET
  label=excluded.label,
  short_label=excluded.short_label,
  description=excluded.description,
  keywords_json=excluded.keywords_json
""",
                (
                    model,
                    d["id"],
                    d["label"],
                    d["short"],
                    d["description"],
                    json.dumps(d["keywords"], ensure_ascii=False),
                ),
            )


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def collect_file_text(conn: sqlite3.Connection, file_id: str, max_chars: int = 80000) -> str:
    frow = conn.execute("SELECT file_name, file_path, file_type FROM files WHERE file_id=?", (file_id,)).fetchone()
    meta = ""
    if frow:
        meta = "\n".join(
            [
                frow["file_name"] if isinstance(frow, sqlite3.Row) else frow[0],
                frow["file_path"] if isinstance(frow, sqlite3.Row) else frow[1],
                frow["file_type"] if isinstance(frow, sqlite3.Row) else frow[2],
            ]
        )
    rows = conn.execute(
        "SELECT text FROM chunks WHERE file_id=? ORDER BY chunk_id LIMIT 80", (file_id,)
    ).fetchall()
    text = "\n".join(row["text"] if isinstance(row, sqlite3.Row) else row[0] for row in rows)
    return normalize_text(meta + "\n" + text)[:max_chars]


def score_dimension(text: str, keywords: Iterable[str]) -> Tuple[float, List[str], str]:
    low = text.lower()
    hits: List[str] = []
    total = 0
    first_pos = None
    for kw in keywords:
        term = kw.lower()
        count = low.count(term)
        if count:
            hits.append(kw)
            total += count
            pos = low.find(term)
            if first_pos is None or pos < first_pos:
                first_pos = pos
    if not total:
        return 0.0, [], ""
    unique_bonus = len(hits) * 1.8
    density_bonus = min(total, 16) * 0.7
    score = round(unique_bonus + density_bonus, 2)
    start = max(0, (first_pos or 0) - 90)
    end = min(len(text), start + 260)
    snippet = text[start:end].strip()
    if start:
        snippet = "..." + snippet
    if end < len(text):
        snippet += "..."
    return score, hits[:8], snippet


def classify_file(conn: sqlite3.Connection, file_id: str) -> None:
    text = collect_file_text(conn, file_id)
    now = time.time()
    summaries: Dict[str, Dict[str, float]] = {}
    primaries: Dict[str, str] = {}
    for model, dims in TAXONOMIES.items():
        summaries[model] = {}
        best_id = ""
        best_score = 0.0
        for d in dims:
            score, hits, snippet = score_dimension(text, d["keywords"])
            summaries[model][d["id"]] = score
            conn.execute(
                """
INSERT INTO file_model_scores(file_id, model, dimension_id, score, evidence_terms, evidence_snippet, updated_at)
VALUES(?,?,?,?,?,?,?)
ON CONFLICT(file_id, model, dimension_id) DO UPDATE SET
  score=excluded.score,
  evidence_terms=excluded.evidence_terms,
  evidence_snippet=excluded.evidence_snippet,
  updated_at=excluded.updated_at
""",
                (file_id, model, d["id"], score, "、".join(hits), snippet, now),
            )
            if score > best_score:
                best_id = d["id"]
                best_score = score
        positive_ids = [dim_id for dim_id, value in summaries[model].items() if value > 0]
        if len(positive_ids) < 3:
            for dim_id, score in fallback_dimensions(model, text):
                if len([x for x, value in summaries[model].items() if value > 0]) >= 3:
                    break
                if summaries[model].get(dim_id, 0) > 0:
                    continue
                summaries[model][dim_id] = score
                if score > best_score:
                    best_id = dim_id
                    best_score = score
                conn.execute(
                    """
INSERT INTO file_model_scores(file_id, model, dimension_id, score, evidence_terms, evidence_snippet, updated_at)
VALUES(?,?,?,?,?,?,?)
ON CONFLICT(file_id, model, dimension_id) DO UPDATE SET
  score=excluded.score,
  evidence_terms=excluded.evidence_terms,
  evidence_snippet=excluded.evidence_snippet,
  updated_at=excluded.updated_at
""",
                    (file_id, model, dim_id, score, "文件名/类型补评分", text[:260], now),
                )
        if best_score <= 0:
            fallback = fallback_dimension(model, text)
            best_id = fallback[0]
            best_score = fallback[1]
            conn.execute(
                """
INSERT INTO file_model_scores(file_id, model, dimension_id, score, evidence_terms, evidence_snippet, updated_at)
VALUES(?,?,?,?,?,?,?)
ON CONFLICT(file_id, model, dimension_id) DO UPDATE SET
  score=excluded.score,
  evidence_terms=excluded.evidence_terms,
  evidence_snippet=excluded.evidence_snippet,
  updated_at=excluded.updated_at
""",
                (file_id, model, best_id, best_score, "文件名/类型补评分", text[:260], now),
            )
        primaries[model] = best_id if best_score > 0 else ""
    conn.execute(
        """
INSERT INTO file_model_summary(
  file_id, primary_shift, primary_rotate, primary_context,
  shift_scores_json, rotate_scores_json, context_scores_json, updated_at
)
VALUES(?,?,?,?,?,?,?,?)
ON CONFLICT(file_id) DO UPDATE SET
  primary_shift=excluded.primary_shift,
  primary_rotate=excluded.primary_rotate,
  primary_context=excluded.primary_context,
  shift_scores_json=excluded.shift_scores_json,
  rotate_scores_json=excluded.rotate_scores_json,
  context_scores_json=excluded.context_scores_json,
  updated_at=excluded.updated_at
""",
        (
            file_id,
            primaries["SHIFT"],
            primaries["ROTATE"],
            primaries["CONTEXT"],
            json.dumps(summaries["SHIFT"], ensure_ascii=False),
            json.dumps(summaries["ROTATE"], ensure_ascii=False),
            json.dumps(summaries["CONTEXT"], ensure_ascii=False),
            now,
        ),
    )


def classify_all_files(conn: sqlite3.Connection) -> int:
    init_taxonomy_tables(conn)
    rows = conn.execute("SELECT file_id FROM files ORDER BY file_name").fetchall()
    for row in rows:
        classify_file(conn, row["file_id"] if isinstance(row, sqlite3.Row) else row[0])
    return len(rows)


def fallback_dimension(model: str, text: str) -> Tuple[str, float]:
    return fallback_dimensions(model, text)[0]


def fallback_dimensions(model: str, text: str) -> List[Tuple[str, float]]:
    low = (text or "").lower()
    if model == "SHIFT":
        if any(k in low for k in ["ip", "明星", "联名", "跨界", "共创", "整合"]):
            return [("H", 3.2), ("I", 1.8), ("T", 1.4)]
        if any(k in low for k in ["互动", "活动", "体验", "快闪", "直播", "游戏", "玩法"]):
            return [("I", 3.2), ("H", 1.8), ("T", 1.4)]
        if any(k in low for k in ["品牌", "产品", "招商", "方案", "营销", "策划"]):
            return [("T", 2.8), ("H", 1.6), ("I", 1.2)]
        return [("F", 1.8), ("T", 1.2), ("H", 0.9)]
    if model == "ROTATE":
        if any(k in low for k in ["联名", "跨界", "共创", "组合", "整合"]):
            return [("E", 2.6), ("A", 1.5), ("R", 1.1)]
        if any(k in low for k in ["反转", "逆向", "颠倒", "倒叙"]):
            return [("O", 2.6), ("T1", 1.4), ("R", 1.0)]
        if any(k in low for k in ["新增", "升级", "叠加", "矩阵", "系列", "整合"]):
            return [("A", 2.4), ("E", 1.3), ("R", 1.0)]
        if any(k in low for k in ["场景", "迁移", "替换", "新用途"]):
            return [("R", 2.2), ("A", 1.2), ("E", 0.9)]
        return [("A", 1.6), ("R", 1.0), ("E", 0.8)]
    if any(k in low for k in ["文案", "话题", "标题", "slogan", "口号", "命名"]):
        return [("language", 2.2), ("media", 1.4), ("game", 0.8)]
    if any(k in low for k in ["互动", "玩法", "游戏", "任务", "挑战", "活动"]):
        return [("game", 2.2), ("media", 1.4), ("language", 0.8)]
    return [("media", 1.8), ("language", 1.0), ("game", 0.7)]
