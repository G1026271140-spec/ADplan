#!/usr/bin/env python3
"""Append a SHIFT / ROTATE creative mechanism diagnosis sheet.

Default B-flow usage:

  python scripts/apply_creative_mechanism_diagnosis_addon.py report.xlsx

The script can infer rows from the existing `策划参考值评估` sheet. An optional JSON input
can override or supplement inference:

  python scripts/apply_creative_mechanism_diagnosis_addon.py report.xlsx --input diagnosis.json
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


SHEET_NAME = "创意机制诊断"

HEADERS = [
    "诊断对象",
    "对应主评分模块",
    "当前策划内容",
    "策划参考值",
    "SHIFT主机制",
    "SHIFT机制说明",
    "SHIFT薄弱环节",
    "ROTATE当前操作",
    "ROTATE建议操作",
    "差异化改造建议",
    "设计参考Prompt提示",
    "是否纳入主评分",
    "优先级",
    "备注",
]


@dataclass
class DiagnosisRow:
    diagnosis_object: str
    main_module: str
    current_content: str
    planning_reference_value: str
    shift_mechanism: str
    shift_explanation: str
    shift_gap: str
    rotate_current: str
    rotate_recommended: str
    differentiation_suggestion: str
    design_prompt_hint: str
    include_in_scoring: str = "No"
    priority: str = "Medium"
    notes: str = ""

    def as_row(self) -> list[str]:
        return [
            self.diagnosis_object,
            self.main_module,
            self.current_content,
            self.planning_reference_value,
            self.shift_mechanism,
            self.shift_explanation,
            self.shift_gap,
            self.rotate_current,
            self.rotate_recommended,
            self.differentiation_suggestion,
            self.design_prompt_hint,
            self.include_in_scoring,
            self.priority,
            self.notes,
        ]


def text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (list, tuple)):
        return "；".join(text(item) for item in value if text(item))
    return str(value).strip()


def compact(value: Any, limit: int = 220) -> str:
    return re.sub(r"\s+", " ", text(value)).strip()[:limit]


def norm(value: Any) -> str:
    return text(value).lower().replace(" ", "").replace("\n", "")


def score_number(value: Any) -> float | None:
    raw = text(value)
    if not raw:
        return None
    match = re.search(r"\d+(?:\.\d+)?", raw)
    if not match:
        return None
    return float(match.group(0))


def find_header(rows: list[tuple[Any, ...]]) -> tuple[int, dict[str, int]]:
    keywords = ["一级模块", "评估维度", "二级维度", "用户方案", "策划参考值", "评分", "判断标签", "差异化"]
    best_index = 0
    best_score = -1
    best_headers: dict[str, int] = {}
    for index, row in enumerate(rows[:20]):
        headers = {norm(cell): col for col, cell in enumerate(row) if text(cell)}
        joined = "|".join(headers)
        score = len(headers) + sum(3 for key in keywords if key in joined)
        if score > best_score:
            best_score = score
            best_index = index
            best_headers = headers
    return best_index, best_headers


def col(headers: dict[str, int], *groups: tuple[str, ...]) -> int | None:
    for required in groups:
        lowered = tuple(item.lower() for item in required)
        for header, index in headers.items():
            if all(item in header for item in lowered):
                return index
    return None


def row_get(row: tuple[Any, ...], index: int | None, fallback_index: int | None = None) -> str:
    if index is not None and 0 <= index < len(row):
        return text(row[index])
    if fallback_index is not None and 0 <= fallback_index < len(row):
        return text(row[fallback_index])
    return ""


def infer_shift(*parts: str) -> str:
    low = " ".join(parts).lower()
    hits: list[str] = []
    if any(k in low for k in ["打破预期", "反转", "夸张", "悖论", "视错觉", "荒诞", "震撼", "surprise", "shock"]):
        hits.append("Surprise")
    if any(k in low for k in ["跨界", "联名", "混合", "组合", "重组", "类比", "隐喻", "戏仿", "并置", "hybrid"]):
        hits.append("Hybrid")
    if any(k in low for k in ["互动", "参与", "游戏", "任务", "打卡", "挑战", "故事", "代入", "沉浸", "ugc", "immersion"]):
        hits.append("Immersion")
    if any(k in low for k in ["重构", "重新定义", "改变认知", "框架", "洞察", "问题意识", "reframe"]):
        hits.append("Frame Shift")
    if any(k in low for k in ["产品", "品牌", "使用场景", "用途", "转化", "资产", "沉淀", "transformation"]):
        hits.append("Transformation")
    if not hits:
        hits = ["Hybrid", "Frame Shift"]
    ordered = [item for item in ["Surprise", "Hybrid", "Immersion", "Frame Shift", "Transformation"] if item in hits]
    return " + ".join(ordered)


def infer_shift_gap(shift: str, module: str, content: str) -> str:
    missing: list[str] = []
    if "Frame Shift" not in shift:
        missing.append("Frame Shift")
    if "Transformation" not in shift:
        missing.append("Transformation")
    if "Immersion" not in shift and any(k in (module + content) for k in ["活动", "机制", "参与", "互动"]):
        missing.append("Immersion")
    if not missing:
        return "机制较完整，重点检查是否与市场案例表达过近。"
    return " / ".join(dict.fromkeys(missing)) + "不足，需要通过差异化改造补强。"


def infer_rotate(*parts: str, default: str = "Opposite 颠倒") -> str:
    low = " ".join(parts).lower()
    mapping = [
        ("Replace 替换", ["替换", "替代", "换成", "replace"]),
        ("Opposite 颠倒", ["颠倒", "反转", "逆向", "反向", "opposite", "reverse"]),
        ("Twist 扭曲", ["扭曲", "夸张", "悖论", "荒诞", "视错觉", "twist", "surreal"]),
        ("Add 添加", ["添加", "增加", "叠加", "累加", "重复", "add"]),
        ("Take away 剥离", ["剥离", "去掉", "省略", "留白", "无字", "take away", "omission"]),
        ("Exchange 交换", ["交换", "互换", "调换", "角色互换", "exchange", "swap"]),
    ]
    for label, keys in mapping:
        if any(k in low for k in keys):
            return label
    return default


def recommend_rotate(current_rotate: str, shift_gap: str, score: float | None, module: str) -> str:
    if "Frame Shift" in shift_gap:
        return "Opposite 颠倒"
    if "Transformation" in shift_gap:
        return "Replace 替换"
    if "Immersion" in shift_gap:
        return "Exchange 交换"
    if score is not None and score >= 61 and current_rotate.startswith("Add"):
        return "Take away 剥离"
    if "视觉" in module:
        return "Take away 剥离"
    return "Exchange 交换"


def priority(score: float | None, label: str) -> str:
    if score is not None and score >= 61:
        return "High"
    if any(k in label for k in ["高", "需差异化", "High"]):
        return "High"
    if score is not None and score >= 41:
        return "Medium"
    return "Low"


def make_row(
    diagnosis_object: str,
    module: str,
    content: str,
    score_text: str,
    label: str,
    reference_point: str,
    suggestion: str,
    shift_override: str = "",
    rotate_override: str = "",
    include_in_scoring: str = "No",
    notes: str = "",
) -> DiagnosisRow:
    score = score_number(score_text)
    shift = shift_override or infer_shift(module, content, reference_point, suggestion, label)
    gap = infer_shift_gap(shift, module, content + reference_point + suggestion)
    current_rotate = infer_rotate(content, reference_point, label, default="Add 添加")
    rotate = rotate_override or recommend_rotate(current_rotate, gap, score, module)
    if not suggestion:
        suggestion = "围绕品牌自有资产重构概念、互动动作和表达符号，避免只复用参考案例的机制或视觉外壳。"
    prompt_hint = (
        f"SHIFT目标：{shift}；ROTATE操作：{rotate}。"
        "用该操作重构视觉/互动逻辑，不复制参考案例的logo、口号、角色、版式、空间动线或活动机制。"
    )
    explanation = (
        f"当前内容主要通过 {shift} 成立；"
        "需判断这些机制是否已转化为品牌/产品自有表达，而不是停留在通用营销套路。"
    )
    return DiagnosisRow(
        diagnosis_object=diagnosis_object or module or "整体创意",
        main_module=module or "整体创意",
        current_content=compact(content or reference_point, 260),
        planning_reference_value=score_text,
        shift_mechanism=shift,
        shift_explanation=explanation,
        shift_gap=gap,
        rotate_current=current_rotate,
        rotate_recommended=rotate,
        differentiation_suggestion=compact(suggestion, 320),
        design_prompt_hint=prompt_hint,
        include_in_scoring=include_in_scoring,
        priority=priority(score, label),
        notes=notes or "B流程专项Add-on；默认不改变主评分。",
    )


def rows_from_input(path: Path) -> list[DiagnosisRow]:
    data = json.loads(path.read_text(encoding="utf-8"))
    items = data if isinstance(data, list) else data.get("items", [])
    rows: list[DiagnosisRow] = []
    for item in items:
        if not isinstance(item, dict):
            continue
        rows.append(
            make_row(
                diagnosis_object=text(item.get("diagnosis_object") or item.get("诊断对象")),
                module=text(item.get("main_module") or item.get("对应主评分模块") or "整体创意"),
                content=text(item.get("current_content") or item.get("当前策划内容")),
                score_text=text(item.get("planning_reference_value") or item.get("策划参考值")),
                label=text(item.get("label") or item.get("判断标签")),
                reference_point=text(item.get("reference_point") or item.get("参考接近点")),
                suggestion=text(item.get("suggestion") or item.get("差异化改造建议") or item.get("建议改法")),
                shift_override=text(item.get("shift_mechanism") or item.get("SHIFT主机制")),
                rotate_override=text(item.get("rotate_recommended") or item.get("ROTATE建议操作")),
                include_in_scoring="Yes" if str(item.get("include_in_scoring", "")).lower() in {"yes", "true", "1", "是"} else "No",
                notes=text(item.get("notes") or item.get("备注")),
            )
        )
    return rows


def rows_from_report(report_xlsx: Path) -> list[DiagnosisRow]:
    wb = load_workbook(report_xlsx, data_only=True, read_only=True)
    sheet_name = "策划参考值评估" if "策划参考值评估" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]
    raw_rows = list(ws.iter_rows(values_only=True))
    if not raw_rows:
        return []
    header_index, headers = find_header(raw_rows)

    module_col = col(headers, ("一级模块",), ("评估维度",), ("模块",))
    dimension_col = col(headers, ("二级维度",), ("维度",))
    content_col = col(headers, ("用户方案",), ("提取内容",), ("核心发现",), ("内容",))
    source_col = col(headers, ("参考接近",), ("重合点",), ("可参考案例",), ("来源",))
    score_col = col(headers, ("策划参考值",), ("评分",), ("score",))
    label_col = col(headers, ("判断标签",), ("标签",))
    suggestion_col = col(headers, ("差异化",), ("下一步",), ("修订",), ("建议",))
    shift_col = col(headers, ("shift",), ("创意机制",), ("机制说明",))
    rotate_col = col(headers, ("rotate",), ("建议操作",), ("改造路线",))

    rows: list[DiagnosisRow] = []
    fallback_rows: list[DiagnosisRow] = []
    for raw in raw_rows[header_index + 1 :]:
        if not any(text(cell) for cell in raw):
            continue
        module = row_get(raw, module_col, 0)
        dimension = row_get(raw, dimension_col, 1)
        content = row_get(raw, content_col, 2)
        reference_point = row_get(raw, source_col, 4)
        score_text = row_get(raw, score_col, 5)
        label = row_get(raw, label_col, 8)
        suggestion = row_get(raw, suggestion_col, 9)
        if not module and not dimension and not content:
            continue
        diagnosis_object = " / ".join(part for part in [module, dimension] if part) or compact(content, 30)
        row = make_row(
            diagnosis_object=diagnosis_object,
            module=module or "整体创意",
            content=content,
            score_text=score_text,
            label=label,
            reference_point=reference_point,
            suggestion=suggestion,
            shift_override=row_get(raw, shift_col),
            rotate_override=row_get(raw, rotate_col),
        )
        if "整体创意" in (module + dimension + content):
            rows.append(row)
        else:
            fallback_rows.append(row)

    if rows:
        rows.extend(fallback_rows[:4])
    else:
        rows = fallback_rows[:6]
    return rows


def style_title(ws: Any, last_col: int) -> None:
    last = get_column_letter(last_col)
    ws.merge_cells(f"A1:{last}1")
    ws["A1"] = "创意机制诊断 - SHIFT × ROTATE 专项 Add-on"
    ws["A1"].font = Font(name="Microsoft YaHei", bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws.merge_cells(f"A2:{last}2")
    ws["A2"] = "SHIFT用于解释整体创意评分机制；ROTATE用于给出差异化改造与设计参考图Prompt方向。默认不改变主评分。"
    ws["A2"].font = Font(name="Microsoft YaHei", color="1F4E78")
    ws["A2"].fill = PatternFill("solid", fgColor="D9EAF7")
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 36


def style_sheet(ws: Any) -> None:
    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False
    for col_index, header in enumerate(HEADERS, 1):
        cell = ws.cell(row=4, column=col_index, value=header)
        cell.font = Font(name="Microsoft YaHei", bold=True, color="17365D")
        cell.fill = PatternFill("solid", fgColor="E2F0D9")
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    thin = Side(style="thin", color="D9E2F3")
    for row in ws.iter_rows():
        for cell in row:
            current = cell.font
            cell.font = Font(name="Microsoft YaHei", size=10, bold=current.bold, color=current.color)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    ref = f"A4:{get_column_letter(len(HEADERS))}{max(ws.max_row, 5)}"
    ws.auto_filter.ref = ref
    table = Table(displayName="CreativeMechanismDiagnosis", ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)
    for column in ws.columns:
        width = 10
        for cell in column:
            width = max(width, min(64, len(str(cell.value or "")) + 2))
        ws.column_dimensions[get_column_letter(column[0].column)].width = width


def write_sheet(wb: Workbook, rows: list[DiagnosisRow], replace: bool) -> Any:
    if SHEET_NAME in wb.sheetnames:
        if replace:
            del wb[SHEET_NAME]
        else:
            raise ValueError(f"Workbook already contains {SHEET_NAME}; use --replace.")
    ws = wb.create_sheet(SHEET_NAME)
    style_title(ws, len(HEADERS))
    ws.append([])
    ws.append(HEADERS)
    for row in rows:
        ws.append(row.as_row())
    if not rows:
        ws.append(make_row("整体创意", "整体创意", "", "", "", "", "").as_row())
    style_sheet(ws)
    return ws


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Append or build the SHIFT/ROTATE creative mechanism diagnosis Add-on.")
    parser.add_argument("report_xlsx", nargs="?", help="Existing AdPlan Auditor workbook.")
    parser.add_argument("--input", "-i", help="Optional JSON rows. If omitted, infer rows from 策划参考值评估.")
    parser.add_argument("--out", "-o", help="Output workbook path. Defaults to overwriting report_xlsx.")
    parser.add_argument("--output-dir", help="Build a standalone workbook in this folder when no report workbook is supplied.")
    parser.add_argument("--replace", action="store_true", default=True)
    parser.add_argument("--no-replace", dest="replace", action="store_false")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if not args.report_xlsx and not args.output_dir:
        print("Provide report_xlsx or --output-dir.", flush=True)
        return 2

    input_rows = rows_from_input(Path(args.input).expanduser().resolve()) if args.input else None

    if args.report_xlsx:
        report = Path(args.report_xlsx).expanduser().resolve()
        if not report.is_file():
            print(f"Report workbook not found: {report}")
            return 2
        output = Path(args.out).expanduser().resolve() if args.out else report
        if output != report:
            output.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(report, output)
        rows = input_rows if input_rows is not None else rows_from_report(report)
        wb = load_workbook(output)
        write_sheet(wb, rows, replace=args.replace)
        wb.save(output)
        manifest_path = output.with_name(output.stem + "_creative_mechanism_diagnosis_manifest.json")
        manifest_path.write_text(
            json.dumps(
                {
                    "ok": True,
                    "output": str(output),
                    "sheet": SHEET_NAME,
                    "rows": len(rows),
                    "main_score_changed": any(row.include_in_scoring == "Yes" for row in rows),
                    "items": [asdict(row) for row in rows],
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
        print(json.dumps({"ok": True, "output": str(output), "sheet": SHEET_NAME, "rows": len(rows), "manifest": str(manifest_path)}, ensure_ascii=False, indent=2))
        return 0

    out_dir = Path(args.output_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    rows = input_rows or [make_row("整体创意", "整体创意", "", "", "", "", "")]
    workbook_path = out_dir / "creative_mechanism_diagnosis.xlsx"
    wb = Workbook()
    default_sheet = wb.active
    default_sheet.title = "_remove"
    write_sheet(wb, rows, replace=True)
    del wb["_remove"]
    wb.save(workbook_path)
    print(json.dumps({"ok": True, "output": str(workbook_path), "sheet": SHEET_NAME, "rows": len(rows)}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
