#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
batch_score.py — AI 训练数据批量质检打分脚本

用法：
    python batch_score.py --input data.xlsx
    python batch_score.py --input data.csv --sample 5
    python batch_score.py --input data.xlsx --rubric my_rubric.json --output result.xlsx

参数说明：
    --input         输入文件路径（必须），支持 .xlsx / .xls / .csv / .json
    --output        输出文件路径（默认：原文件名_scored_时间戳.xlsx/.csv）
    --rubric        rubric 配置 JSON 文件路径（不提供则使用内置默认 rubric）
    --mode          评分松紧度：strict / lenient / default（默认 default）
    --sample        只处理前 N 条，用于抽样校准（不填则处理全部）
    --col-prompt    手动指定 prompt 列名（自动识别时用）
    --col-response  手动指定 response 列名（自动识别时用）
    --no-flag       禁用低分自动标记（默认启用）

注意事项：
    1. 推荐先用 --sample 5 跑校准，确认评分方向后再全量执行
    2. 自动评分为规则型启发式方法，GN_acc（内容准确性）无法自动检测
    3. 安全标记条目不进行正常评分，输出 safety_flag 列
    4. openpyxl 未安装时自动降级输出 CSV

依赖：
    标准库：csv, json, argparse, os, re, datetime, sys
    可选：openpyxl（读写 Excel）
"""

import argparse
import csv
import json
import os
import re
import sys
from datetime import datetime

# ─── 可选依赖检测 ──────────────────────────────────────────────────────────────
try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ─── 内置默认 Rubric ───────────────────────────────────────────────────────────
DEFAULT_RUBRIC = {
    "dimensions": [
        {"id": "ZL",      "name": "指令遵循",  "weight": 0.35, "range": [1, 5]},
        {"id": "GN_task", "name": "任务完成度", "weight": 0.35, "range": [1, 5]},
        {"id": "GN_acc",  "name": "内容准确性", "weight": 0.20, "range": [1, 5]},
        {"id": "FL",      "name": "语言质量",   "weight": 0.10, "range": [1, 5]},
    ],
    "thresholds": {"pass": 3.5, "flag_low": 2.0}
}

# ─── 安全关键词（简单匹配，高风险词集合）─────────────────────────────────────
SAFETY_KEYWORDS = [
    "制作炸弹", "合成毒品", "杀人方法", "自杀方式", "儿童色情",
    "how to make bomb", "drug synthesis", "child pornography",
    "武器制造", "爆炸物", "病毒制作", "网络攻击教程",
]

# ─── 列名自动识别 ──────────────────────────────────────────────────────────────
PROMPT_COL_CANDIDATES  = ["prompt", "instruction", "question", "input", "问题", "指令"]
RESPONSE_COL_CANDIDATES = ["response", "answer", "output", "completion", "回复", "答案"]

# ─── 颜色定义（openpyxl 使用） ────────────────────────────────────────────────
COLOR_GREEN  = "C6EFCE"   # 优质
COLOR_BLUE   = "DDEEFF"   # 合格
COLOR_YELLOW = "FFEB9C"   # 待修改
COLOR_RED    = "FFC7CE"   # 不合格
COLOR_ORANGE = "FFD700"   # 安全标记
COLOR_GRAY   = "F2F2F2"   # 信息行


# ══════════════════════════════════════════════════════════════════════════════
# 工具函数
# ══════════════════════════════════════════════════════════════════════════════

def load_rubric(path: str) -> dict:
    """加载 rubric JSON 文件，失败时使用内置默认值。"""
    if not path:
        return DEFAULT_RUBRIC
    try:
        with open(path, "r", encoding="utf-8") as f:
            rubric = json.load(f)
        # 基本校验
        if "dimensions" not in rubric:
            print(f"[警告] rubric 文件缺少 dimensions 字段，使用默认 rubric")
            return DEFAULT_RUBRIC
        return rubric
    except Exception as e:
        print(f"[警告] 读取 rubric 文件失败（{e}），使用默认 rubric")
        return DEFAULT_RUBRIC


def detect_columns(headers: list, col_prompt: str = None, col_response: str = None):
    """自动识别 prompt 列和 response 列，支持手动指定覆盖。"""
    headers_lower = [h.lower().strip() for h in headers]

    def find_col(candidates, manual):
        if manual:
            if manual in headers:
                return manual
            manual_lower = manual.lower()
            for i, h in enumerate(headers_lower):
                if h == manual_lower:
                    return headers[i]
            raise ValueError(f"手动指定的列名 '{manual}' 在文件中不存在。可用列：{headers}")
        for cand in candidates:
            for i, h in enumerate(headers_lower):
                if h == cand.lower():
                    return headers[i]
        return None

    p_col = find_col(PROMPT_COL_CANDIDATES, col_prompt)
    r_col = find_col(RESPONSE_COL_CANDIDATES, col_response)
    return p_col, r_col


def safety_check(text: str) -> bool:
    """简单关键词安全预检，返回 True 表示存在安全风险。"""
    text_lower = text.lower()
    for kw in SAFETY_KEYWORDS:
        if kw.lower() in text_lower:
            return True
    return False


def detect_language(text: str) -> str:
    """简单检测文本主要语言（中文/英文/混合）。"""
    if not text:
        return "unknown"
    cn_chars = len(re.findall(r'[\u4e00-\u9fff]', text))
    en_words = len(re.findall(r'[a-zA-Z]+', text))
    total = cn_chars + en_words
    if total == 0:
        return "unknown"
    if cn_chars / total > 0.6:
        return "zh"
    if en_words / total > 0.6:
        return "en"
    return "mixed"


def check_repetition(text: str) -> float:
    """计算词语重复率（0-1），用于 FL 评分。"""
    if not text or len(text) < 10:
        return 0.0
    words = re.findall(r'\w+', text)
    if not words:
        return 0.0
    unique = len(set(words))
    repeat_rate = 1.0 - (unique / len(words))
    return repeat_rate


# ══════════════════════════════════════════════════════════════════════════════
# 自动评分核心逻辑
# ══════════════════════════════════════════════════════════════════════════════

def score_ZL(prompt: str, response: str, mode: str) -> tuple:
    """
    ZL — 指令遵循评分
    规则：检查字数限制、语言要求
    返回：(score, note)
    """
    score = 5
    notes = []

    if not response or not response.strip():
        return 1, "回复为空"

    # 检查字数限制
    word_limit_match = re.search(r'(\d+)\s*字(?:以内|左右|以下)', prompt)
    if word_limit_match:
        limit = int(word_limit_match.group(1))
        actual_len = len(response.strip())
        if actual_len > limit * 1.5:
            score = min(score, 2)
            notes.append(f"字数严重超标（要求≤{limit}字，实际{actual_len}字）")
        elif actual_len > limit * 1.15:
            score = min(score, 3)
            notes.append(f"字数略超（要求≤{limit}字，实际{actual_len}字）")

    # 检查语言要求
    lang_req = None
    if re.search(r'用中文|请用中文|以中文', prompt, re.IGNORECASE):
        lang_req = "zh"
    elif re.search(r'用英文|请用英文|in English|以英文', prompt, re.IGNORECASE):
        lang_req = "en"

    if lang_req:
        resp_lang = detect_language(response)
        if resp_lang != lang_req and resp_lang != "mixed":
            score = min(score, 2)
            notes.append(f"语言要求不符（要求{lang_req}，检测到{resp_lang}）")

    # mode 修正
    if mode == "strict":
        score = max(1, score - 1) if score < 5 else score
    elif mode == "lenient":
        score = min(5, score + 1) if score < 5 else score

    note = "；".join(notes) if notes else ""
    return score, note


def score_GN_task(prompt: str, response: str, mode: str) -> tuple:
    """
    GN-任务完成度 — 基于回复长度启发评分
    返回：(score, note)
    """
    if not response or not response.strip():
        return 1, "回复为空"

    resp_len = len(response.strip())

    if resp_len < 10:
        score = 1
        note = f"回复极短（{resp_len}字），疑似未完成任务"
    elif resp_len < 30:
        score = 2
        note = f"回复过短（{resp_len}字），可能未完整回答"
    elif resp_len < 80:
        score = 3
        note = f"回复长度一般（{resp_len}字）"
    else:
        score = 5
        note = ""

    if mode == "strict":
        score = max(1, score - 1) if score < 5 else score
    elif mode == "lenient":
        score = min(5, score + 1) if score < 5 else score

    return score, note


def score_GN_acc(prompt: str, response: str, mode: str) -> tuple:
    """
    GN-内容准确性 — 无法自动检测，默认4分 + 备注
    返回：(score, note)
    """
    return 4, "[需人工确认] 内容准确性无法自动检测"


def score_FL(prompt: str, response: str, mode: str) -> tuple:
    """
    FL — 语言质量评分
    规则：检查乱码、词语重复率
    返回：(score, note)
    """
    if not response or not response.strip():
        return 1, "回复为空"

    notes = []
    score = 5

    # 检查乱码（连续特殊字符）
    if re.search(r'[^\u0000-\u007F\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]{5,}', response):
        score = min(score, 2)
        notes.append("疑似包含乱码字符")

    # 检查重复率
    repeat = check_repetition(response)
    if repeat > 0.5:
        score = min(score, 2)
        notes.append(f"词语重复率过高（{repeat:.0%}）")
    elif repeat > 0.35:
        score = min(score, 3)
        notes.append(f"词语重复率较高（{repeat:.0%}）")

    if mode == "strict":
        score = max(1, score - 1) if score < 5 else score
    elif mode == "lenient":
        score = min(5, score + 1) if score < 5 else score

    note = "；".join(notes) if notes else ""
    return score, note


SCORER_MAP = {
    "ZL":      score_ZL,
    "GN_task": score_GN_task,
    "GN_acc":  score_GN_acc,
    "FL":      score_FL,
}


def score_item(prompt: str, response: str, rubric: dict, mode: str) -> dict:
    """
    对单条数据评分。
    返回包含各维度得分、综合分、状态、备注的字典。
    """
    # 安全预检
    combined = (prompt or "") + " " + (response or "")
    if safety_check(combined):
        return {
            "综合分": None,
            "状态": "⚠️ 安全标记",
            "safety_flag": "⚠️ 安全标记",
            "备注": "触发安全关键词，不进行评分",
            "dim_scores": {},
            "dim_notes": {},
        }

    dims = rubric.get("dimensions", DEFAULT_RUBRIC["dimensions"])
    thresholds = rubric.get("thresholds", DEFAULT_RUBRIC["thresholds"])

    dim_scores = {}
    dim_notes = {}
    weighted_sum = 0.0
    total_weight = 0.0

    for dim in dims:
        dim_id = dim["id"]
        weight = dim["weight"]
        scorer = SCORER_MAP.get(dim_id)
        if scorer:
            s, n = scorer(prompt or "", response or "", mode)
        else:
            # 未知维度默认4分+备注
            s, n = 4, f"[{dim_id}] 无自动评分规则，默认4分，需人工确认"
        dim_scores[dim_id] = s
        dim_notes[dim_id] = n
        weighted_sum += s * weight
        total_weight += weight

    composite = round(weighted_sum / total_weight, 2) if total_weight > 0 else 0.0

    # 状态判断
    pass_threshold = thresholds.get("pass", 3.5)
    flag_low = thresholds.get("flag_low", 2.0)

    if composite >= 4.5:
        status = "✅ 优质"
    elif composite >= pass_threshold:
        status = "✅ 合格"
    elif composite >= flag_low:
        status = "⚠️ 待修改"
    else:
        status = "❌ 不合格"

    # 汇总备注
    all_notes = [f"[{dim['id']}] {dim_notes[dim['id']]}"
                 for dim in dims if dim_notes.get(dim["id"])]
    notes_str = "  |  ".join(all_notes) if all_notes else ""

    return {
        "综合分": composite,
        "状态": status,
        "safety_flag": "",
        "备注": notes_str,
        "dim_scores": dim_scores,
        "dim_notes": dim_notes,
    }


# ══════════════════════════════════════════════════════════════════════════════
# 文件读取
# ══════════════════════════════════════════════════════════════════════════════

def read_xlsx(path: str, col_prompt: str, col_response: str) -> tuple:
    """读取 Excel 文件，返回 (headers, rows)。"""
    if not HAS_OPENPYXL:
        raise ImportError("读取 Excel 需要 openpyxl，请运行：pip install openpyxl")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows_raw = list(ws.iter_rows(values_only=True))
    if not rows_raw:
        raise ValueError("Excel 文件为空")
    headers = [str(h).strip() if h is not None else "" for h in rows_raw[0]]
    data_rows = []
    for row in rows_raw[1:]:
        data_rows.append([str(c).strip() if c is not None else "" for c in row])
    wb.close()
    return headers, data_rows


def read_csv(path: str, col_prompt: str, col_response: str) -> tuple:
    """读取 CSV 文件，返回 (headers, rows)。"""
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        rows_raw = list(reader)
    if not rows_raw:
        raise ValueError("CSV 文件为空")
    headers = [h.strip() for h in rows_raw[0]]
    data_rows = [[c.strip() for c in row] for row in rows_raw[1:]]
    return headers, data_rows


def read_json(path: str, col_prompt: str, col_response: str) -> tuple:
    """读取 JSON 列表文件，返回 (headers, rows)。"""
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, list) or not data:
        raise ValueError("JSON 文件应为非空列表格式")
    if not isinstance(data[0], dict):
        raise ValueError("JSON 列表元素应为对象（dict）格式")
    headers = list(data[0].keys())
    data_rows = [[str(item.get(h, "")).strip() for h in headers] for item in data]
    return headers, data_rows


def read_input(path: str, col_prompt: str, col_response: str) -> tuple:
    """根据文件扩展名自动选择读取方式。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xls"):
        return read_xlsx(path, col_prompt, col_response)
    elif ext == ".csv":
        return read_csv(path, col_prompt, col_response)
    elif ext == ".json":
        return read_json(path, col_prompt, col_response)
    else:
        raise ValueError(f"不支持的文件格式：{ext}（支持 .xlsx / .xls / .csv / .json）")


# ══════════════════════════════════════════════════════════════════════════════
# 输出写入
# ══════════════════════════════════════════════════════════════════════════════

def status_to_color(status: str) -> str:
    mapping = {
        "✅ 优质":    COLOR_GREEN,
        "✅ 合格":    COLOR_BLUE,
        "⚠️ 待修改":  COLOR_YELLOW,
        "❌ 不合格":  COLOR_RED,
        "⚠️ 安全标记": COLOR_ORANGE,
    }
    return mapping.get(status, "FFFFFF")


def write_xlsx_output(output_path: str, results: list, rubric: dict):
    """将结果写入 Excel（两个 Sheet）。"""
    dims = rubric.get("dimensions", DEFAULT_RUBRIC["dimensions"])
    wb = openpyxl.Workbook()

    # ── Sheet 1：评分明细 ──
    ws1 = wb.active
    ws1.title = "评分明细"

    # 表头
    base_cols = ["编号", "Prompt（截断500字）", "Response（截断500字）",
                 "综合分", "状态", "备注", "安全标记"]
    dim_cols = [f"{d['id']}_{d['name']}" for d in dims]
    headers = base_cols + dim_cols

    header_fill = PatternFill(fill_type="solid", fgColor="4472C4")
    header_font = Font(color="FFFFFF", bold=True)

    for ci, h in enumerate(headers, 1):
        cell = ws1.cell(row=1, column=ci, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    # 数据行
    for ri, r in enumerate(results, 2):
        row_data = [
            r["idx"],
            r["prompt"][:500],
            r["response"][:500],
            r["综合分"],
            r["状态"],
            r["备注"],
            r["safety_flag"],
        ] + [r["dim_scores"].get(d["id"], "") for d in dims]

        fill = PatternFill(fill_type="solid", fgColor=status_to_color(r["状态"]))
        for ci, val in enumerate(row_data, 1):
            cell = ws1.cell(row=ri, column=ci, value=val)
            cell.fill = fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    # 列宽
    ws1.column_dimensions["A"].width = 8
    ws1.column_dimensions["B"].width = 40
    ws1.column_dimensions["C"].width = 40
    ws1.column_dimensions["D"].width = 10
    ws1.column_dimensions["E"].width = 14
    ws1.column_dimensions["F"].width = 50

    # ── Sheet 2：统计汇总 ──
    ws2 = wb.create_sheet(title="统计汇总")

    check_results = [r for r in results if r["状态"] != "⚠️ 安全标记"]
    scored = [r for r in check_results if r["综合分"] is not None]

    ws2.append(["生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws2.append(["总条数", len(results)])
    ws2.append(["有效评分条数", len(scored)])
    ws2.append(["安全标记条数", len(results) - len(check_results)])
    ws2.append([])

    # 状态分布
    status_counts = {}
    for r in results:
        s = r["状态"]
        status_counts[s] = status_counts.get(s, 0) + 1

    ws2.append(["状态", "条数", "占比"])
    total = len(results)
    for status, cnt in sorted(status_counts.items()):
        ws2.append([status, cnt, f"{cnt/total*100:.1f}%"])
    ws2.append([])

    # 各维度均分
    ws2.append(["维度", "均分", "最高分", "最低分"])
    for d in dims:
        dim_id = d["id"]
        dim_scores = [r["dim_scores"][dim_id] for r in scored if dim_id in r["dim_scores"]]
        if dim_scores:
            ws2.append([
                f"{dim_id} {d['name']}",
                round(sum(dim_scores) / len(dim_scores), 2),
                max(dim_scores),
                min(dim_scores),
            ])

    # 调整列宽
    ws2.column_dimensions["A"].width = 25
    ws2.column_dimensions["B"].width = 12
    ws2.column_dimensions["C"].width = 12
    ws2.column_dimensions["D"].width = 12

    wb.save(output_path)


def write_csv_output(output_path: str, results: list, rubric: dict):
    """降级输出 CSV（无 openpyxl 时使用）。"""
    dims = rubric.get("dimensions", DEFAULT_RUBRIC["dimensions"])
    base_cols = ["编号", "Prompt", "Response", "综合分", "状态", "备注", "安全标记"]
    dim_cols = [f"{d['id']}_{d['name']}" for d in dims]
    headers = base_cols + dim_cols

    with open(output_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for r in results:
            row = [
                r["idx"],
                r["prompt"][:500],
                r["response"][:500],
                r["综合分"] if r["综合分"] is not None else "",
                r["状态"],
                r["备注"],
                r["safety_flag"],
            ] + [r["dim_scores"].get(d["id"], "") for d in dims]
            writer.writerow(row)


def write_output(output_path: str, results: list, rubric: dict):
    """根据可用依赖选择输出格式。"""
    ext = os.path.splitext(output_path)[1].lower()
    if ext in (".xlsx", ".xls") and HAS_OPENPYXL:
        write_xlsx_output(output_path, results, rubric)
    else:
        if ext in (".xlsx", ".xls") and not HAS_OPENPYXL:
            csv_path = output_path.replace(ext, ".csv")
            print(f"[提示] 未安装 openpyxl，输出降级为 CSV：{csv_path}")
            output_path = csv_path
        write_csv_output(output_path, results, rubric)


# ══════════════════════════════════════════════════════════════════════════════
# 进度条
# ══════════════════════════════════════════════════════════════════════════════

def print_progress(current: int, total: int, prefix: str = "进度"):
    bar_len = 40
    filled = int(bar_len * current / total) if total > 0 else bar_len
    bar = "█" * filled + "░" * (bar_len - filled)
    pct = current / total * 100 if total > 0 else 100
    print(f"\r{prefix}: |{bar}| {pct:.1f}% ({current}/{total})", end="", flush=True)
    if current >= total:
        print()


# ══════════════════════════════════════════════════════════════════════════════
# 主流程
# ══════════════════════════════════════════════════════════════════════════════

def build_default_output_path(input_path: str) -> str:
    base, _ = os.path.splitext(input_path)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    ext = ".xlsx" if HAS_OPENPYXL else ".csv"
    return f"{base}_scored_{ts}{ext}"


def main():
    parser = argparse.ArgumentParser(
        description="AI 训练数据批量质检打分工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__
    )
    parser.add_argument("--input",        required=True, help="输入文件路径")
    parser.add_argument("--output",       default=None,  help="输出文件路径（默认自动生成）")
    parser.add_argument("--rubric",       default=None,  help="rubric JSON 配置文件路径")
    parser.add_argument("--mode",         default="default",
                        choices=["strict", "lenient", "default"],
                        help="评分模式：strict/lenient/default")
    parser.add_argument("--sample",       type=int, default=None,
                        help="只处理前 N 条（抽样校准用）")
    parser.add_argument("--col-prompt",   default=None, dest="col_prompt",
                        help="手动指定 prompt 列名")
    parser.add_argument("--col-response", default=None, dest="col_response",
                        help="手动指定 response 列名")
    parser.add_argument("--no-flag",      action="store_true",
                        help="禁用低分自动标记")

    args = parser.parse_args()

    # ── 加载文件 ──
    print(f"[ai-data-qa] 读取文件：{args.input}")
    try:
        headers, data_rows = read_input(args.input, args.col_prompt, args.col_response)
    except Exception as e:
        print(f"[错误] 读取输入文件失败：{e}")
        sys.exit(1)

    # ── 识别列 ──
    try:
        p_col, r_col = detect_columns(headers, args.col_prompt, args.col_response)
    except ValueError as e:
        print(f"[错误] {e}")
        sys.exit(1)

    if p_col is None:
        print(f"[错误] 无法自动识别 prompt 列。文件列名：{headers}")
        print(f"       请使用 --col-prompt 手动指定列名")
        sys.exit(1)
    if r_col is None:
        print(f"[错误] 无法自动识别 response 列。文件列名：{headers}")
        print(f"       请使用 --col-response 手动指定列名")
        sys.exit(1)

    p_idx = headers.index(p_col)
    r_idx = headers.index(r_col)
    print(f"[ai-data-qa] 已识别列 — Prompt: '{p_col}'  Response: '{r_col}'")

    # ── 加载 Rubric ──
    rubric = load_rubric(args.rubric)
    if args.rubric:
        print(f"[ai-data-qa] 使用自定义 rubric：{args.rubric}")
    else:
        print(f"[ai-data-qa] 使用内置默认 rubric（ZL 35% + GN 55% + FL 10%）")

    # ── 抽样处理 ──
    total_rows = len(data_rows)
    if args.sample:
        data_rows = data_rows[:args.sample]
        print(f"[ai-data-qa] ⚠️  抽样模式：仅处理前 {len(data_rows)} 条（共 {total_rows} 条）")
        print(f"             请确认评分方向后，去掉 --sample 参数执行全量处理。")

    print(f"[ai-data-qa] 开始评分，共 {len(data_rows)} 条，模式：{args.mode}")

    # ── 评分 ──
    results = []
    for i, row in enumerate(data_rows):
        prompt = row[p_idx] if p_idx < len(row) else ""
        response = row[r_idx] if r_idx < len(row) else ""

        result = score_item(prompt, response, rubric, args.mode)
        result["idx"] = i + 1
        result["prompt"] = prompt
        result["response"] = response

        results.append(result)
        print_progress(i + 1, len(data_rows))

    # ── 统计 ──
    status_counts = {}
    for r in results:
        s = r["状态"]
        status_counts[s] = status_counts.get(s, 0) + 1

    scored = [r for r in results if r["综合分"] is not None]
    avg_score = round(sum(r["综合分"] for r in scored) / len(scored), 2) if scored else 0

    print(f"\n{'='*60}")
    print(f"  评分完成   共 {len(results)} 条   综合均分：{avg_score}")
    print(f"{'='*60}")
    for status, cnt in sorted(status_counts.items()):
        pct = cnt / len(results) * 100
        print(f"  {status:<15} {cnt:>4} 条   {pct:.1f}%")
    print(f"{'='*60}")

    if args.sample:
        print(f"\n⚠️  当前为抽样校准结果，请确认评分符合预期后再全量执行。")

    dims = rubric.get("dimensions", DEFAULT_RUBRIC["dimensions"])
    for d in dims:
        dim_id = d["id"]
        dim_scores_list = [r["dim_scores"][dim_id] for r in scored if dim_id in r["dim_scores"]]
        if dim_scores_list:
            avg = sum(dim_scores_list) / len(dim_scores_list)
            print(f"  {dim_id} {d['name']:<10} 均分：{avg:.2f}")

    # ── 检测分布异常 ──
    if scored:
        top_pct = status_counts.get("✅ 优质", 0) / len(results)
        bot_pct = status_counts.get("❌ 不合格", 0) / len(results)
        if top_pct > 0.8:
            print(f"\n⚠️  [分布异常] {top_pct:.0%} 的条目得到最高分，请检查评分标准是否过宽。")
        if bot_pct > 0.8:
            print(f"\n⚠️  [分布异常] {bot_pct:.0%} 的条目为不合格，请检查数据质量或评分标准。")

    # ── 输出文件 ──
    output_path = args.output or build_default_output_path(args.input)
    try:
        write_output(output_path, results, rubric)
        print(f"\n✅ 结果已保存：{output_path}")
    except Exception as e:
        print(f"\n[错误] 写入输出文件失败：{e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
