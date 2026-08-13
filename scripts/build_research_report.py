#!/usr/bin/env python3
from __future__ import annotations

import math
import textwrap
from pathlib import Path
from typing import Any, Iterable, Sequence

import numpy as np
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data" / "processed"
ASSETS = ROOT / "assets"
OUTPUT_DOCX = ROOT / "上海集成电路人才供需匹配预测模型Demo课题报告.docx"
OVERVIEW_IMAGE = ASSETS / "model_overview_generated.png"
ALGORITHM_IMAGE = ASSETS / "model_algorithm_pipeline.png"
STEP_DETAIL_IMAGES = [
    ASSETS / "model_step_1_input_data.png",
    ASSETS / "model_step_2_text_encoding.png",
    ASSETS / "model_step_3_skill_evidence.png",
    ASSETS / "model_step_4_matrix_construction.png",
    ASSETS / "model_step_5_metric_heads.png",
]
REPORT_CHART_IMAGES = [
    ASSETS / "report_role_demand.png",
    ASSETS / "report_match_heatmap.png",
    ASSETS / "report_skill_gap.png",
    ASSETS / "report_warning_distribution.png",
    ASSETS / "report_regional_absorption.png",
]


# These family names render consistently in Microsoft Word and LibreOffice on
# macOS. The SC-suffixed aliases can be substituted incorrectly by headless LO.
BODY_FONT = "SimSong"
HEAD_FONT = "Heiti SC"
WESTERN_FONT = "Times New Roman"
BLUE = RGBColor(31, 78, 121)
DARK = RGBColor(31, 41, 55)
MUTED = RGBColor(90, 103, 122)
BLACK = RGBColor(0, 0, 0)
HEADER_FILL = "E8EEF5"
LIGHT_FILL = "F6F8FB"
CALLOUT_FILL = "F2F6FA"
IMAGE_TEXT_BLACK = "#000000"


class BlackTextDraw:
    """Delegate drawing operations while enforcing black text in report figures."""

    def __init__(self, draw: ImageDraw.ImageDraw) -> None:
        self._draw = draw

    def __getattr__(self, name: str) -> Any:
        return getattr(self._draw, name)

    def text(self, *args: Any, **kwargs: Any) -> Any:
        kwargs["fill"] = IMAGE_TEXT_BLACK
        return self._draw.text(*args, **kwargs)

    def multiline_text(self, *args: Any, **kwargs: Any) -> Any:
        kwargs["fill"] = IMAGE_TEXT_BLACK
        return self._draw.multiline_text(*args, **kwargs)


def df(name: str) -> pd.DataFrame:
    return pd.read_csv(DATA / f"{name}.csv")


def value(item: Any, default: str = "") -> str:
    if pd.isna(item):
        return default
    text = str(item)
    return text if text != "nan" else default


def fmt_num(item: Any, digits: int = 2) -> str:
    try:
        number = float(item)
    except Exception:
        return value(item)
    if abs(number - round(number)) < 1e-9:
        return str(int(round(number)))
    return f"{number:.{digits}f}".rstrip("0").rstrip(".")


def find_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    linux_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc" if bold else "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    ]
    candidates = linux_candidates + [
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        "/System/Library/Fonts/Supplemental/Songti.ttc",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
        "/Library/Fonts/Arial Unicode.ttf",
    ]
    for item in candidates:
        path = Path(item)
        if path.exists():
            try:
                return ImageFont.truetype(str(path), size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def wrap_draw_text(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont, max_width: int) -> list[str]:
    lines: list[str] = []
    current = ""
    for char in text:
        if char == "\n":
            if current:
                lines.append(current)
                current = ""
            continue
        candidate = current + char
        width = draw.textbbox((0, 0), candidate, font=font)[2]
        if width <= max_width or not current:
            current = candidate
        else:
            lines.append(current)
            current = char
    if current:
        lines.append(current)
    return lines

def draw_wrapped(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int],
    text: str,
    font: ImageFont.FreeTypeFont,
    fill: str,
    max_width: int,
    line_gap: int = 8,
) -> int:
    x, y = xy
    for line in wrap_draw_text(draw, text, font, max_width):
        draw.text((x, y), line, font=font, fill=fill)
        y += draw.textbbox((0, 0), line, font=font)[3] + line_gap
    return y


def draw_box(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    title: str,
    items: Sequence[str],
    fill: str,
    outline: str,
) -> None:
    title_font = find_font(42, bold=True)
    body_font = find_font(32)
    draw.rounded_rectangle((x, y, x + w, y + h), radius=22, fill=fill, outline=outline, width=4)
    draw.text((x + 28, y + 24), title, font=title_font, fill="#0b2545")
    cy = y + 84
    for item in items:
        draw.ellipse((x + 30, cy + 9, x + 42, cy + 21), fill=outline)
        cy = draw_wrapped(draw, (x + 56, cy), item, body_font, "#1f2937", w - 86, line_gap=5) + 9


def draw_arrow(draw: ImageDraw.ImageDraw, start: tuple[int, int], end: tuple[int, int], color: str = "#2563eb") -> None:
    x1, y1 = start
    x2, y2 = end
    draw.line((x1, y1, x2, y2), fill=color, width=6)
    angle = math.atan2(y2 - y1, x2 - x1)
    size = 18
    points = [
        (x2, y2),
        (x2 - size * math.cos(angle - math.pi / 6), y2 - size * math.sin(angle - math.pi / 6)),
        (x2 - size * math.cos(angle + math.pi / 6), y2 - size * math.sin(angle + math.pi / 6)),
    ]
    draw.polygon(points, fill=color)


def draw_matrix(draw: ImageDraw.ImageDraw, x: int, y: int, rows: int, cols: int, title: str) -> None:
    font = find_font(30)
    draw.text((x, y), title, font=font, fill="#334155")
    colors = ["#dbeafe", "#bfdbfe", "#93c5fd", "#60a5fa", "#2563eb"]
    cell = 30
    for r in range(rows):
        for c in range(cols):
            draw.rectangle(
                (x + c * cell, y + 38 + r * cell, x + (c + 1) * cell - 2, y + 38 + (r + 1) * cell - 2),
                fill=colors[(r + c) % len(colors)],
            )


def create_algorithm_diagram(stats: dict[str, Any]) -> Path:
    ASSETS.mkdir(parents=True, exist_ok=True)
    image = Image.new("RGB", (2600, 1500), "#ffffff")
    draw = BlackTextDraw(ImageDraw.Draw(image))
    title_font = find_font(52, bold=True)
    sub_font = find_font(28)
    stage_font = find_font(30, bold=True)
    body_font = find_font(24)
    small_font = find_font(21)
    tiny_font = find_font(18)

    def text_size(text: str, font: ImageFont.FreeTypeFont) -> tuple[int, int]:
        box = draw.textbbox((0, 0), text, font=font)
        return box[2] - box[0], box[3] - box[1]

    def centered_text(x: int, y: int, w: int, text: str, font: ImageFont.FreeTypeFont, fill: str) -> None:
        tw, th = text_size(text, font)
        draw.text((x + (w - tw) // 2, y - th // 2), text, font=font, fill=fill)

    def panel(x: int, y: int, w: int, h: int, title: str, color: str, fill: str = "#fbfdff") -> None:
        draw.rounded_rectangle((x, y, x + w, y + h), radius=26, fill=fill, outline=color, width=3)
        draw.rounded_rectangle((x, y, x + w, y + 70), radius=26, fill=fill, outline=color, width=3)
        draw.rectangle((x + 2, y + 42, x + w - 2, y + 70), fill=fill)
        centered_text(x, y + 36, w, title, stage_font, IMAGE_TEXT_BLACK)

    def chip(x: int, y: int, text: str, color: str, fill: str) -> None:
        tw, _ = text_size(text, small_font)
        draw.rounded_rectangle((x, y, x + tw + 44, y + 40), radius=20, fill=fill, outline=color, width=2)
        draw.ellipse((x + 14, y + 14, x + 24, y + 24), fill=color)
        draw.text((x + 33, y + 8), text, font=small_font, fill="#233142")

    def card(x: int, y: int, w: int, h: int, title: str, detail: str, color: str, fill: str = "#ffffff") -> None:
        draw.rounded_rectangle((x, y, x + w, y + h), radius=18, fill=fill, outline=color, width=3)
        draw.rectangle((x + 1, y + 1, x + 10, y + h - 1), fill=color)
        draw.text((x + 28, y + 18), title, font=body_font, fill="#12263a")
        draw_wrapped(draw, (x + 28, y + 56), detail, small_font, "#475569", w - 50, line_gap=4)

    def arrow(start: tuple[int, int], end: tuple[int, int], color: str = "#475569", width: int = 5) -> None:
        draw_arrow(draw, start, end, color)

    def heatmap(x: int, y: int, rows: int, cols: int, cell: int, title: str, color: str) -> None:
        draw.text((x, y), title, font=small_font, fill="#223047")
        palette = ["#eff6ff", "#dbeafe", "#bfdbfe", "#93c5fd", "#60a5fa", color]
        for r in range(rows):
            for c in range(cols):
                idx = (r * 3 + c * 2 + (r + c) % 3) % len(palette)
                draw.rectangle(
                    (x + c * cell, y + 38 + r * cell, x + (c + 1) * cell - 3, y + 38 + (r + 1) * cell - 3),
                    fill=palette[idx],
                )
        draw.rounded_rectangle((x - 8, y + 30, x + cols * cell + 5, y + 38 + rows * cell + 5), radius=10, outline="#d7dee8", width=2)

    def vector_bars(x: int, y: int, title: str, color: str) -> None:
        draw.text((x, y), title, font=small_font, fill="#223047")
        widths = [185, 145, 210, 105, 160, 230]
        for i, bw in enumerate(widths):
            yy = y + 42 + i * 31
            draw.rounded_rectangle((x, yy, x + 250, yy + 16), radius=8, fill="#edf2f7")
            draw.rounded_rectangle((x, yy, x + bw, yy + 16), radius=8, fill=color)

    def mini_formula(x: int, y: int, title: str, formula: str, color: str) -> None:
        draw.rounded_rectangle((x, y, x + 460, y + 94), radius=18, fill="#ffffff", outline="#d9e1ec", width=2)
        draw.ellipse((x + 26, y + 28, x + 46, y + 48), fill=color)
        draw.text((x + 62, y + 18), title, font=small_font, fill="#12263a")
        draw.text((x + 62, y + 52), formula, font=tiny_font, fill="#475569")

    draw.text((80, 54), "公开数据驱动的人才供需匹配指标生成模型", font=title_font, fill="#102a43")
    draw.text((82, 120), "X → E(·) → e(t,k) → {P, R, D, A} → 指标输出头 → Y", font=sub_font, fill="#5b6b80")
    draw.rounded_rectangle((1742, 58, 2155, 122), radius=24, fill="#f8fafc", outline="#d9e1ec", width=2)
    centered_text(1742, 92, 413, "Baseline: keyword + TF-IDF retrieval", small_font, "#334155")
    draw.rounded_rectangle((2182, 58, 2505, 122), radius=24, fill="#ecfdf5", outline="#99f6e4", width=2)
    centered_text(2182, 92, 323, "Embedding-ready encoder", small_font, "#0f766e")

    xs = [80, 570, 1060, 1550, 2040]
    widths = [430, 430, 430, 430, 480]
    y = 220
    h = 770
    colors = ["#2563eb", "#0f766e", "#7c3aed", "#ea580c", "#dc2626"]
    titles = ["1  输入数据 X", "2  文本编码 E(·)", "3  技能证据 e(t,k)", "4  供需矩阵", "5  指标输出 Y"]
    fills = ["#f8fbff", "#f8fffd", "#fbf9ff", "#fffaf5", "#fff8f8"]
    for x, w, title, color, fill in zip(xs, widths, titles, colors, fills):
        panel(x, y, w, h, title, color, fill)

    for i in range(4):
        arrow((xs[i] + widths[i] + 20, 605), (xs[i + 1] - 20, 605), "#61758d", 5)

    # Stage 1: multi-source inputs.
    card(xs[0] + 34, y + 105, 360, 102, "高校课程文本 C", f"{stats['courses']} 条课程/培养方案线索", "#2563eb", "#ffffff")
    card(xs[0] + 34, y + 235, 360, 102, "公开岗位文本 J", f"{stats['public_jobs']} 条岗位样本，6 类岗位", "#2563eb", "#ffffff")
    card(xs[0] + 34, y + 365, 360, 102, "岗位能力标准 O", "岗位-技能本体与权重先验", "#2563eb", "#ffffff")
    card(xs[0] + 34, y + 495, 360, 102, "区域产业信号 Z", "产业集聚、薪资、岗位热度", "#2563eb", "#ffffff")
    chip(xs[0] + 50, y + 640, f"S={stats['sources']} sources", "#2563eb", "#eff6ff")
    chip(xs[0] + 240, y + 640, f"K={stats['skills']} skills", "#2563eb", "#eff6ff")

    # Stage 2: document encoder and retrieval interface.
    card(xs[1] + 34, y + 108, 360, 86, "Parse & Clean", "HTML/PDF/Word → 文本片段", "#0f766e", "#ffffff")
    vector_bars(xs[1] + 68, y + 240, "Document vector z_t", "#14b8a6")
    draw.rounded_rectangle((xs[1] + 52, y + 500, xs[1] + 378, y + 620), radius=18, fill="#ecfdf5", outline="#0f766e", width=3)
    centered_text(xs[1] + 52, y + 535, 326, "E(·)", find_font(42, bold=True), "#0f766e")
    centered_text(xs[1] + 52, y + 570, 326, "TF-IDF baseline", tiny_font, "#475569")
    centered_text(xs[1] + 52, y + 598, 326, "replaceable neural embedding slot", tiny_font, "#475569")
    chip(xs[1] + 54, y + 668, "keyword aliases", "#0f766e", "#ecfdf5")
    chip(xs[1] + 248, y + 668, "vector search", "#0f766e", "#ecfdf5")

    # Stage 3: evidence fusion.
    card(xs[2] + 34, y + 108, 360, 84, "q_kw", "技能词、别名、岗位术语命中", "#7c3aed", "#ffffff")
    card(xs[2] + 34, y + 218, 360, 84, "q_vec", "文本向量与技能描述近邻检索", "#7c3aed", "#ffffff")
    draw.rounded_rectangle((xs[2] + 78, y + 342, xs[2] + 350, y + 430), radius=18, fill="#f5f3ff", outline="#7c3aed", width=3)
    centered_text(xs[2] + 78, y + 372, 272, "max(q_kw, q_vec)", small_font, "#4c1d95")
    heatmap(xs[2] + 64, y + 500, 5, 9, 28, "Evidence tensor e(t,k)", "#7c3aed")
    draw.text((xs[2] + 64, y + 712), "保留匹配方式与来源审计字段", font=small_font, fill="#475569")

    # Stage 4: matrix construction.
    heatmap(xs[3] + 52, y + 112, 5, 9, 27, f"P ∈ R^{{{stats['programs']}×{stats['skills']}}}", "#2563eb")
    draw.text((xs[3] + 52, y + 314), "program supply matrix", font=tiny_font, fill="#64748b")
    heatmap(xs[3] + 52, y + 385, 5, 9, 27, f"R ∈ R^{{{stats['roles']}×{stats['skills']}}}", "#ea580c")
    draw.text((xs[3] + 52, y + 587), "role demand matrix", font=tiny_font, fill="#64748b")
    draw.rounded_rectangle((xs[3] + 55, y + 635, xs[3] + 380, y + 725), radius=18, fill="#fff7ed", outline="#ea580c", width=2)
    centered_text(xs[3] + 55, y + 665, 325, "D: demand heat", tiny_font, "#334155")
    centered_text(xs[3] + 55, y + 697, 325, "A: regional absorption", tiny_font, "#334155")

    # Stage 5: metric heads and outputs.
    head_x = xs[4] + 34
    head_w = 196
    out_x = xs[4] + 252
    heads = [
        ("Matching", "100·cos(P,R)", "#2563eb"),
        ("Structure", "JSD(P,D)", "#7c3aed"),
        ("Skill Gap", "max(R-P,0)", "#ea580c"),
        ("Warning", "weighted risk", "#dc2626"),
    ]
    outputs = [
        ("匹配度热力图", "专业 × 岗位"),
        ("技能缺口 Top10", "技能 × 缺口指数"),
        ("区域吸纳指数", "上海 / 张江 / 浦东"),
        ("Excel / HTML / Word", f"{stats['metrics']} 组指标"),
    ]
    for i, ((name, formula, color), (out_title, out_detail)) in enumerate(zip(heads, outputs)):
        yy = y + 112 + i * 142
        draw.rounded_rectangle((head_x, yy, head_x + head_w, yy + 88), radius=18, fill="#ffffff", outline=color, width=3)
        draw.text((head_x + 24, yy + 16), name, font=small_font, fill="#12263a")
        draw.text((head_x + 24, yy + 48), formula, font=tiny_font, fill="#64748b")
        arrow((head_x + head_w + 12, yy + 44), (out_x - 14, yy + 44), color, 4)
        draw.rounded_rectangle((out_x, yy - 6, out_x + 185, yy + 94), radius=18, fill="#f8fafc", outline="#cbd5e1", width=2)
        draw.text((out_x + 20, yy + 14), out_title, font=small_font, fill="#12263a")
        draw_wrapped(draw, (out_x + 20, yy + 48), out_detail, tiny_font, "#64748b", 150, line_gap=2)

    # Bottom formula strip, echoing the way ML papers separate architecture and objectives.
    draw.rounded_rectangle((80, 1070, 2520, 1375), radius=28, fill="#f8fafc", outline="#d7dee8", width=2)
    draw.text((118, 1102), "核心计算路径", font=stage_font, fill="#102a43")
    draw.text(
        (118, 1148),
        "文本证据先被投影到统一技能空间，再聚合成供给矩阵和需求矩阵；指标头只读取矩阵，不直接依赖原始网页文本。",
        font=small_font,
        fill="#475569",
    )
    mini_formula(118, 1212, "Supply Encoder", "C_p → e(t,k) → P[p,k]", "#2563eb")
    mini_formula(640, 1212, "Demand Encoder", "J_r,O → e(t,k) → R[r,k]", "#ea580c")
    mini_formula(1162, 1212, "Forecast Signal", "D_r = heat_r × growth × role factor", "#0f766e")
    mini_formula(1684, 1212, "Risk Aggregator", "Warn = Σ w_i · risk_i", "#dc2626")

    draw.text(
        (118, 1410),
        "注：当前 Demo 使用关键词与 TF-IDF 向量检索作为可解释基线；后续可将 E(·) 替换为 BGE / text2vec / Sentence-BERT 等中文语义向量模型。",
        font=tiny_font,
        fill="#64748b",
    )
    image.save(ALGORITHM_IMAGE, quality=95)
    return ALGORITHM_IMAGE


def create_step_detail_diagrams(
    stats: dict[str, Any],
    courses: pd.DataFrame,
    public_jobs: pd.DataFrame,
    skills: pd.DataFrame,
    course_skill: pd.DataFrame,
    job_skill_mentions: pd.DataFrame,
    program_skill: pd.DataFrame,
    role_skill: pd.DataFrame,
    metrics: pd.DataFrame,
    regional: pd.DataFrame,
) -> list[Path]:
    ASSETS.mkdir(parents=True, exist_ok=True)

    def first_match(frame: pd.DataFrame, column: str, text: str) -> pd.Series:
        mask = frame[column].astype(str).str.contains(text, na=False)
        return frame[mask].iloc[0] if mask.any() else frame.iloc[0]

    course_case = first_match(courses, "course_name", "芯片设计与制造实践")
    job_case = first_match(public_jobs, "job_title", "先进工艺集成研发工程师")
    region_case = first_match(regional, "region", "浦东")
    skill_case = first_match(skills, "skill", "半导体工艺")
    course_skill_case = course_skill[
        (course_skill["course_id"].astype(str) == value(course_case["course_id"]))
        & (course_skill["skill"].astype(str).str.contains("芯片设计流程", na=False))
    ]
    if course_skill_case.empty:
        course_skill_case = course_skill[course_skill["course_id"].astype(str) == value(course_case["course_id"])].head(1)
    job_skill_case = job_skill_mentions[job_skill_mentions["open_job_id"].astype(str) == value(job_case["open_job_id"])].head(4)
    if job_skill_case.empty:
        job_skill_case = job_skill_mentions.head(4)
    shnu_metric = metrics[
        metrics["school"].astype(str).str.contains("上海师范大学", na=False)
        & metrics["role_category"].astype(str).str.contains("IC 验证", na=False)
    ]
    if shnu_metric.empty:
        shnu_metric = metrics[metrics["school"].astype(str).str.contains("上海师范大学", na=False)].head(1)
    metric_case = shnu_metric.iloc[0]

    selected_skills = ["半导体工艺", "芯片设计流程", "EDA工具", "Verilog", "良率提升"]
    shnu_program = program_skill[program_skill["school"].astype(str).str.contains("上海师范大学", na=False)]
    process_role = role_skill[role_skill["role_category"].astype(str).str.contains("工艺工程师", na=False)]
    if process_role.empty:
        process_role = role_skill[role_skill["role_category"].astype(str) == value(metric_case["role_category"])]

    def skill_value(frame: pd.DataFrame, skill_name: str, value_col: str) -> float:
        hit = frame[frame["skill"].astype(str) == skill_name]
        if hit.empty:
            hit = frame[frame["skill"].astype(str).str.contains(skill_name, na=False)]
        if hit.empty:
            return 0.0
        return float(hit.iloc[0][value_col])

    p_values = [skill_value(shnu_program, s, "supply_weight") for s in selected_skills]
    r_values = [skill_value(process_role, s, "weight") for s in selected_skills]

    colors = {
        "blue": "#2563eb",
        "teal": "#0f766e",
        "purple": "#7c3aed",
        "orange": "#ea580c",
        "red": "#dc2626",
        "slate": "#475569",
        "dark": "#102a43",
        "line": "#d7dee8",
        "bg": "#f8fafc",
    }

    def make_canvas(title: str, subtitle: str, accent: str) -> tuple[Image.Image, ImageDraw.ImageDraw]:
        image = Image.new("RGB", (2200, 1180), "#ffffff")
        draw = BlackTextDraw(ImageDraw.Draw(image))
        title_font = find_font(50, bold=True)
        sub_font = find_font(27)
        draw.text((70, 48), title, font=title_font, fill=colors["dark"])
        draw.text((72, 112), subtitle, font=sub_font, fill=colors["slate"])
        draw.line((70, 165, 2130, 165), fill="#e5ebf2", width=3)
        draw.rounded_rectangle((1840, 48, 2130, 112), radius=24, fill="#ffffff", outline=accent, width=3)
        centered(draw, 1840, 82, 290, "真实样例驱动", find_font(23), accent)
        return image, draw

    def size(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont) -> tuple[int, int]:
        box = draw.textbbox((0, 0), text, font=font)
        return box[2] - box[0], box[3] - box[1]

    def centered(draw: ImageDraw.ImageDraw, x: int, y: int, w: int, text: str, font: ImageFont.FreeTypeFont, fill: str) -> None:
        tw, th = size(draw, text, font)
        draw.text((x + (w - tw) // 2, y - th // 2), text, font=font, fill=fill)

    def arrow(draw: ImageDraw.ImageDraw, start: tuple[int, int], end: tuple[int, int], color: str = "#64748b") -> None:
        draw_arrow(draw, start, end, color)

    def panel(
        draw: ImageDraw.ImageDraw,
        x: int,
        y: int,
        w: int,
        h: int,
        title: str,
        accent: str,
        fill: str = "#fbfdff",
    ) -> None:
        draw.rounded_rectangle((x, y, x + w, y + h), radius=24, fill=fill, outline=accent, width=3)
        draw.rounded_rectangle((x, y, x + w, y + 58), radius=24, fill=fill, outline=accent, width=3)
        draw.rectangle((x + 2, y + 34, x + w - 2, y + 58), fill=fill)
        centered(draw, x, y + 31, w, title, find_font(27, bold=True), IMAGE_TEXT_BLACK)

    def card(
        draw: ImageDraw.ImageDraw,
        x: int,
        y: int,
        w: int,
        h: int,
        title: str,
        body: str,
        accent: str,
        fill: str = "#ffffff",
        title_size: int = 25,
        body_size: int = 22,
    ) -> None:
        draw.rounded_rectangle((x, y, x + w, y + h), radius=18, fill=fill, outline=accent, width=3)
        draw.rectangle((x + 1, y + 1, x + 10, y + h - 1), fill=accent)
        draw.text((x + 28, y + 18), title, font=find_font(title_size, bold=True), fill="#12263a")
        draw_wrapped(draw, (x + 28, y + 56), body, find_font(body_size), "#475569", w - 52, line_gap=4)

    def chip(draw: ImageDraw.ImageDraw, x: int, y: int, text: str, accent: str, fill: str = "#f8fafc") -> int:
        font = find_font(21)
        tw, _ = size(draw, text, font)
        draw.rounded_rectangle((x, y, x + tw + 40, y + 40), radius=20, fill=fill, outline=accent, width=2)
        draw.ellipse((x + 13, y + 14, x + 23, y + 24), fill=accent)
        draw.text((x + 31, y + 8), text, font=font, fill="#233142")
        return tw + 52

    def table(
        draw: ImageDraw.ImageDraw,
        x: int,
        y: int,
        widths: Sequence[int],
        rows: Sequence[Sequence[str]],
        accent: str,
        font_size: int = 20,
        row_h: int = 58,
    ) -> None:
        font = find_font(font_size)
        head_font = find_font(font_size, bold=True)
        total_w = sum(widths)
        for i, row in enumerate(rows):
            yy = y + i * row_h
            fill = "#eef4fb" if i == 0 else "#ffffff"
            draw.rectangle((x, yy, x + total_w, yy + row_h), fill=fill, outline="#d7dee8", width=2)
            xx = x
            for j, cell in enumerate(row):
                draw.rectangle((xx, yy, xx + widths[j], yy + row_h), outline="#d7dee8", width=2)
                draw_wrapped(draw, (xx + 14, yy + 13), str(cell), head_font if i == 0 else font, "#27364a", widths[j] - 24, line_gap=2)
                xx += widths[j]
        draw.rounded_rectangle((x, y, x + total_w, y + row_h * len(rows)), radius=10, outline=accent, width=2)

    def bars(draw: ImageDraw.ImageDraw, x: int, y: int, labels: Sequence[str], values: Sequence[float], accent: str, width: int = 300) -> None:
        font = find_font(20)
        for i, (label, val) in enumerate(zip(labels, values)):
            yy = y + i * 48
            draw.text((x, yy), label, font=font, fill="#27364a")
            draw.rounded_rectangle((x + 145, yy + 6, x + 145 + width, yy + 24), radius=9, fill="#e8eef5")
            bw = max(4, int(width * min(max(val, 0), 100) / 100))
            draw.rounded_rectangle((x + 145, yy + 6, x + 145 + bw, yy + 24), radius=9, fill=accent)
            draw.text((x + 155 + width, yy), fmt_num(val), font=font, fill="#475569")

    def heatmap(
        draw: ImageDraw.ImageDraw,
        x: int,
        y: int,
        rows: int,
        cols: int,
        cell: int,
        accent: str,
        labels_left: Sequence[str] | None = None,
        labels_top: Sequence[str] | None = None,
        values: Sequence[Sequence[float]] | None = None,
    ) -> None:
        palette = ["#eff6ff", "#dbeafe", "#bfdbfe", "#93c5fd", "#60a5fa", accent]
        top_offset = 42 if labels_top else 0
        left_offset = 115 if labels_left else 0
        if labels_top:
            for c, label in enumerate(labels_top):
                draw_wrapped(draw, (x + left_offset + c * cell + 2, y), label, find_font(16), "#475569", cell + 10, line_gap=1)
        for r in range(rows):
            if labels_left:
                draw.text((x, y + top_offset + r * cell + 8), labels_left[r], font=find_font(17), fill="#475569")
            for c in range(cols):
                if values is None:
                    idx = (r * 3 + c * 2 + (r + c) % 3) % len(palette)
                else:
                    idx = min(5, max(0, int(values[r][c] / 20)))
                x0 = x + left_offset + c * cell
                y0 = y + top_offset + r * cell
                draw.rectangle((x0, y0, x0 + cell - 3, y0 + cell - 3), fill=palette[idx])
        draw.rounded_rectangle(
            (x + left_offset - 8, y + top_offset - 8, x + left_offset + cols * cell + 5, y + top_offset + rows * cell + 5),
            radius=10,
            outline="#d7dee8",
            width=2,
        )

    # Figure 2: input data.
    image, draw = make_canvas("Step 1  输入数据 X：公开证据标准化", "把网页、PDF、岗位样本、技能词表和区域信号统一成可计算记录", colors["blue"])
    panel(draw, 70, 220, 560, 760, "原始公开来源", colors["blue"], "#f8fbff")
    card(draw, 105, 292, 490, 84, "高校课程文本 C", f"{value(course_case['school'])}：{value(course_case['course_name'])}", colors["blue"], body_size=20)
    card(draw, 105, 402, 490, 84, "公开岗位文本 J", f"上海华力：{value(job_case['job_title'])}", colors["blue"], body_size=20)
    card(draw, 105, 512, 490, 84, "岗位能力标准 O", "岗位-技能本体与权重先验", colors["blue"], body_size=20)
    card(draw, 105, 622, 490, 84, "技能词表 K", f"{value(skill_case['skill'])}；集成电路工艺 / 芯片制造", colors["blue"], body_size=20)
    card(draw, 105, 732, 490, 84, "区域产业信号 Z", f"{value(region_case['region'])}：吸纳指数 {fmt_num(region_case['regional_absorption_index'])}", colors["blue"], body_size=20)
    chip(draw, 120, 850, f"source_status={value(course_case['source_status'])}", colors["blue"], "#eff6ff")
    chip(draw, 350, 850, f"S={stats['sources']}", colors["blue"], "#eff6ff")
    arrow(draw, (650, 600), (820, 600))
    panel(draw, 840, 220, 560, 760, "字段对齐与证据缓存", colors["teal"], "#f8fffd")
    table(
        draw,
        885,
        330,
        [148, 176, 176],
        [
            ["字段", "例子", "用途"],
            ["source_id", "shnu_huali...", "回溯来源"],
            ["text", "芯片设计与制造实践", "进入编码层"],
            ["owner", "上海师范大学", "聚合到专业"],
            ["confidence", "70 / 88", "缩放证据"],
            ["type", "课程/岗位/区域", "分流处理"],
        ],
        colors["teal"],
        font_size=18,
        row_h=62,
    )
    arrow(draw, (1420, 600), (1590, 600))
    panel(draw, 1610, 220, 520, 760, "模型输入张量 X", colors["purple"], "#fbf9ff")
    card(draw, 1650, 302, 440, 82, "C：课程/培养文本", f"{stats['courses']} 条课程线索", colors["purple"], "#ffffff", body_size=20)
    card(draw, 1650, 412, 440, 82, "J：岗位招聘文本", f"{stats['public_jobs']} 条公开岗位样本", colors["purple"], "#ffffff", body_size=20)
    card(draw, 1650, 522, 440, 82, "O：岗位能力标准", "岗位-技能原型与权重", colors["purple"], "#ffffff", body_size=20)
    card(draw, 1650, 632, 440, 82, "K：技能节点", f"{stats['skills']} 个集成电路技能项", colors["purple"], "#ffffff", body_size=20)
    card(draw, 1650, 742, 440, 82, "Z：区域与产业信号", "产业集聚、岗位热度、薪资可得性", colors["purple"], "#ffffff", body_size=20)
    draw.text((90, 1040), "输出：X={C,J,O,K,Z}，每条记录保留来源、状态、可信度和文本片段。", font=find_font(24), fill="#475569")
    image.save(STEP_DETAIL_IMAGES[0], quality=95)

    # Figure 3: text encoding.
    image, draw = make_canvas("Step 2  文本编码 E(·)：从中文文本到向量", "将课程/岗位文本清洗、切分，并编码为可检索的文本向量 z_t", colors["teal"])
    panel(draw, 70, 220, 560, 760, "文本片段 t", colors["blue"], "#f8fbff")
    card(draw, 110, 320, 480, 190, "课程例子", f"“{value(course_case['course_name'])}”\n来源：{value(course_case['school'])}", colors["blue"])
    card(draw, 110, 550, 480, 210, "岗位例子", f"“{value(job_case['job_title'])}”\n岗位描述含：微电子、材料、物理、计算机、自动控制", colors["blue"])
    arrow(draw, (650, 600), (820, 600))
    panel(draw, 840, 220, 560, 760, "清洗与切分", colors["teal"], "#f8fffd")
    xchip = 885
    ychip = 330
    for token in ["芯片设计", "制造实践", "集成电路", "微电子", "材料", "物理", "自动控制", "工艺研发"]:
        step = chip(draw, xchip, ychip, token, colors["teal"], "#ecfdf5")
        xchip += step
        if xchip > 1240:
            xchip = 885
            ychip += 58
    draw.rounded_rectangle((900, 640, 1340, 820), radius=24, fill="#ecfdf5", outline=colors["teal"], width=3)
    centered(draw, 900, 705, 440, "E(t)", find_font(48, bold=True), colors["teal"])
    centered(draw, 900, 755, 440, "TF-IDF baseline / embedding slot", find_font(22), "#475569")
    arrow(draw, (1420, 600), (1590, 600))
    panel(draw, 1610, 220, 520, 760, "向量表示 z_t", colors["teal"], "#f8fffd")
    bars(draw, 1660, 335, ["芯片设计", "半导体工艺", "材料", "项目实践", "EDA"], [68, 59, 38, 43, 18], colors["teal"], width=260)
    draw.rounded_rectangle((1660, 725, 2080, 835), radius=20, fill="#ffffff", outline=colors["teal"], width=3)
    centered(draw, 1660, 760, 420, "z_t = [0.68, 0.59, 0.38, ...]", find_font(23), colors["dark"])
    centered(draw, 1660, 798, 420, "后续用于技能近邻检索 q_vec", find_font(20), "#64748b")
    draw.text((90, 1040), "输出：每个文本片段被表示为向量 z_t；当前采用字符 n-gram TF-IDF，后续可替换为 BGE/text2vec/Sentence-BERT。", font=find_font(24), fill="#475569")
    image.save(STEP_DETAIL_IMAGES[1], quality=95)

    # Figure 4: skill evidence.
    image, draw = make_canvas("Step 3  技能证据 e(t,k)：关键词与向量证据融合", "对每个文本片段 t 和技能 k 同时计算显式命中 q_kw 与近邻检索 q_vec", colors["purple"])
    panel(draw, 70, 220, 520, 760, "文本片段与候选技能", colors["blue"], "#f8fbff")
    card(draw, 110, 330, 440, 120, "课程片段", f"{value(course_case['course_name'])}", colors["blue"])
    card(draw, 110, 490, 440, 170, "候选技能", "芯片设计流程、半导体工艺、材料与硅片、良率提升、项目实践", colors["blue"])
    arrow(draw, (610, 600), (770, 470), colors["purple"])
    arrow(draw, (610, 600), (770, 720), colors["purple"])
    panel(draw, 790, 260, 500, 300, "显式关键词 q_kw", colors["purple"], "#fbf9ff")
    card(draw, 830, 350, 420, 112, "命中例子", "“芯片设计” 命中“芯片设计流程”别名，q_kw=0.73", colors["purple"])
    panel(draw, 790, 630, 500, 300, "向量近邻 q_vec", colors["teal"], "#f8fffd")
    card(draw, 830, 720, 420, 112, "近邻例子", "文本向量 z_t 接近技能描述，q_vec=0.68", colors["teal"])
    arrow(draw, (1310, 470), (1470, 590), colors["slate"])
    arrow(draw, (1310, 720), (1470, 650), colors["slate"])
    panel(draw, 1490, 320, 590, 540, "融合与审计", colors["purple"], "#fbf9ff")
    draw.rounded_rectangle((1550, 405, 2020, 510), radius=22, fill="#ffffff", outline=colors["purple"], width=3)
    centered(draw, 1550, 445, 470, "e(t,k)=max(q_kw,q_vec)", find_font(28, bold=True), colors["purple"])
    table(
        draw,
        1535,
        575,
        [145, 135, 135, 140],
        [
            ["技能", "q_kw", "q_vec", "e"],
            ["芯片设计流程", "0.73", "0.68", "0.73"],
            ["半导体工艺", "0.73", "0.59", "0.73"],
            ["材料与硅片", "0.55", "0.00", "0.55"],
        ],
        colors["purple"],
        font_size=17,
        row_h=55,
    )
    draw.text((90, 1040), "输出：skill_match_audit 保留 keyword/vector/keyword+vector 方法字段，当前已有 810 条证据记录。", font=find_font(24), fill="#475569")
    image.save(STEP_DETAIL_IMAGES[2], quality=95)

    # Figure 5: matrix construction.
    image, draw = make_canvas("Step 4  供需矩阵：把技能证据聚合为 P / R / D / A", "课程证据形成高校供给矩阵 P，岗位证据和岗位标准形成岗位需求矩阵 R", colors["orange"])
    panel(draw, 70, 220, 560, 760, "专业供给聚合 P[p,k]", colors["blue"], "#f8fbff")
    card(draw, 110, 325, 480, 120, "上师大公开证据", "芯片设计与制造实践、产学研实践基地、华力合作新闻", colors["blue"])
    bars(draw, 120, 520, selected_skills, p_values, colors["blue"], width=260)
    arrow(draw, (650, 600), (810, 600))
    panel(draw, 830, 220, 560, 760, "岗位需求聚合 R[r,k]", colors["orange"], "#fffaf5")
    card(
        draw,
        870,
        325,
        480,
        120,
        "需求侧独立构建（工艺）",
        f"岗位标准 R0 + 公开招聘 J；不按学校关键词搜索\n案例：{value(job_case['job_title'])}",
        colors["orange"],
        body_size=18,
    )
    bars(draw, 880, 520, selected_skills, r_values, colors["orange"], width=260)
    arrow(draw, (1410, 600), (1570, 600))
    panel(draw, 1590, 220, 540, 760, "统一技能空间", colors["purple"], "#fbf9ff")
    heat_values = [
        [p_values[i] for i in range(len(selected_skills))],
        [r_values[i] for i in range(len(selected_skills))],
        [80, 35, 92, 70, 60],
        [88, 86, 68, 62, 75],
    ]
    heatmap(
        draw,
        1635,
        350,
        4,
        5,
        68,
        colors["purple"],
        labels_left=["P上师大", "R工艺", "D热度", "A区域"],
        labels_top=["工艺", "设计", "EDA", "Verilog", "良率"],
        values=heat_values,
    )
    card(
        draw,
        1640,
        740,
        440,
        132,
        "输出矩阵",
        "P：专业×技能；R：岗位×技能\nD：需求热度；A：区域吸纳",
        colors["purple"],
        title_size=24,
        body_size=20,
    )
    draw.text((90, 1040), "输出：矩阵把“文本证据”变成“技能权重”。后续所有指标只读取这些矩阵，因此每个结果都能回溯到技能和来源。", font=find_font(24), fill="#475569")
    image.save(STEP_DETAIL_IMAGES[3], quality=95)

    # Figure 6: metric heads.
    image, draw = make_canvas("Step 5  指标输出 Y：由矩阵进入指标头", "以“上海师范大学 × IC 验证”为例，指标头读取 P、R、D、A 并输出 Dashboard/Excel/报告", colors["red"])
    panel(draw, 70, 220, 520, 760, "输入向量", colors["purple"], "#fbf9ff")
    card(draw, 115, 340, 430, 120, "P：上师大供给向量", "来自课程、合作建设、实践项目等公开证据", colors["blue"])
    card(draw, 115, 510, 430, 120, f"R：{value(metric_case['role_category'])}需求向量", "来自岗位能力标准和公开岗位样本", colors["orange"])
    card(draw, 115, 680, 430, 120, "D/A：需求与区域信号", f"区域吸纳指数 A={fmt_num(metric_case['regional_absorption_index'])}", colors["teal"])
    arrow(draw, (610, 600), (760, 600))
    panel(draw, 780, 220, 620, 760, "指标输出头", colors["red"], "#fff8f8")
    table(
        draw,
        830,
        340,
        [210, 260],
        [
            ["Head", "当前结果"],
            ["Matching", f"{fmt_num(metric_case['supply_demand_match_score'])}"],
            ["Structure", f"{fmt_num(metric_case['structural_deviation_score'])}"],
            ["Skill Gap", f"{fmt_num(metric_case['skill_gap_index'])}"],
            ["Job Gap", f"{fmt_num(metric_case['job_gap_index'])}"],
            ["Warning", f"{fmt_num(metric_case['professional_warning_index'])}"],
        ],
        colors["red"],
        font_size=21,
        row_h=67,
    )
    draw.rounded_rectangle((850, 790, 1330, 885), radius=22, fill="#ffffff", outline=colors["red"], width=3)
    centered(draw, 850, 825, 480, "Warn=0.35(100-M)+0.25S+0.25G+0.15(100-A)", find_font(20), colors["red"])
    centered(draw, 850, 858, 480, "综合匹配不足、结构偏离、技能缺口与区域风险", find_font(18), "#64748b")
    arrow(draw, (1420, 600), (1570, 600))
    panel(draw, 1590, 220, 540, 760, "输出 Y", colors["red"], "#fff8f8")
    card(draw, 1635, 320, 450, 95, "匹配度热力图", "专业 × 岗位方向", colors["blue"])
    card(draw, 1635, 450, 450, 95, "技能缺口 Top10", "EDA工具、Verilog、时序分析等", colors["orange"])
    card(draw, 1635, 580, 450, 95, "区域吸纳指数", "上海整体、浦东/张江等区域", colors["teal"])
    card(draw, 1635, 710, 450, 95, "交付物", f"metrics {stats['metrics']} 组；Excel/HTML/Word", colors["red"])
    draw.text((90, 1040), f"输出案例：{value(metric_case['school'])} × {value(metric_case['role_category'])} 的匹配度为 {fmt_num(metric_case['supply_demand_match_score'])}，专业预警指数为 {fmt_num(metric_case['professional_warning_index'])}。", font=find_font(24), fill="#475569")
    image.save(STEP_DETAIL_IMAGES[4], quality=95)

    return STEP_DETAIL_IMAGES


def chart_canvas(title: str, subtitle: str, *, height: int = 1450) -> tuple[Image.Image, ImageDraw.ImageDraw]:
    image = Image.new("RGB", (2400, height), "#ffffff")
    draw = BlackTextDraw(ImageDraw.Draw(image))
    draw.text((120, 70), title, font=find_font(48, bold=True), fill="#172033")
    draw.text((120, 142), subtitle, font=find_font(25), fill="#64748b")
    draw.line((120, 205, 2280, 205), fill="#dbe3ec", width=3)
    return image, draw


def chart_footer(draw: ImageDraw.ImageDraw, text: str, *, y: int) -> None:
    draw.line((120, y - 35, 2280, y - 35), fill="#e2e8f0", width=2)
    draw.text((120, y), text, font=find_font(21), fill="#64748b")


def mix_hex(start: str, end: str, ratio: float) -> str:
    ratio = max(0.0, min(1.0, ratio))
    a = tuple(int(start[i : i + 2], 16) for i in (1, 3, 5))
    b = tuple(int(end[i : i + 2], 16) for i in (1, 3, 5))
    rgb = tuple(round(a[i] + (b[i] - a[i]) * ratio) for i in range(3))
    return "#" + "".join(f"{channel:02x}" for channel in rgb)


def create_report_visualizations(
    role_heat: pd.DataFrame,
    match_heatmap: pd.DataFrame,
    gaps: pd.DataFrame,
    metrics: pd.DataFrame,
    regional: pd.DataFrame,
) -> list[Path]:
    """Create print-ready, source-backed figures for the quantitative results chapter."""
    ASSETS.mkdir(parents=True, exist_ok=True)
    ink = "#172033"
    muted = "#64748b"
    grid = "#dbe3ec"
    blue = "#2563eb"
    blue_open = "#dbeafe"
    teal = "#0f8c7a"
    orange = "#f97316"
    gold = "#d49a00"

    # Figure 7: current baseline and forecast demand by role.
    image, draw = chart_canvas(
        "六类岗位需求指数与公开招聘样本",
        "指数 0-100；基线由岗位先验给出，预测值融合公开岗位热度与 20% 产业增长情景",
    )
    frame_x0, frame_x1 = 730, 2180
    top, row_h = 305, 155
    for tick in range(0, 101, 20):
        x = frame_x0 + (frame_x1 - frame_x0) * tick / 100
        draw.line((x, top - 35, x, top + row_h * len(role_heat) - 25), fill=grid, width=2)
        label = str(tick)
        tw = draw.textbbox((0, 0), label, font=find_font(20))[2]
        draw.text((x - tw / 2, top - 72), label, font=find_font(20), fill=muted)
    rows = role_heat.sort_values("forecast_demand_index", ascending=False).reset_index(drop=True)
    for idx, row in rows.iterrows():
        y = top + idx * row_h
        role = value(row["role_category"])
        draw.text((130, y + 8), role, font=find_font(28, bold=True), fill=ink)
        draw.text((130, y + 53), f"公开样本 n={fmt_num(row['public_job_samples'])}", font=find_font(21), fill=muted)
        base = float(row["current_demand_index"])
        forecast = float(row["forecast_demand_index"])
        base_end = frame_x0 + (frame_x1 - frame_x0) * base / 100
        forecast_end = frame_x0 + (frame_x1 - frame_x0) * forecast / 100
        draw.rounded_rectangle((frame_x0, y + 7, base_end, y + 37), radius=12, fill=blue_open, outline=blue, width=2)
        draw.rounded_rectangle((frame_x0, y + 58, forecast_end, y + 98), radius=14, fill=blue, outline=blue, width=2)
        draw.text((base_end + 14, y + 7), fmt_num(base), font=find_font(21), fill=blue)
        forecast_label = fmt_num(forecast)
        forecast_w = draw.textbbox((0, 0), forecast_label, font=find_font(23, bold=True))[2]
        forecast_x = min(forecast_end + 14, 2260 - forecast_w)
        draw.text((forecast_x, y + 61), forecast_label, font=find_font(23, bold=True), fill=ink)
    draw.rounded_rectangle((122, 1240, 152, 1270), radius=8, fill=blue_open, outline=blue, width=2)
    draw.text((168, 1239), "当前需求基线", font=find_font(21), fill=muted)
    draw.rounded_rectangle((405, 1240, 435, 1270), radius=8, fill=blue, outline=blue, width=2)
    draw.text((451, 1239), "预测需求指数", font=find_font(21), fill=muted)
    chart_footer(draw, "来源：data/processed/role_demand_heat.csv；结果为相对指数，不代表岗位绝对人数。", y=1340)
    image.save(REPORT_CHART_IMAGES[0], quality=95)

    # Figure 8: program-role matching heatmap.
    image, draw = chart_canvas(
        "上海高校专业与岗位方向供需匹配热力图",
        "10 个公开培养项目 × 6 类岗位；单元格为供需匹配度（0-100），颜色越深表示技能向量越接近",
        height=1660,
    )
    role_cols = [column for column in match_heatmap.columns if column not in {"school", "program"}]
    left, top = 665, 355
    cell_w, cell_h = 245, 102
    col_font = find_font(21, bold=True)
    value_font = find_font(22, bold=True)
    for col_idx, column in enumerate(role_cols):
        lines = wrap_draw_text(draw, column, col_font, cell_w - 20)
        for line_idx, line in enumerate(lines[:2]):
            tw = draw.textbbox((0, 0), line, font=col_font)[2]
            draw.text((left + col_idx * cell_w + (cell_w - tw) / 2, top - 82 + line_idx * 29), line, font=col_font, fill=ink)
    numeric = match_heatmap[role_cols].astype(float)
    max_value = float(numeric.to_numpy().max()) or 1.0
    for row_idx, row in match_heatmap.reset_index(drop=True).iterrows():
        y = top + row_idx * cell_h
        school = value(row["school"])
        program = value(row["program"])
        draw.text((120, y + 16), school, font=find_font(23, bold=True), fill=ink)
        program_lines = wrap_draw_text(draw, program, find_font(18), 510)
        draw.text((120, y + 53), (program_lines[0] if program_lines else program)[:28], font=find_font(18), fill=muted)
        for col_idx, column in enumerate(role_cols):
            score = float(row[column])
            ratio = score / max_value
            fill = mix_hex("#f4f7fb", "#a9c1f4", ratio)
            x = left + col_idx * cell_w
            draw.rectangle((x, y, x + cell_w - 8, y + cell_h - 8), fill=fill, outline="#ffffff", width=3)
            label = fmt_num(score, 1)
            tw = draw.textbbox((0, 0), label, font=value_font)[2]
            draw.text((x + (cell_w - 8 - tw) / 2, y + 31), label, font=value_font, fill=ink)
            if abs(score - max_value) < 1e-9:
                draw.rectangle((x + 2, y + 2, x + cell_w - 10, y + cell_h - 10), outline=gold, width=6)
    legend_y = 1420
    draw.text((120, legend_y), "匹配度", font=find_font(21, bold=True), fill=ink)
    for idx in range(6):
        color = mix_hex("#f4f7fb", "#a9c1f4", idx / 5)
        draw.rectangle((255 + idx * 76, legend_y, 323 + idx * 76, legend_y + 28), fill=color)
    draw.text((735, legend_y), f"0  ->  {fmt_num(max_value, 1)}（当前样本最大值）", font=find_font(20), fill=muted)
    chart_footer(draw, "来源：data/processed/match_heatmap.csv；低分也可能反映公开课程证据不足，不能直接等同于培养质量不足。", y=1550)
    image.save(REPORT_CHART_IMAGES[1], quality=95)

    # Figure 9: skill demand versus average supply.
    image, draw = chart_canvas(
        "技能需求权重、平均供给权重与缺口 Top10",
        "同一技能空间、指数 0-100；需求来自六类岗位矩阵，供给为 10 个培养项目的平均公开课程证据",
        height=1640,
    )
    rows = gaps.sort_values("skill_gap", ascending=False).head(10).reset_index(drop=True)
    frame_x0, frame_x1 = 620, 2150
    top, row_h = 315, 112
    for tick in range(0, 101, 20):
        x = frame_x0 + (frame_x1 - frame_x0) * tick / 100
        draw.line((x, top - 35, x, top + row_h * len(rows) - 18), fill=grid, width=2)
        draw.text((x - 12, top - 72), str(tick), font=find_font(19), fill=muted)
    for idx, row in rows.iterrows():
        y = top + idx * row_h
        skill = value(row["skill"])
        draw.text((130, y + 17), skill, font=find_font(25, bold=True), fill=ink)
        demand = float(row["demand_weight"])
        supply = float(row["avg_supply_weight"])
        demand_end = frame_x0 + (frame_x1 - frame_x0) * demand / 100
        supply_end = frame_x0 + (frame_x1 - frame_x0) * supply / 100
        draw.rounded_rectangle((frame_x0, y + 8, demand_end, y + 40), radius=10, fill=blue, outline=blue)
        draw.rounded_rectangle((frame_x0, y + 55, max(frame_x0 + 2, supply_end), y + 82), radius=9, fill=teal, outline=teal)
        draw.text((min(demand_end + 12, 2200), y + 7), fmt_num(demand, 1), font=find_font(20), fill=blue)
        draw.text((min(supply_end + 12, 2200), y + 52), fmt_num(supply, 1), font=find_font(20), fill=teal)
        draw.text((130, y + 57), f"缺口 {fmt_num(row['skill_gap'], 1)}", font=find_font(19), fill=orange)
    draw.rounded_rectangle((122, 1450, 152, 1480), radius=8, fill=blue)
    draw.text((168, 1448), "岗位需求权重", font=find_font(21), fill=muted)
    draw.rounded_rectangle((420, 1450, 450, 1480), radius=8, fill=teal)
    draw.text((466, 1448), "高校平均供给权重", font=find_font(21), fill=muted)
    chart_footer(draw, "来源：data/processed/skill_gap_top10.csv；缺口为技能权重差，不是人才人数缺口。", y=1540)
    image.save(REPORT_CHART_IMAGES[2], quality=95)

    # Figure 10: warning interval and average by program.
    image, draw = chart_canvas(
        "各培养项目专业预警指数的岗位方向分布",
        "每个项目包含 6 类岗位方向；横线为最小值-最大值，圆点为平均值，橙色突出上海师范大学",
        height=1630,
    )
    grouped = (
        metrics.groupby(["school", "program"], as_index=False)["professional_warning_index"]
        .agg(["min", "mean", "max"])
        .reset_index()
        .sort_values("mean", ascending=False)
        .reset_index(drop=True)
    )
    frame_x0, frame_x1 = 720, 2180
    top, row_h = 320, 110
    for tick in range(0, 101, 20):
        x = frame_x0 + (frame_x1 - frame_x0) * tick / 100
        draw.line((x, top - 35, x, top + row_h * len(grouped) - 25), fill=grid, width=2)
        draw.text((x - 12, top - 72), str(tick), font=find_font(19), fill=muted)
    for idx, row in grouped.iterrows():
        y = top + idx * row_h
        school = value(row["school"])
        program = value(row["program"])
        is_shnu = "上海师范大学" in school
        color = orange if is_shnu else blue
        draw.text((120, y + 10), school, font=find_font(23, bold=True), fill=color if is_shnu else ink)
        program_lines = wrap_draw_text(draw, program, find_font(17), 560)
        draw.text((120, y + 47), (program_lines[0] if program_lines else program)[:30], font=find_font(17), fill=muted)
        min_x = frame_x0 + (frame_x1 - frame_x0) * float(row["min"]) / 100
        mean_x = frame_x0 + (frame_x1 - frame_x0) * float(row["mean"]) / 100
        max_x = frame_x0 + (frame_x1 - frame_x0) * float(row["max"]) / 100
        draw.line((min_x, y + 43, max_x, y + 43), fill="#94a3b8", width=8)
        draw.ellipse((min_x - 8, y + 35, min_x + 8, y + 51), fill="#ffffff", outline="#64748b", width=3)
        draw.ellipse((max_x - 8, y + 35, max_x + 8, y + 51), fill="#ffffff", outline="#64748b", width=3)
        draw.ellipse((mean_x - 15, y + 28, mean_x + 15, y + 58), fill=color, outline="#ffffff", width=3)
        draw.text((min(mean_x + 22, 2205), y + 24), fmt_num(row["mean"], 1), font=find_font(20, bold=True), fill=color)
    chart_footer(draw, "来源：data/processed/metrics.csv；预警是匹配、结构、技能缺口和区域风险的加权指数。", y=1525)
    image.save(REPORT_CHART_IMAGES[3], quality=95)

    # Figure 11: regional absorption and three supporting signals.
    image, draw = chart_canvas(
        "上海区域人才吸纳指数及其公开信号构成",
        "指数 0-100；综合指数由产业集聚、岗位热度与薪资可得性加权形成",
        height=1490,
    )
    rows = regional.sort_values("regional_absorption_index", ascending=False).reset_index(drop=True)
    frame_x0, frame_x1 = 700, 2160
    top, row_h = 320, 158
    for tick in range(0, 101, 20):
        x = frame_x0 + (frame_x1 - frame_x0) * tick / 100
        draw.line((x, top - 35, x, top + row_h * len(rows) - 30), fill=grid, width=2)
        draw.text((x - 12, top - 72), str(tick), font=find_font(19), fill=muted)
    for idx, row in rows.iterrows():
        y = top + idx * row_h
        region = value(row["region"])
        absorption = float(row["regional_absorption_index"])
        color = teal if region in {"上海整体", "浦东/张江"} else blue
        draw.text((130, y + 6), region, font=find_font(27, bold=True), fill=ink)
        components = f"产业 {fmt_num(row['industry_signal'])}  ·  岗位 {fmt_num(row['job_signal'])}  ·  薪资 {fmt_num(row['salary_signal'])}"
        draw.text((130, y + 51), components, font=find_font(19), fill=muted)
        end_x = frame_x0 + (frame_x1 - frame_x0) * absorption / 100
        draw.rounded_rectangle((frame_x0, y + 12, end_x, y + 62), radius=16, fill=color, outline=color)
        label = fmt_num(absorption, 1)
        draw.text((min(end_x + 15, 2210), y + 20), label, font=find_font(23, bold=True), fill=color)
    chart_footer(draw, "来源：data/processed/regional_absorption.csv；当前为公开信号综合指数，不替代官方就业流动统计。", y=1380)
    image.save(REPORT_CHART_IMAGES[4], quality=95)

    return REPORT_CHART_IMAGES


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=90, start=130, bottom=90, end=130) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for key, val in {"top": top, "start": start, "bottom": bottom, "end": end}.items():
        node = tc_mar.find(qn(f"w:{key}"))
        if node is None:
            node = OxmlElement(f"w:{key}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")


def set_row_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def set_row_repeat_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = tr_pr.find(qn("w:tblHeader"))
    if tbl_header is None:
        tbl_header = OxmlElement("w:tblHeader")
        tr_pr.append(tbl_header)
    tbl_header.set(qn("w:val"), "true")


def set_run_font(run, size=None, bold=None, color=None, font: str = BODY_FONT) -> None:
    run.font.name = WESTERN_FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run._element.rPr.rFonts.set(qn("w:ascii"), WESTERN_FONT)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), WESTERN_FONT)
    run._element.rPr.rFonts.set(qn("w:cs"), WESTERN_FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    run.font.color.rgb = BLACK


def style_paragraph(paragraph, before=0, after=6, line=1.5, first_line=True) -> None:
    paragraph.paragraph_format.space_before = Pt(before)
    paragraph.paragraph_format.space_after = Pt(after)
    paragraph.paragraph_format.line_spacing = line
    if first_line:
        paragraph.paragraph_format.first_line_indent = Cm(0.74)


def add_page_number(paragraph) -> None:
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)


def set_doc_styles(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.4)
    section.bottom_margin = Cm(2.3)
    section.left_margin = Cm(2.7)
    section.right_margin = Cm(2.5)
    section.header_distance = Cm(1.2)
    section.footer_distance = Cm(1.2)
    section.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = WESTERN_FONT
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), BODY_FONT)
    normal._element.rPr.rFonts.set(qn("w:ascii"), "Times New Roman")
    normal._element.rPr.rFonts.set(qn("w:hAnsi"), "Times New Roman")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = BLACK

    for style_name, size in [
        ("Heading 1", 15),
        ("Heading 2", 13),
        ("Heading 3", 11.5),
    ]:
        style = doc.styles[style_name]
        style.font.name = WESTERN_FONT
        style._element.rPr.rFonts.set(qn("w:eastAsia"), HEAD_FONT)
        style._element.rPr.rFonts.set(qn("w:ascii"), WESTERN_FONT)
        style._element.rPr.rFonts.set(qn("w:hAnsi"), WESTERN_FONT)
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = BLACK
        style.paragraph_format.space_before = Pt(12 if style_name == "Heading 1" else 8)
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.line_spacing = 1.35

    header = section.header.paragraphs[0]
    header.text = ""
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hrun = header.add_run("上海集成电路人才供需匹配预测模型 Demo 课题研究报告")
    set_run_font(hrun, size=8.5, color=BLACK, font=HEAD_FONT)

    footer = section.footer.paragraphs[0]
    footer.text = ""
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = footer.add_run("第 ")
    set_run_font(r1, size=9, color=BLACK)
    add_page_number(footer)
    r2 = footer.add_run(" 页")
    set_run_font(r2, size=9, color=BLACK)

    first_header = section.first_page_header.paragraphs[0]
    first_header.text = ""
    first_footer = section.first_page_footer.paragraphs[0]
    first_footer.text = ""


def add_para(
    doc: Document,
    text: str,
    *,
    bold=False,
    color=None,
    size=10.5,
    after=6,
    before=0,
    align=None,
    first_line=True,
    font=BODY_FONT,
) -> None:
    p = doc.add_paragraph()
    style_paragraph(p, before=before, after=after, first_line=first_line)
    if align is not None:
        p.alignment = align
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, color=BLACK, font=font)


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph(style=f"Heading {min(level, 3)}")
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run(text)
    set_run_font(run, size={1: 15, 2: 13, 3: 11.5}.get(level, 11.5), bold=True, color=BLACK, font=HEAD_FONT)


def add_bullets(doc: Document, items: Iterable[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        style_paragraph(p, after=4, line=1.35, first_line=False)
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.first_line_indent = Cm(-0.25)
        run = p.add_run(item)
        set_run_font(run, size=10.5, color=BLACK)


def add_numbered(doc: Document, items: Iterable[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Number")
        style_paragraph(p, after=4, line=1.35, first_line=False)
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.first_line_indent = Cm(-0.28)
        run = p.add_run(item)
        set_run_font(run, size=10.5, color=BLACK)


def set_table_width(table, widths: Sequence[float]) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for row in table.rows:
        for idx, width in enumerate(widths):
            row.cells[idx].width = Cm(width)


def set_table_borders(table, *, top: int = 12, inside: int = 0, bottom: int = 12) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge, size in {
        "top": top,
        "left": 0,
        "bottom": bottom,
        "right": 0,
        "insideH": inside,
        "insideV": 0,
    }.items():
        node = borders.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            borders.append(node)
        node.set(qn("w:val"), "single" if size else "nil")
        if size:
            node.set(qn("w:sz"), str(size))
            node.set(qn("w:color"), "000000")
            node.set(qn("w:space"), "0")


def set_cell_bottom_border(cell, size: int = 8) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)
    bottom = borders.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        borders.append(bottom)
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:color"), "000000")
    bottom.set(qn("w:space"), "0")


def add_table(
    doc: Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[Any]],
    widths: Sequence[float],
    *,
    font_size: float = 8.8,
    compact: bool = False,
) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    set_table_width(table, widths)
    set_table_borders(table)
    set_row_cant_split(table.rows[0])
    set_row_repeat_header(table.rows[0])
    for i, text in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        set_cell_bottom_border(cell)
        if compact:
            set_cell_margins(cell, top=45, bottom=45, start=90, end=90)
        else:
            set_cell_margins(cell)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        style_paragraph(p, after=0, line=1.0 if compact else 1.15, first_line=False)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(str(text))
        set_run_font(run, size=8.2 if compact else 9.2, bold=True, color=BLACK, font=HEAD_FONT)
    for row in rows:
        data_row = table.add_row()
        set_row_cant_split(data_row)
        for i, text in enumerate(row):
            cell = data_row.cells[i]
            cell.text = ""
            if compact:
                set_cell_margins(cell, top=45, bottom=45, start=90, end=90)
            else:
                set_cell_margins(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            style_paragraph(p, after=0, line=1.0 if compact else 1.15, first_line=False)
            if i > 0 and len(str(text)) <= 18:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(text))
            set_run_font(run, size=font_size, color=BLACK)
    doc.add_paragraph()


def add_callout(doc: Document, title: str, body: str) -> None:
    table = doc.add_table(rows=1, cols=1)
    set_table_width(table, [15.6])
    set_table_borders(table)
    cell = table.rows[0].cells[0]
    set_cell_margins(cell, top=140, bottom=140, start=180, end=180)
    p = cell.paragraphs[0]
    style_paragraph(p, after=4, line=1.35, first_line=False)
    r = p.add_run(title)
    set_run_font(r, size=10.5, bold=True, color=BLACK, font=HEAD_FONT)
    p2 = cell.add_paragraph()
    style_paragraph(p2, after=0, line=1.4, first_line=False)
    r2 = p2.add_run(body)
    set_run_font(r2, size=10.2, color=DARK)
    doc.add_paragraph()


def add_caption(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    style_paragraph(p, before=0, after=8, line=1.2, first_line=False)
    run = p.add_run(text)
    set_run_font(run, size=9, color=BLACK)


def add_toc_page(doc: Document) -> None:
    add_heading(doc, "目录", 1)
    entries = [
        ("摘要", "2"),
        ("1 引言：研究背景、问题定义与 Demo 定位", "4"),
        ("2 研究对象、目标与第一版交付判断", "5"),
        ("3 输入数据体系：来源、维度、样例与质量控制", "5"),
        ("4 模型方法：从输入数据到输出指标的算法过程", "7"),
        ("5 指标体系：定义、公式与解释边界", "14"),
        ("6 实验运行结果与当前 Demo 输出", "14"),
        ("7 项目产物、使用场景与交付边界", "21"),
        ("8 局限性与下一阶段工作计划", "22"),
        ("9 结论与建议", "23"),
        ("参考依据", "24"),
    ]
    for title, page in entries:
        p = doc.add_paragraph()
        style_paragraph(p, before=2, after=7, line=1.25, first_line=False)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(15.1), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        r1 = p.add_run(title)
        set_run_font(r1, size=11, bold=title[0].isdigit(), color=BLACK)
        r2 = p.add_run(f"\t{page}")
        set_run_font(r2, size=11, color=BLACK)


def add_algorithm_block(doc: Document) -> None:
    lines = [
        "Algorithm 1  公开数据驱动的人才供需匹配指标生成",
        "Input : 公开数据源 S，专业/课程文本 C，公开岗位文本 J，技能词表 K，区域产业信号 Z",
        "Output: 专业-岗位指标表 M、技能缺口表 G、岗位需求热度 D、区域吸纳指数 A",
        "1.  对每个来源 s∈S 执行解析：HTML/PDF/Word -> 原始文本 t，并记录 source_status 与 confidence；",
        "2.  对每个文本片段 t 计算关键词分数 q_kw(t,k) 与 n-gram TF-IDF 向量相似度 q_vec(t,k)；",
        "3.  对每个技能 k 生成证据 e(t,k)=max(q_kw(t,k), q_vec_score(t,k))，并保留匹配方法用于审计；",
        "4.  聚合课程证据得到专业-技能供给矩阵 P，融合岗位标准与公开岗位样本得到岗位-技能需求矩阵 R；",
        "5.  由公开岗位热度与产业增长情景得到岗位预测需求指数 D，并构建上海整体区域吸纳指数 A；",
        "6.  对每个专业 p 与岗位 r 计算 Match、JSD、SkillGap、JobGap、Warning；",
        "7.  导出 Dashboard、Excel 底表、数据质量说明与课题报告。",
    ]
    table = doc.add_table(rows=1, cols=1)
    set_table_width(table, [15.6])
    set_table_borders(table)
    cell = table.rows[0].cells[0]
    set_cell_margins(cell, top=140, bottom=140, start=180, end=180)
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        style_paragraph(p, after=2, line=1.25, first_line=False)
        r = p.add_run(line)
        set_run_font(r, size=9.2 if idx else 10, bold=(idx == 0), color=BLACK, font=BODY_FONT)
    doc.add_paragraph()


def formulas() -> list[tuple[str, str, str]]:
    return [
        ("关键词证据", "q_kw(t,k)=min(1, 0.55+0.18·(n_alias(t,k)-1))", "技能名称或别名在文本中直接出现时给出强证据，多次出现快速饱和。"),
        ("向量证据", "q_vec_score(t,k)=min(0.82, 0.32+1.8·(cos(E(t),E(k))-0.12))", "当字符 n-gram TF-IDF 余弦相似度超过阈值 0.12 时，映射为保守证据分。"),
        ("融合证据", "e(t,k)=max(q_kw(t,k), q_vec_score(t,k))", "显式命中优先，向量检索补充近似表达；输出 keyword/vector 审计字段。"),
        ("专业供给矩阵", "P[p,k]=100·sum_c e(c,k)/max_k sum_c e(c,k)·conf(p)", "同一专业下课程证据按技能聚合，并根据来源可信度缩放。"),
        ("岗位需求矩阵", "R[r,k]=0.72·R0[r,k]+0.28·J[r,k]", "岗位能力标准为主，公开岗位样本技能热度为辅；无样本时使用岗位标准原型。"),
        ("供需匹配度", "Match(p,r)=100·cos(P_p,R_r)", "专业技能向量与岗位技能向量越接近，匹配度越高。"),
        ("结构偏离度", "Struct(p)=100·sqrt(JS(P_p,D)/log2)", "专业供给结构相对整体需求结构的 Jensen-Shannon 距离。"),
        ("技能缺口指数", "Gap(p,r)=sum max(R'_r-P'_p,0)·R'_r / sum R'_r", "岗位高权重技能未被课程覆盖时升高。"),
        ("专业预警指数", "Warn=0.35·(100-Match)+0.25·Struct+0.25·Gap+0.15·(100-A)", "综合匹配不足、结构偏离、技能缺口与低区域吸纳风险。"),
    ]


def build_report() -> Path:
    sources = df("sources")
    schools = df("schools")
    programs = df("programs")
    courses = df("courses")
    public_jobs = df("public_job_samples")
    skills = df("skills")
    role_skill = df("role_skill_matrix")
    program_skill = df("program_skill_matrix")
    course_skill = df("course_skill_matrix")
    job_skill_mentions = df("job_skill_mentions")
    audit = df("skill_match_audit")
    metrics = df("metrics")
    gaps = df("skill_gap_top10")
    regional = df("regional_absorption")
    role_heat = df("role_demand_heat")
    match_heatmap = df("match_heatmap")

    stats = {
        "sources": len(sources),
        "schools": len(schools),
        "programs": len(programs),
        "courses": len(courses),
        "public_jobs": len(public_jobs),
        "skills": len(skills),
        "roles": role_heat["role_category"].nunique(),
        "metrics": len(metrics),
    }
    create_algorithm_diagram(stats)
    create_step_detail_diagrams(
        stats,
        courses,
        public_jobs,
        skills,
        course_skill,
        job_skill_mentions,
        program_skill,
        role_skill,
        metrics,
        regional,
    )
    create_report_visualizations(role_heat, match_heatmap, gaps, metrics, regional)

    top_role = role_heat.sort_values("forecast_demand_index", ascending=False).iloc[0]
    top_gap = gaps.sort_values("skill_gap", ascending=False).iloc[0]
    best = metrics.sort_values("supply_demand_match_score", ascending=False).iloc[0]
    shnu = metrics[metrics["school"].astype(str).str.contains("上海师范大学", na=False)]
    shnu_top = shnu.sort_values("professional_warning_index", ascending=False).iloc[0]

    doc = Document()
    set_doc_styles(doc)

    # Cover
    add_para(
        doc,
        "上海集成电路人才供需匹配预测模型Demo课题研究报告",
        size=24,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line=False,
        after=24,
        before=145,
        font=HEAD_FONT,
    )
    add_para(
        doc,
        "Research Report on the Shanghai Integrated Circuit Talent Supply-Demand Matching and Forecasting Model Demo",
        size=15,
        bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        first_line=False,
        after=0,
        font=WESTERN_FONT,
    )

    doc.add_page_break()
    add_heading(doc, "摘要", 1)
    add_para(
        doc,
        "本报告围绕上海集成电路产业人才需求与高校人才供给之间的匹配问题，构建了一个基于公开数据的第一版预测与评估 Demo。项目当前不依赖校方或企业填报数据，而是尽可能从高校官网、公开培养方案、岗位能力标准、产业政策、公开招聘页面和数据集说明中抽取可用证据。该选择符合当前数据条件：在外部单位尚未提供结构化数据前，先形成可演示、可解释、可扩展的模型闭环。",
    )
    add_para(
        doc,
        "模型方法上，Demo 将课程、专业、岗位和产业资料转化为统一的技能证据空间。首先通过 HTML、PDF 和 Word 解析获取原始文本；然后将文本与集成电路技能词表进行关键词匹配和字符 n-gram TF-IDF 向量检索；再将课程证据聚合为专业-技能供给矩阵，将岗位标准和公开招聘证据融合为岗位-技能需求矩阵；最后计算供需匹配度、结构偏离度、技能缺口指数、岗位缺口指数、专业预警指数和区域吸纳指数。",
    )
    add_para(
        doc,
        f"当前 Demo 已采集并结构化 {len(sources)} 个公开来源、{len(programs)} 个专业或培养项目、{len(courses)} 条课程/方向线索、{len(public_jobs)} 条公开岗位样本和 {len(skills)} 个技能项，输出 {len(metrics)} 组专业-岗位指标。结果显示，公开证据下需求热度最高的岗位方向为{value(top_role['role_category'])}，预测需求指数为 {fmt_num(top_role['forecast_demand_index'])}；当前最大技能缺口为{value(top_gap['skill'])}，缺口指数为 {fmt_num(top_gap['skill_gap'])}。报告第 6 章进一步以岗位需求图、匹配热力图、技能缺口图、预警分布图和区域吸纳图呈现这些结果。所有结果适合用于课题立项展示、数据需求沟通和后续模型迭代，不宜解释为真实招聘总量或绝对缺口人数。",
    )
    add_para(doc, "关键词：集成电路；人才供需匹配；公开数据；技能向量；TF-IDF；专业预警；区域吸纳", bold=True, first_line=False)

    doc.add_page_break()
    add_toc_page(doc)
    doc.add_page_break()

    add_heading(doc, "1 引言：研究背景、问题定义与 Demo 定位", 1)
    add_heading(doc, "1.1 研究背景", 2)
    add_para(
        doc,
        "集成电路产业具有技术链条长、岗位分工细、知识更新快和产教融合要求高等特点。产业侧的人才需求并不只表现为“需要多少毕业生”，更表现为不同岗位方向对半导体物理、数字/模拟电路、Verilog/SystemVerilog/UVM、EDA 工具、CMOS 工艺、版图设计、封测测试、嵌入式与工程实践能力的差异化组合需求。高校侧的人才供给也不能简单用专业名称判断，而需要进一步观察课程体系、实践项目、校企合作与培养方向是否覆盖产业岗位所需技能。",
    )
    add_para(
        doc,
        "本项目最初目标是建立人才需求匹配分析预测模型，输出供需匹配度、结构偏离度、专业预警指数、岗位缺口、技能缺口和区域吸纳指数等指标。现实约束是：当前没有校内招生/毕业/就业去向等闭环数据，也没有企业侧全量招聘数据或已训练好的行业模型。如果第一阶段等待外部单位填报数据，启动成本高且难以形成可展示成果。因此，本 Demo 选择以公开数据为先导，先证明方法链路可行，再用结果反向推动校方和企业提供更高质量数据。",
    )
    add_heading(doc, "1.2 问题定义", 2)
    add_para(
        doc,
        "报告中的人才供需匹配问题可以形式化为：给定高校专业或培养项目集合 P、岗位方向集合 R、技能集合 K，以及公开文本证据集合 T，构造专业供给技能向量 P_p 与岗位需求技能向量 R_r，并在统一技能空间中计算每个专业 p 对每类岗位 r 的匹配程度、缺口风险和预警程度。该定义的关键在于把非结构化文本转化为结构化技能权重，而不是直接对专业名称或岗位标题做表层比对。",
    )
    add_heading(doc, "1.3 Demo 定位", 2)
    add_para(
        doc,
        "当前 Demo 是第一版可解释原型系统。它的价值在于跑通数据采集、文本抽取、技能识别、矩阵构造、指标计算和结果展示闭环；它的边界在于仍然不能声称覆盖真实全量招聘市场，也不能输出真实缺口人数。换言之，当前结果更适合解释为“基于公开证据的相对指数和风险提示”，而不是最终的政策评估或招生规模决策依据。",
    )

    add_heading(doc, "2 研究对象、目标与第一版交付判断", 1)
    add_heading(doc, "2.1 研究对象", 2)
    add_para(
        doc,
        "研究对象由三部分构成。第一是高校供给侧，重点关注上海师范大学拟建设或合作建设的集成电路相关专业，同时横向参照上海交通大学、复旦大学、华东师范大学、上海大学、上海电力大学、东华大学、上海理工大学等上海高校的公开培养信息。第二是产业需求侧，重点关注上海集成电路产业中的数字 IC 设计、模拟 IC 设计、IC 验证、工艺工程师、测试/封装工程师和 EDA/工具链工程师六类岗位方向。第三是区域吸纳侧，关注上海整体以及浦东/张江、徐汇/奉贤等相关区域的产业承接能力。",
    )
    add_heading(doc, "2.2 第一版交付判断", 2)
    add_para(
        doc,
        "从宏观角度看，当前项目可以作为第一版 Demo 交付，且与最初目标没有发生方向性偏离。最初目标关注供需匹配、结构偏离、技能缺口、专业预警和区域吸纳；当前 Demo 仍然围绕这些指标展开。变化主要体现在数据策略：由“等待外部填报数据”调整为“尽可能采集公开数据并形成可展示模型”。这一调整并非目标降低，而是在数据尚未打通前更可执行的工程路径。",
    )
    add_bullets(
        doc,
        [
            "已经完成的闭环：公开数据采集、文本解析、技能匹配、矩阵构造、指标计算、Excel 底表和静态 Dashboard 输出。",
            "仍然不足的部分：真实招生/毕业/就业去向数据、企业全量招聘需求、人工标注验证集、深度语义 embedding 模型和在线交互式系统。",
            "交付口径：可用于课题汇报、立项论证、数据需求沟通和演示，不建议作为最终预测精度或政策决策依据。",
        ]
    )

    add_heading(doc, "3 输入数据体系：来源、维度、样例与质量控制", 1)
    add_heading(doc, "3.1 数据来源范围", 2)
    add_para(
        doc,
        f"当前数据全部来自项目目录中可追溯的公开采集结果和配置文件，未使用登录后数据，也未伪造绝对招生或招聘人数。系统共记录 {len(sources)} 个公开来源，来源类型包括高校网页、公开 PDF、产业政策页面、岗位能力标准、Job-SDF 数据集说明和公开招聘页面。每个来源均保留 URL 或本地路径、用途、抓取状态、文本长度、缓存位置和可信度分值。",
    )
    source_counts = sources["type"].value_counts().reset_index()
    add_table(doc, ["来源类型", "数量", "解释"], [(row["type"], row["count"], "公开来源；用于课程、岗位、产业或方法背景抽取") for _, row in source_counts.iterrows()], [4.5, 2.0, 8.8])
    add_heading(doc, "3.2 输入表与字段含义", 2)
    add_para(
        doc,
        "模型输入不是单张表，而是一组相互关联的表。sources 表负责说明证据从哪里来；programs 和 courses 表描述高校供给侧；public_job_samples、jobs 和 role_skill_matrix 描述岗位需求侧；skills 表提供统一的技能词表；regional_absorption 表提供区域吸纳能力信号。输入表之间通过 school、program、role_category、skill_id 等字段关联，最终汇入统一的技能空间。",
    )
    add_table(
        doc,
        ["输入表", "当前规模", "关键字段", "样例"],
        [
            ("sources", len(sources), "source_id, type, status, confidence_score, url_or_path", f"{value(sources.iloc[0]['name'])}；状态 {value(sources.iloc[0]['status'])}"),
            ("programs", len(programs), "school, program, level, confidence, course_count", f"{value(programs.iloc[0]['school'])} - {value(programs.iloc[0]['program'])}"),
            ("courses", len(courses), "course_name, course_description, program, source_id", f"{value(courses.iloc[0]['course_name'])}"),
            ("public_job_samples", len(public_jobs), "job_title, role_category, company, extracted_skills", f"{value(public_jobs.iloc[0]['job_title'])} -> {value(public_jobs.iloc[0]['role_category'])}"),
            ("skills", len(skills), "skill, aliases, category, value_chain", f"{value(skills.iloc[0]['skill'])}；{value(skills.iloc[0]['category'])}"),
            ("role_skill_matrix", len(role_skill), "role_category, skill_id, weight, source", f"{value(role_skill.iloc[0]['role_category'])} - {value(role_skill.iloc[0]['skill'])}"),
        ],
        [3.3, 2.0, 5.3, 5.1],
    )
    add_heading(doc, "3.3 数据质量控制", 2)
    add_para(
        doc,
        "数据质量控制采用“不中断流程、保留证据状态”的策略。若公开网页或 PDF 抓取失败，流程不会直接终止，而是记录 failed、cached 或 hint_only 状态；若文本抽取过短，则标注 warning；若来源可信度较低，则在后续供给矩阵构造中通过 confidence 缩放。这样的设计保证 Demo 可以在公开数据不稳定的环境下持续运行，同时使每个结论都能回溯到来源状态。",
    )

    add_heading(doc, "4 模型方法：从输入数据到输出指标的算法过程", 1)
    add_heading(doc, "4.1 总体模型结构", 2)
    add_para(
        doc,
        "模型核心不是把所有文本直接送入一个黑箱神经网络，而是采用可解释的分层结构：数据层负责采集和缓存公开证据，文本编码层负责把非结构化文本转化为可比较的向量表示，技能证据层负责识别文本中的技能信号，矩阵构造层负责把技能证据聚合为专业供给和岗位需求，指标输出层负责生成面向决策的分数。该结构保留了未来升级为深度语义模型的接口：只要替换文本编码层 E(·)，后续矩阵和指标头仍可复用。",
    )
    add_heading(doc, "4.2 算法结构图", 2)
    add_para(
        doc,
        "图 1 给出了更接近算法论文表达方式的结构图。左侧是多源输入，中间是文本编码、技能证据和矩阵构造，右侧是指标输出头。该图强调一个关键过程：模型并非直接由“学校名称”预测“预警指数”，而是先把课程和岗位文本投影到同一技能空间，再通过相似度、距离、缺口和加权集成公式生成指标。",
    )
    doc.add_picture(str(ALGORITHM_IMAGE), width=Inches(6.45))
    add_caption(doc, "图 1  公开数据驱动的人才供需匹配指标生成算法结构图")

    add_heading(doc, "4.3 五个步骤的细化过程", 2)
    add_para(
        doc,
        "为避免主图停留在概念层面，本节把五个核心步骤分别展开。每张细化图都采用“输入样例—模型处理—输出结果”的结构，并尽量使用当前 Demo 已经采集到的真实课程、岗位、技能或指标案例。这样可以更直观地说明：模型并不是一次性给出结论，而是沿着数据标准化、文本编码、技能证据、矩阵构造和指标输出五个层级逐步生成结果。",
    )

    add_heading(doc, "4.3.1 Step 1：输入数据 X", 3)
    add_para(
        doc,
        "第一步解决“数据从哪里来、以什么形式进入模型”的问题。公开网页、课程线索、招聘文本、岗位能力标准、技能词表和区域产业信号原本格式各不相同，模型先把它们统一为带有 source_id、text、owner、type、status 和 confidence 的证据记录。图 2 中的案例来自上师大课程/合作线索、上海华力岗位线索、技能词表和浦东/张江区域信号。",
    )
    doc.add_picture(str(STEP_DETAIL_IMAGES[0]), width=Inches(6.45))
    add_caption(doc, "图 2  Step 1 输入数据 X 的标准化过程")

    add_heading(doc, "4.3.2 Step 2：文本编码 E(·)", 3)
    add_para(
        doc,
        "第二步把中文课程和岗位文本转化为可比较的向量。当前 Demo 使用可解释的字符 n-gram TF-IDF 作为基线编码器：文本先经过清洗、切分和关键词归一，再形成向量 z_t。后续如果接入 BGE、text2vec 或 Sentence-BERT，替换的是图 3 中的 E(·) 编码器，后续技能证据、矩阵和指标头无需推倒重来。",
    )
    doc.add_picture(str(STEP_DETAIL_IMAGES[1]), width=Inches(6.45))
    add_caption(doc, "图 3  Step 2 文本编码 E(·) 的处理过程")

    add_heading(doc, "4.3.3 Step 3：技能证据 e(t,k)", 3)
    add_para(
        doc,
        "第三步把文本片段映射到统一技能词表。模型同时计算两类证据：一类是关键词和别名的显式命中 q_kw，另一类是文本向量与技能描述的近邻相似度 q_vec。最终技能证据 e(t,k) 取两者的较强信号，并保留 match_method 作为审计字段。图 4 用“芯片设计与制造实践”映射到“芯片设计流程”等技能的例子展示了这个融合过程。",
    )
    doc.add_picture(str(STEP_DETAIL_IMAGES[2]), width=Inches(6.45))
    add_caption(doc, "图 4  Step 3 技能证据 e(t,k) 的融合过程")

    add_heading(doc, "4.3.4 Step 4：供需矩阵 P/R/D/A", 3)
    add_para(
        doc,
        "第四步把离散技能证据聚合为矩阵。课程侧证据按专业聚合，形成高校供给矩阵 P[p,k]。需求侧并不是用“上海师范大学”或某个专业名称去搜索岗位，而是先独立构建六类岗位的需求画像：岗位能力标准给出基础权重 R0[r,k]，数字 IC、模拟 IC、验证、工艺、封测和 EDA 等公开招聘文本形成岗位技能热度 J[r,k]，再按 R[r,k]=0.72R0[r,k]+0.28J[r,k] 融合。公开岗位热度和产业增长信号形成 D，区域产业、岗位和薪资信号形成 A。图 5 展示的是上师大供给向量与一个已经独立形成的工艺工程师需求向量在同一技能空间中的对齐，而不是按学校定向生成需求。",
    )
    doc.add_picture(str(STEP_DETAIL_IMAGES[3]), width=Inches(6.45))
    add_caption(doc, "图 5  Step 4 供需矩阵 P/R/D/A 的构造过程")

    add_heading(doc, "4.3.5 Step 5：指标输出 Y", 3)
    add_para(
        doc,
        "第五步是面向决策的指标输出。此时模型不再读取原始网页文本，而是读取供给矩阵、需求矩阵、需求热度和区域吸纳信号，分别进入匹配度、结构偏离、技能缺口、岗位缺口、专业预警和区域吸纳等指标头。图 6 以上海师范大学与 IC 验证方向为例，展示了矩阵输入如何被转换为 Dashboard、Excel 和报告中的结果。",
    )
    doc.add_picture(str(STEP_DETAIL_IMAGES[4]), width=Inches(6.45))
    add_caption(doc, "图 6  Step 5 指标输出 Y 的生成过程")

    add_heading(doc, "4.4 符号定义", 2)
    add_table(
        doc,
        ["符号", "含义", "当前 Demo 维度"],
        [
            ("S", "公开数据源集合", f"|S|={len(sources)}"),
            ("K", "集成电路技能集合", f"|K|={len(skills)}"),
            ("P", "高校专业或培养项目集合", f"|P|={len(programs)}"),
            ("R", "岗位方向集合", f"|R|={role_heat['role_category'].nunique()}"),
            ("C_p", "专业 p 下的课程/方向/实践文本集合", f"课程线索 {len(courses)} 条"),
            ("J_r", "岗位方向 r 下的公开招聘文本集合", f"公开岗位样本 {len(public_jobs)} 条"),
            ("P[p,k]", "专业 p 对技能 k 的供给权重", f"{len(program_skill)} 条矩阵记录"),
            ("R[r,k]", "岗位 r 对技能 k 的需求权重", f"{len(role_skill)} 条矩阵记录"),
        ],
        [2.3, 7.2, 5.8],
    )

    add_heading(doc, "4.5 算法步骤", 2)
    add_algorithm_block(doc)
    add_para(
        doc,
        "该算法的可审计性体现在两点。第一，每条技能证据都保留 keyword、vector 或 keyword+vector 的匹配方式，当前 skill_match_audit 表共有 "
        f"{len(audit)} 条证据记录，其中 keyword {int((audit['match_method']=='keyword').sum())} 条，vector {int((audit['match_method']=='vector').sum())} 条，keyword+vector {int((audit['match_method']=='keyword+vector').sum())} 条。第二，指标计算不依赖不可解释的端到端预测，而是由矩阵和公式逐步生成，因此可以定位某个预警指数升高究竟来自匹配不足、结构偏离、技能缺口还是区域吸纳风险。",
    )

    add_heading(doc, "4.6 关键公式", 2)
    add_table(doc, ["环节", "公式/口径", "解释"], formulas(), [3.2, 5.8, 6.3], font_size=8.2)

    add_heading(doc, "4.7 从输入到输出的转换示例", 2)
    add_para(
        doc,
        f"以上师大当前公开证据与 {value(shnu_top['role_category'])} 岗位方向为例，模型首先从上师大相关公开文本中抽取课程、合作建设和专业建设线索，并与技能词表匹配，形成上师大专业的技能供给向量。随后，模型从岗位能力标准和公开岗位样本中形成 {value(shnu_top['role_category'])} 的技能需求向量。两类向量在同一技能空间中比较后，得到匹配度 {fmt_num(shnu_top['supply_demand_match_score'])}、技能缺口 {fmt_num(shnu_top['skill_gap_index'])} 和专业预警指数 {fmt_num(shnu_top['professional_warning_index'])}。",
    )
    add_para(
        doc,
        "该结果不应被简单理解为上师大真实培养能力不足，而应理解为“公开证据不足 + 岗位技能需求较强”共同导致的风险提示。如果后续补充了更完整的课程大纲、实验项目、校企联合课程、流片实践、EDA 实训和毕业生就业去向，专业供给向量会随之更新，匹配度和预警指数也会发生变化。这正是 Demo 的实际用途：把抽象的数据需求转化为可解释的补证方向。",
    )

    add_heading(doc, "5 指标体系：定义、公式与解释边界", 1)
    add_para(
        doc,
        "指标体系分为三类。第一类是匹配指标，用于判断高校课程供给和岗位技能需求是否相近；第二类是缺口与风险指标，用于发现岗位需求强但课程覆盖不足的方向；第三类是区域与预测指标，用于表达上海产业吸纳能力和岗位方向需求热度。所有指标均缩放到 0-100 区间，以便在 Dashboard 和 Excel 中统一展示。",
    )
    add_table(
        doc,
        ["指标", "输入", "输出含义", "解释边界"],
        [
            ("供需匹配度", "P[p,k], R[r,k]", "专业与岗位方向的技能相似程度", "高分表示技能结构接近，不代表就业率"),
            ("结构偏离度", "P[p,k], 总需求向量 D[k]", "专业技能结构相对整体需求结构的偏离", "高分表示结构差异大，不直接等于质量差"),
            ("技能缺口指数", "P[p,k], R[r,k]", "岗位高权重技能未被课程覆盖的程度", "用于定位补课方向，不等于具体人数缺口"),
            ("岗位缺口指数", "forecast_demand_index, match", "需求热度高且匹配不足的风险", "当前仅为指数，不输出绝对岗位数量"),
            ("专业预警指数", "匹配、偏离、缺口、区域风险", "综合风险提示", "适合排序和预警，不适合作为单一考核指标"),
            ("区域吸纳指数", "产业、岗位、薪资信号", "区域承接相关人才的能力", "首版采用公开信号，不替代统计口径"),
        ],
        [3.0, 4.0, 4.3, 4.0],
    )

    add_heading(doc, "6 实验运行结果与当前 Demo 输出", 1)
    add_heading(doc, "6.1 数据运行规模", 2)
    add_para(
        doc,
        f"当前 Demo 已生成 {len(metrics)} 组专业-岗位组合指标、{len(course_skill)} 条课程技能矩阵记录、{len(program_skill)} 条专业技能矩阵记录、{len(job_skill_mentions)} 条公开岗位技能提及记录和 {len(audit)} 条技能匹配审计记录。Excel 工作簿包含 raw、processed、matrix、metrics、sources 等类型的 sheet，Dashboard 则以静态 HTML 方式展示总览、热力图、技能缺口、岗位热度和数据质量。",
    )
    add_heading(doc, "6.2 岗位需求热度", 2)
    add_para(
        doc,
        f"图 7 将当前需求基线、情景预测值和公开招聘样本量放在同一视图中。{value(top_role['role_category'])}的预测需求指数最高，达到 {fmt_num(top_role['forecast_demand_index'])}；工艺工程师同样处于高位。深色条表示预测需求指数，浅色条表示模型预设的当前需求基线，岗位名称下方同时给出支撑该方向的公开招聘样本量。由此可以区分“岗位原型本身重要”与“近期公开招聘证据较多”两种信号。需要注意，样本来自可访问的公开页面，图中排序只能作为相对需求优先级，不能换算为招聘人数。",
    )
    doc.add_picture(str(REPORT_CHART_IMAGES[0]), width=Inches(6.45))
    add_caption(doc, "图 7  六类岗位需求指数、情景预测值与公开招聘样本量")
    add_table(
        doc,
        ["岗位方向", "公开岗位样本", "公开岗位热度", "预测需求指数", "置信度"],
        [
            (
                value(row["role_category"]),
                fmt_num(row["public_job_samples"]),
                fmt_num(row["open_job_heat_index"]),
                fmt_num(row["forecast_demand_index"]),
                value(row["forecast_confidence"]),
            )
            for _, row in role_heat.sort_values("forecast_demand_index", ascending=False).iterrows()
        ],
        [3.6, 2.2, 2.7, 2.7, 4.4],
    )
    add_para(
        doc,
        f"从岗位方向看，{value(top_role['role_category'])}的预测需求指数最高，公开岗位样本为 {fmt_num(top_role['public_job_samples'])} 条。这里的预测需求指数由公开岗位热度和产业增长情景基线融合得到，其含义是相对热度，不是岗位招聘绝对数量。",
    )

    add_heading(doc, "6.3 技能缺口", 2)
    add_para(
        doc,
        f"图 8 从技能层面比较岗位需求权重与高校平均供给权重。{value(top_gap['skill'])}的需求权重为 {fmt_num(top_gap['demand_weight'])}，而当前十个培养项目的平均公开供给权重仅为 {fmt_num(top_gap['avg_supply_weight'])}，因而形成 {fmt_num(top_gap['skill_gap'])} 的最大缺口。Verilog、时序分析、良率提升和 RTL 设计也位于缺口前列。这里的“平均供给”只统计公开培养方案和课程文本中可以识别到的证据，因此图形首先回答的是“公开课程证据在哪些技能上明显弱于岗位需求”，而不是断言学校实际没有相应教学。",
    )
    doc.add_picture(str(REPORT_CHART_IMAGES[2]), width=Inches(6.45))
    add_caption(doc, "图 8  技能需求权重、平均供给权重与缺口 Top10")
    add_table(
        doc,
        ["技能", "类别", "公开岗位提及", "需求权重", "平均供给", "缺口指数"],
        [
            (
                value(row["skill"]),
                value(row["category"]),
                fmt_num(row["public_job_mentions"]),
                fmt_num(row["demand_weight"]),
                fmt_num(row["avg_supply_weight"]),
                fmt_num(row["skill_gap"]),
            )
            for _, row in gaps.head(10).iterrows()
        ],
        [2.5, 3.3, 2.4, 2.3, 2.3, 2.3],
    )
    add_para(
        doc,
        f"技能缺口结果显示，当前公开证据下最突出的缺口是{value(top_gap['skill'])}。该结果由岗位侧需求权重、公开岗位提及热度和高校课程平均覆盖共同决定。它对后续课程建设的启发是：优先补充高需求、低供给、可通过课程或实践训练增强的技能模块，而不是平均扩充所有课程。",
    )

    add_heading(doc, "6.4 专业-岗位匹配案例", 2)
    add_para(
        doc,
        f"图 9 将 {len(programs)} 个培养项目与六类岗位的匹配结果完整展开。最深色单元格是{value(best['school'])}的{value(best['program'])}与{value(best['role_category'])}，匹配度为 {fmt_num(best['supply_demand_match_score'])}。热力图的价值不只在于寻找最高分，还在于识别每个培养项目更接近哪一类产业岗位：例如封装类培养项目更容易在测试/封装方向出现高值，而覆盖工艺、器件或制造实践的项目更容易接近工艺岗位。横向比较应始终与课程证据数量和来源可信度一起解读。",
    )
    doc.add_picture(str(REPORT_CHART_IMAGES[1]), width=Inches(6.45))
    add_caption(doc, "图 9  上海高校培养项目与六类岗位方向供需匹配热力图")
    add_table(
        doc,
        ["学校", "专业/项目", "岗位方向", "匹配度", "技能缺口", "预警指数"],
        [
            (
                value(row["school"]),
                value(row["program"]),
                value(row["role_category"]),
                fmt_num(row["supply_demand_match_score"]),
                fmt_num(row["skill_gap_index"]),
                fmt_num(row["professional_warning_index"]),
            )
            for _, row in metrics.sort_values("supply_demand_match_score", ascending=False).head(8).iterrows()
        ],
        [2.4, 4.4, 3.0, 2.0, 2.0, 2.0],
    )
    add_para(
        doc,
        f"公开证据下匹配度最高的组合为{value(best['school'])}的{value(best['program'])}对{value(best['role_category'])}，匹配度为 {fmt_num(best['supply_demand_match_score'])}。该结果说明，课程或培养项目文本中若包含与岗位技能原型高度一致的能力点，模型会给出更高匹配分数。",
    )

    add_heading(doc, "6.5 上师大当前画像", 2)
    add_para(
        doc,
        "上师大的结果需要谨慎解释。由于当前上师大公开课程和培养方案文本仍有限，模型更可能捕捉到“公开证据不足”而不是真实培养能力不足。因此，上师大当前画像更适合作为补充数据和完善课程证据的工作清单，而不适合作为能力评价结论。",
    )
    add_table(
        doc,
        ["岗位方向", "匹配度", "技能缺口", "预警指数", "预测需求指数"],
        [
            (
                value(row["role_category"]),
                fmt_num(row["supply_demand_match_score"]),
                fmt_num(row["skill_gap_index"]),
                fmt_num(row["professional_warning_index"]),
                fmt_num(row["forecast_demand_index"]),
            )
            for _, row in shnu.iterrows()
        ],
        [4.2, 2.8, 2.8, 2.8, 2.8],
    )
    add_para(
        doc,
        f"当前公开证据下，上师大预警最高方向为{value(shnu_top['role_category'])}，预警指数 {fmt_num(shnu_top['professional_warning_index'])}。建议后续优先补齐数字 IC、IC 验证、EDA 工具、工程实践和校企项目相关证据。",
        bold=True,
    )

    add_heading(doc, "6.6 专业预警的跨岗位分布", 2)
    add_para(
        doc,
        "图 10 汇总每个培养项目在六类岗位方向上的专业预警指数。横线两端分别是该项目的最低和最高预警，圆点是六类岗位平均值；上海师范大学用橙色突出。与只展示单个最高预警相比，区间图可以判断风险是集中在少数岗位，还是在多个岗位方向上普遍偏高。当前上师大区间整体较高，主要原因仍是课程和培养方案公开证据较少，导致匹配不足与技能缺口同时抬升，因此该图更适合作为数据补全和课程证据建设的优先级工具。",
    )
    doc.add_picture(str(REPORT_CHART_IMAGES[3]), width=Inches(6.45))
    add_caption(doc, "图 10  各培养项目专业预警指数的岗位方向分布")

    add_heading(doc, "6.7 区域人才吸纳能力", 2)
    add_para(
        doc,
        f"图 11 将区域吸纳综合指数与产业、岗位、薪资三类公开信号并列展示。上海整体为 {fmt_num(regional.iloc[0]['regional_absorption_index'])}，浦东/张江为 {fmt_num(regional[regional['region'].astype(str).str.contains('浦东', na=False)].iloc[0]['regional_absorption_index'])}，显著高于其他样本区域，反映产业集聚和岗位承接信号更强。徐汇/奉贤的结果相对较低，并不意味着上师大学生只能在该区域就业；模型将上海整体和浦东/张江作为主要产业吸纳地，徐汇/奉贤更多代表培养端所在地。区域指数仍是基于公开材料的相对评分，后续需要用企业地理分布、薪资样本和毕业就业落点进行校准。",
    )
    doc.add_picture(str(REPORT_CHART_IMAGES[4]), width=Inches(6.45))
    add_caption(doc, "图 11  上海区域人才吸纳指数及其公开信号构成")

    add_heading(doc, "7 项目产物、使用场景与交付边界", 1)
    add_para(
        doc,
        "当前项目产物包括静态 Dashboard、Excel 数据底表、数据质量说明、一键生成与打开 App、以及本课题研究报告。Dashboard 适合汇报展示，Excel 适合审计底层数据，data_quality.md 适合说明来源状态和缺失项，本报告适合解释方法论和模型结构。四类产物共同构成第一版 Demo 的交付包。",
    )
    add_para(
        doc,
        "项目已在 GitHub 公开开源。开源地址：https://github.com/Re20Cboy/SH-IC-Talent-Supply-Demand-Matching。仓库提供模型源码、公开来源配置、技能词表、聚合指标、静态 Dashboard、报告生成脚本、MIT License 和自动化测试配置；第三方网页原文缓存、本地需求文档、招聘联系信息及完整 Excel 底表不纳入公开仓库。",
        bold=True,
        first_line=False,
    )
    add_table(
        doc,
        ["产物", "路径/形式", "用途"],
        [
            ("Dashboard", "outputs/demo_report.html", "展示总览结论、岗位热度、匹配热力图、技能缺口和公开岗位样本"),
            ("Excel 底表", "outputs/talent_supply_demand_demo.xlsx", "保存原始来源、处理表、矩阵表、指标表、方法说明"),
            ("数据质量说明", "outputs/data_quality.md", "说明来源、状态、可信度、缺失项和解释边界"),
            ("一键启动", "一键生成Demo.app / 打开Dashboard.app", "降低非技术用户运行和查看 Demo 的成本"),
            ("课题研究报告", "本 Word 文档", "用于课题汇报、方法解释和后续数据争取"),
        ],
        [3.2, 5.2, 7.0],
    )
    add_para(
        doc,
        "交付边界必须明确：第一版 Demo 可以证明模型链路和展示价值，但不应承诺预测精度最优；可以输出岗位缺口指数，但不输出真实岗位缺口人数；可以定位课程证据缺口，但不直接判定某专业真实培养质量。",
    )

    add_heading(doc, "8 局限性与下一阶段工作计划", 1)
    add_heading(doc, "8.1 当前局限性", 2)
    add_bullets(
        doc,
        [
            "供给规模缺失：目前没有稳定的招生人数、毕业人数、毕业去向、留沪率和就业岗位分布，因此无法测算人数层面的供需缺口。",
            "需求规模非全量：公开招聘样本来自可访问网页和公开线索，不能代表上海集成电路全量岗位需求。",
            "语义模型仍轻量：当前使用字符 n-gram TF-IDF 向量检索，可处理近似表达，但尚未接入 BGE、text2vec 或 Sentence-BERT 等深度 embedding 模型。",
            "缺少人工验证集：岗位-技能、课程-技能匹配尚缺少专家标注样本，因此无法报告准确率、召回率和一致性评估。",
            "区域吸纳仍为公开信号指数：尚未接入企业空间分布、薪资统计、人才流动和就业落点等更强数据。",
        ]
    )
    add_heading(doc, "8.2 下一阶段计划", 2)
    add_numbered(
        doc,
        [
            "扩展公开招聘样本：持续抓取企业官网、校园招聘、政府专场、招聘平台公开页和产业园区招聘信息，形成更稳定的岗位时间序列。",
            "补强高校供给数据：抓取招生计划、就业质量报告、培养方案 PDF、课程大纲、实验实践项目和校企合作新闻，减少“公开证据不足”误差。",
            "接入深度语义检索：将当前 E(·) 从字符 TF-IDF 升级为中文 embedding 模型，并保留关键词证据作为可解释约束。",
            "建立人工标注验证集：抽样标注课程-技能、岗位-技能和岗位类别，用于评估匹配准确性和调整阈值。",
            "建设交互式 Dashboard：增加学校、岗位、技能、区域和时间维度筛选，并支持在线重新计算和结果追踪。",
        ]
    )

    add_heading(doc, "9 结论与建议", 1)
    add_para(
        doc,
        "本项目已经达到第一版 Demo 交付条件。它在没有校方和企业私有数据的条件下，基于公开数据形成了可追溯、可解释、可运行的模型闭环。与最初目标相比，核心指标体系没有明显偏离，主要变化是数据获取策略从外部填报转为公开数据自动采集。该变化降低了启动门槛，也更利于尽快形成演示成果和争取后续数据合作。",
    )
    add_para(
        doc,
        "从技术角度看，当前模型的核心贡献是建立了统一技能空间，并把课程文本、岗位文本、岗位能力标准和产业信号转化为矩阵与指标。尤其是技能证据层和指标输出头，使得每个匹配度、缺口和预警值都可以回溯到具体技能和数据来源。这种可解释性对于课题早期比黑箱预测更重要，因为它能帮助使用方理解“为什么预警”“缺什么技能”“需要补什么数据”。",
    )
    add_para(
        doc,
        "从应用角度看，建议将第一版 Demo 用于三类场景：一是课题汇报与立项展示，证明技术路线可行；二是校内数据协调，明确需要哪些招生、课程、就业和实践数据；三是企业沟通，展示公开数据下的岗位需求画像，争取企业提供更精确的岗位能力和招聘计划。后续一旦补充真实供给规模和更完整需求数据，即可从指数型 Demo 升级为更接近真实决策的预测模型。",
    )

    add_heading(doc, "参考依据", 1)
    add_table(
        doc,
        ["序号", "名称", "用途", "链接"],
        [
            ("[1]", "科技部：科技报告标准", "报告结构与科技报告规范参考", "https://www.most.gov.cn/ztzl/jlkjbg/kjbgxxjl/201409/t20140915_115564.html"),
            ("[2]", "GB/T 7713.3-2014《科学技术报告编写规则》公开 PDF", "前置、正文、结论与建议等结构参考", "https://lib.tsinghua.edu.cn/wj/GBT7713_3-2014.pdf"),
            ("[3]", "浙江科技报告共享服务系统：GB/T 7713.3-2014 说明", "科技报告构成要素参考", "https://kjbg.kjt.zj.gov.cn/standard/detail?arid=4587"),
            ("[4]", "项目输出数据质量说明", "当前 Demo 数据来源、状态与限制", "outputs/data_quality.md"),
        ],
        [1.2, 4.5, 4.2, 5.6],
        font_size=7.0,
        compact=True,
    )

    doc.save(OUTPUT_DOCX)
    return OUTPUT_DOCX


if __name__ == "__main__":
    print(build_report())
