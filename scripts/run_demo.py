#!/usr/bin/env python3
"""
Shanghai IC talent supply-demand matching demo.

This script intentionally avoids non-bundled dependencies. It fetches public
sources, extracts text, builds a first-pass IC skill taxonomy model, calculates
matching/risk indicators, and exports CSV, Excel, HTML, and data-quality notes.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import html as html_escape
import json
import math
import os
import re
import ssl
import sys
import textwrap
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from urllib.error import HTTPError, URLError
from urllib.parse import urlparse
from urllib.request import Request, urlopen

import numpy as np
import pandas as pd
from docx import Document
from lxml import html as lxml_html
from openpyxl import load_workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from pypdf import PdfReader

try:
    import pdfplumber
except Exception:  # pragma: no cover - pypdf fallback is used.
    pdfplumber = None


ROOT = Path(__file__).resolve().parents[1]
CONFIG_DIR = ROOT / "config"
RAW_DIR = ROOT / "data" / "raw"
PROCESSED_DIR = ROOT / "data" / "processed"
OUTPUT_DIR = ROOT / "outputs"
SOURCES_PATH = CONFIG_DIR / "sources.json"
SKILL_PATH = CONFIG_DIR / "skill_taxonomy.csv"


ROLE_PROFILES = [
    {
        "role_id": "R001",
        "role_category": "数字 IC 设计",
        "title": "数字 IC 设计工程师",
        "value_chain": "设计",
        "current_demand_index": 84,
        "direction_factor": 1.05,
        "skills": {
            "S011": 90,
            "S017": 78,
            "S020": 92,
            "S022": 68,
            "S023": 70,
            "S028": 62,
            "S030": 55,
            "S046": 52,
            "S050": 55,
            "S033": 42,
        },
    },
    {
        "role_id": "R002",
        "role_category": "模拟 IC 设计",
        "title": "模拟 IC 设计工程师",
        "value_chain": "设计",
        "current_demand_index": 78,
        "direction_factor": 0.95,
        "skills": {
            "S001": 50,
            "S002": 64,
            "S004": 72,
            "S012": 95,
            "S013": 50,
            "S014": 78,
            "S025": 68,
            "S026": 50,
            "S027": 78,
            "S028": 58,
            "S046": 44,
        },
    },
    {
        "role_id": "R003",
        "role_category": "IC 验证",
        "title": "IC 验证工程师",
        "value_chain": "验证",
        "current_demand_index": 81,
        "direction_factor": 1.08,
        "skills": {
            "S011": 52,
            "S017": 80,
            "S018": 90,
            "S019": 92,
            "S020": 55,
            "S021": 94,
            "S022": 42,
            "S028": 52,
            "S031": 45,
            "S033": 65,
            "S051": 58,
        },
    },
    {
        "role_id": "R004",
        "role_category": "工艺工程师",
        "title": "集成电路工艺工程师",
        "value_chain": "制造",
        "current_demand_index": 88,
        "direction_factor": 1.12,
        "skills": {
            "S001": 62,
            "S002": 70,
            "S003": 45,
            "S005": 95,
            "S006": 72,
            "S007": 70,
            "S008": 68,
            "S009": 55,
            "S010": 68,
            "S041": 64,
            "S042": 58,
            "S052": 52,
        },
    },
    {
        "role_id": "R005",
        "role_category": "测试/封装工程师",
        "title": "集成电路测试与封装工程师",
        "value_chain": "封测",
        "current_demand_index": 76,
        "direction_factor": 0.98,
        "skills": {
            "S010": 55,
            "S030": 45,
            "S035": 42,
            "S038": 92,
            "S039": 95,
            "S040": 78,
            "S043": 55,
            "S051": 72,
        },
    },
    {
        "role_id": "R006",
        "role_category": "EDA/工具链工程师",
        "title": "EDA 与设计自动化工程师",
        "value_chain": "EDA/IP",
        "current_demand_index": 80,
        "direction_factor": 1.15,
        "skills": {
            "S022": 70,
            "S023": 70,
            "S024": 65,
            "S026": 62,
            "S028": 95,
            "S032": 68,
            "S033": 78,
            "S034": 72,
            "S050": 68,
            "S054": 92,
        },
    },
]


REGION_SIGNALS = [
    {
        "region": "上海整体",
        "industry_signal": 95,
        "job_signal": 85,
        "salary_signal": 75,
        "source_basis": "市级规划、2025电子信息产业事件、Job-SDF/公开岗位数据集背景",
    },
    {
        "region": "浦东/张江",
        "industry_signal": 92,
        "job_signal": 82,
        "salary_signal": 78,
        "source_basis": "张江集成电路园区、浦东产业集聚公开信息、上师大-华力合作背景",
    },
    {
        "region": "闵行",
        "industry_signal": 72,
        "job_signal": 62,
        "salary_signal": 68,
        "source_basis": "交大/华东师大相关培养资源与上海产业链外溢",
    },
    {
        "region": "普陀/长风",
        "industry_signal": 66,
        "job_signal": 58,
        "salary_signal": 62,
        "source_basis": "华东师大集成电路学院/产业学院公开信息",
    },
    {
        "region": "宝山/嘉定",
        "industry_signal": 68,
        "job_signal": 56,
        "salary_signal": 60,
        "source_basis": "上海大学微电子学院产教融合与中试线公开信息",
    },
    {
        "region": "徐汇/奉贤",
        "industry_signal": 58,
        "job_signal": 48,
        "salary_signal": 58,
        "source_basis": "上师大培养端所在区域，需求侧主要依托上海全域吸纳",
    },
]


def log(message: str) -> None:
    print(f"[demo] {message}", flush=True)


def ensure_dirs() -> None:
    for path in [RAW_DIR, PROCESSED_DIR, OUTPUT_DIR, CONFIG_DIR]:
        path.mkdir(parents=True, exist_ok=True)


def read_json(path: Path) -> Any:
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_.-]+", "_", value).strip("_")
    return cleaned or hashlib.sha1(value.encode("utf-8")).hexdigest()[:12]


def normalize_space(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def source_url(source: Dict[str, Any]) -> str:
    return source.get("url") or source.get("path") or ""


def source_confidence(source: Dict[str, Any]) -> Tuple[str, int]:
    configured = str(source.get("confidence", "")).lower()
    if configured in {"high", "medium", "low"}:
        return configured, {"high": 90, "medium": 70, "low": 45}[configured]
    source_type = source.get("type", "")
    if source_type in {"local_docx", "standard_pdf", "industry_page", "school_pdf"}:
        return "high", 90
    if source_type in {"school_page", "job_dataset_page"}:
        return "medium", 75
    if source_type == "job_page":
        return "medium", 65
    return "medium", 60


def url_extension(url: str, content_type: str) -> str:
    lower_type = (content_type or "").lower()
    if "pdf" in lower_type:
        return ".pdf"
    if "html" in lower_type:
        return ".html"
    if "plain" in lower_type or "markdown" in lower_type:
        return ".txt"
    path = urlparse(url).path.lower()
    if path.endswith(".pdf"):
        return ".pdf"
    if path.endswith(".md"):
        return ".md"
    if path.endswith(".txt"):
        return ".txt"
    return ".html"


def fetch_public_url(url: str, timeout: int = 25) -> Tuple[bytes, str]:
    request = Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 talent-supply-demand-demo/0.1",
            "Accept": "text/html,application/pdf,text/plain,*/*",
        },
    )
    context = ssl.create_default_context()
    try:
        with urlopen(request, timeout=timeout, context=context) as response:
            return response.read(), response.headers.get("Content-Type", "")
    except Exception:
        # Some older public sites have certificate-chain quirks. This fallback
        # only changes verification behavior; it does not bypass auth walls.
        with urlopen(request, timeout=timeout, context=ssl._create_unverified_context()) as response:
            return response.read(), response.headers.get("Content-Type", "")


def extract_docx_text(path: Path) -> str:
    doc = Document(path)
    chunks: List[str] = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            chunks.append(text)
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
            if row_text:
                chunks.append(row_text)
    return "\n".join(chunks)


def extract_html_text(raw_bytes: bytes) -> str:
    doc = lxml_html.fromstring(raw_bytes)
    for bad in doc.xpath("//script|//style|//noscript"):
        bad.drop_tree()
    lines = [normalize_space(line) for line in doc.text_content().splitlines()]
    return "\n".join(line for line in lines if line)


def extract_pdf_text(path: Path) -> str:
    chunks: List[str] = []
    if pdfplumber is not None:
        try:
            with pdfplumber.open(str(path)) as pdf:
                for page in pdf.pages:
                    text = page.extract_text() or ""
                    if text.strip():
                        chunks.append(text)
        except Exception:
            chunks = []
    if chunks:
        return "\n".join(chunks)

    reader = PdfReader(str(path))
    for page in reader.pages:
        text = page.extract_text() or ""
        if text.strip():
            chunks.append(text)
    return "\n".join(chunks)


def cache_and_extract_sources(sources: List[Dict[str, Any]]) -> Tuple[pd.DataFrame, Dict[str, str]]:
    records: List[Dict[str, Any]] = []
    raw_texts: Dict[str, str] = {}

    for source in sources:
        source_id = source["id"]
        source_type = source["type"]
        confidence_label, confidence_score = source_confidence(source)
        text_path = RAW_DIR / f"{safe_filename(source_id)}.txt"
        raw_path = ""
        status = "ok"
        error = ""
        content_type = ""
        text = ""

        try:
            if source_type == "local_docx":
                local_path = ROOT / source["path"]
                if local_path.exists():
                    text = extract_docx_text(local_path)
                    raw_path = source["path"]
                else:
                    text = normalize_space(str(source.get("fallback_text", "")))
                    status = "fallback" if text else "failed"
                    error = (
                        "local requirement document not distributed; used configured fallback summary"
                        if text
                        else "local requirement document missing"
                    )
            else:
                raw_bytes, content_type = fetch_public_url(source["url"])
                ext = url_extension(source["url"], content_type)
                binary_path = RAW_DIR / f"{safe_filename(source_id)}{ext}"
                binary_path.write_bytes(raw_bytes)
                raw_path = str(binary_path)
                if ext == ".pdf":
                    text = extract_pdf_text(binary_path)
                elif ext in {".txt", ".md"}:
                    text = raw_bytes.decode("utf-8", errors="ignore")
                else:
                    text = extract_html_text(raw_bytes)

            text = text.replace("\u3000", " ")
            text = "\n".join(
                line for line in (normalize_space(line) for line in text.splitlines()) if line
            )
            text_path.write_text(text, encoding="utf-8")
            if len(text) < 50:
                status = "warning"
                error = "extracted text is short; source may be image-based, blocked, or content-light"
        except (HTTPError, URLError, TimeoutError, OSError, Exception) as exc:
            status = "failed"
            error = f"{type(exc).__name__}: {exc}"
            cached_text = text_path.read_text(encoding="utf-8") if text_path.exists() else ""
            if cached_text.strip():
                text = cached_text
                status = "cached"
                error = f"live fetch failed; reused cached text. {error}"
            elif source_type == "job_page" and source.get("job_hints"):
                text = "\n".join(source.get("job_hints", []))
                status = "hint_only"
                error = f"live fetch failed; used configured public job hints. {error}"
                text_path.write_text(text, encoding="utf-8")
            else:
                text_path.write_text("", encoding="utf-8")

        raw_texts[source_id] = text
        records.append(
            {
                "source_id": source_id,
                "name": source["name"],
                "type": source_type,
                "url_or_path": source_url(source),
                "use": source.get("use", ""),
                "status": status,
                "confidence_label": confidence_label,
                "confidence_score": confidence_score,
                "text_chars": len(text),
                "raw_cache_path": raw_path,
                "text_cache_path": str(text_path),
                "content_type": content_type,
                "error": error,
            }
        )
        log(f"source {source_id}: {status}, {len(text)} chars")

    return pd.DataFrame(records), raw_texts


def load_skills() -> pd.DataFrame:
    skills = pd.read_csv(SKILL_PATH, dtype=str).fillna("")
    skills["alias_list"] = skills.apply(
        lambda row: sorted(
            set(
                [
                    row["skill"].strip(),
                    *[item.strip() for item in row["aliases"].split("|") if item.strip()],
                ]
            ),
            key=len,
            reverse=True,
        ),
        axis=1,
    )
    return skills


def normalize_vector_text(value: str) -> str:
    value = (value or "").casefold()
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", value)


def char_ngrams(value: str, ngram_range: Tuple[int, int] = (2, 5)) -> List[str]:
    text = normalize_vector_text(value)
    if not text:
        return []
    grams: List[str] = []
    low, high = ngram_range
    for n in range(low, high + 1):
        if len(text) < n:
            continue
        grams.extend(text[i : i + n] for i in range(0, len(text) - n + 1))
    return grams


def split_match_fragments(text: str, max_fragments: int = 18) -> List[str]:
    raw = re.split(r"[\n。；;，,、：:\t()（）【】\\[\\]{}<>《》/|]+", text or "")
    fragments = [normalize_space(item) for item in raw if 2 <= len(normalize_space(item)) <= 90]
    if len(text or "") <= 220:
        fragments.append(normalize_space(text))
    seen = set()
    result = []
    for item in fragments:
        if item and item not in seen:
            seen.add(item)
            result.append(item)
        if len(result) >= max_fragments:
            break
    return result or [normalize_space(text)]


class SkillVectorMatcher:
    """Small dependency-free character n-gram TF-IDF matcher for skill retrieval."""

    def __init__(self, skills: pd.DataFrame, ngram_range: Tuple[int, int] = (2, 5), min_similarity: float = 0.12):
        self.skills = skills
        self.ngram_range = ngram_range
        self.min_similarity = min_similarity
        self.skill_docs: Dict[str, str] = {}
        docs_grams: Dict[str, List[str]] = {}
        df: Dict[str, int] = {}

        for _, row in skills.iterrows():
            doc = " ".join(
                [
                    row["skill"],
                    row["aliases"],
                    row["category"],
                    row["value_chain"],
                ]
            )
            self.skill_docs[row["skill_id"]] = doc
            grams = char_ngrams(doc, ngram_range)
            docs_grams[row["skill_id"]] = grams
            for gram in set(grams):
                df[gram] = df.get(gram, 0) + 1

        n_docs = max(len(docs_grams), 1)
        self.idf = {gram: math.log((1 + n_docs) / (1 + freq)) + 1 for gram, freq in df.items()}
        self.skill_vectors: Dict[str, Dict[str, float]] = {}
        self.skill_norms: Dict[str, float] = {}
        for skill_id, grams in docs_grams.items():
            vector = self._weighted_vector_from_grams(grams)
            self.skill_vectors[skill_id] = vector
            self.skill_norms[skill_id] = math.sqrt(sum(value * value for value in vector.values()))

    def _weighted_vector_from_grams(self, grams: List[str]) -> Dict[str, float]:
        counts: Dict[str, int] = {}
        for gram in grams:
            if gram in self.idf:
                counts[gram] = counts.get(gram, 0) + 1
        return {gram: (1 + math.log(count)) * self.idf[gram] for gram, count in counts.items()}

    def vectorize(self, text: str) -> Tuple[Dict[str, float], float]:
        vector = self._weighted_vector_from_grams(char_ngrams(text, self.ngram_range))
        norm = math.sqrt(sum(value * value for value in vector.values()))
        return vector, norm

    @staticmethod
    def cosine_sparse(a: Dict[str, float], a_norm: float, b: Dict[str, float], b_norm: float) -> float:
        if a_norm <= 0 or b_norm <= 0:
            return 0.0
        if len(a) > len(b):
            a, b = b, a
            a_norm, b_norm = b_norm, a_norm
        dot = sum(value * b.get(key, 0.0) for key, value in a.items())
        return max(0.0, min(1.0, dot / (a_norm * b_norm)))

    def similarities(self, text: str) -> Dict[str, float]:
        best = {skill_id: 0.0 for skill_id in self.skill_vectors}
        for fragment in split_match_fragments(text):
            vector, norm = self.vectorize(fragment)
            if norm <= 0:
                continue
            for skill_id, skill_vector in self.skill_vectors.items():
                sim = self.cosine_sparse(vector, norm, skill_vector, self.skill_norms.get(skill_id, 0.0))
                if sim > best[skill_id]:
                    best[skill_id] = sim
        return best


def alias_count(text: str, aliases: Iterable[str]) -> int:
    haystack = (text or "").casefold()
    count = 0
    for alias in aliases:
        needle = alias.casefold()
        if not needle:
            continue
        count += haystack.count(needle)
    return count


def skill_match_details_from_text(
    text: str,
    skills: pd.DataFrame,
    matcher: Optional[SkillVectorMatcher] = None,
) -> Dict[str, Dict[str, Any]]:
    matches: Dict[str, Dict[str, Any]] = {}
    similarities = matcher.similarities(text) if matcher is not None else {}
    for _, row in skills.iterrows():
        count = alias_count(text, row["alias_list"])
        keyword_score = 0.0
        if count:
            # A single explicit course/job mention should matter, but repeated
            # mentions should saturate quickly in this first-pass demo.
            keyword_score = min(1.0, 0.55 + 0.18 * (count - 1))
        vector_similarity = float(similarities.get(row["skill_id"], 0.0))
        vector_score = 0.0
        if matcher is not None and vector_similarity >= matcher.min_similarity:
            # Scale lexical vector similarity into a conservative evidence score.
            # Explicit keyword hits still dominate when present.
            vector_score = min(0.82, 0.32 + (vector_similarity - matcher.min_similarity) * 1.8)
        final_score = max(keyword_score, vector_score)
        if final_score > 0:
            if keyword_score > 0 and vector_score > keyword_score * 0.92:
                method = "keyword+vector"
            elif keyword_score > 0:
                method = "keyword"
            else:
                method = "vector"
            matches[row["skill_id"]] = {
                "score": round(final_score, 4),
                "keyword_score": round(keyword_score, 4),
                "vector_similarity": round(vector_similarity, 4),
                "vector_score": round(vector_score, 4),
                "match_method": method,
            }
    return matches


def skill_vector_from_text(
    text: str,
    skills: pd.DataFrame,
    matcher: Optional[SkillVectorMatcher] = None,
) -> Dict[str, float]:
    return {
        skill_id: detail["score"]
        for skill_id, detail in skill_match_details_from_text(text, skills, matcher).items()
    }


def extract_context(text: str, phrase: str, window: int = 180) -> str:
    if not text:
        return ""
    index = text.casefold().find(phrase.casefold())
    if index < 0:
        return ""
    start = max(0, index - window)
    end = min(len(text), index + len(phrase) + window)
    return normalize_space(text[start:end])


def candidate_course_lines(
    text: str,
    skills: pd.DataFrame,
    matcher: Optional[SkillVectorMatcher] = None,
    limit: int = 12,
) -> List[str]:
    candidates: List[str] = []
    seen = set()
    keywords = re.compile(r"(课程|半导体|集成电路|芯片|电路|器件|工艺|EDA|FPGA|CMOS|测试|封装|仿真|Verilog|SPICE)")
    bad = re.compile(r"(网站首页|上一篇|下一篇|Copyright|地址：|电话|邮箱|发布时间|浏览次数|招生对象|收费标准)")
    for raw_line in (text or "").splitlines():
        line = normalize_space(raw_line)
        if not (4 <= len(line) <= 42):
            continue
        if bad.search(line) or not keywords.search(line):
            continue
        if not skill_vector_from_text(line, skills, matcher):
            continue
        if line in seen:
            continue
        seen.add(line)
        candidates.append(line)
        if len(candidates) >= limit:
            break
    return candidates


def build_school_program_course_tables(
    sources: List[Dict[str, Any]],
    source_records: pd.DataFrame,
    raw_texts: Dict[str, str],
    skills: pd.DataFrame,
    matcher: Optional[SkillVectorMatcher] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    source_status = dict(zip(source_records["source_id"], source_records["status"]))
    schools: Dict[str, Dict[str, Any]] = {}
    programs: List[Dict[str, Any]] = []
    courses: List[Dict[str, Any]] = []

    for source in sources:
        if "school" not in source:
            continue
        source_id = source["id"]
        school = source["school"]
        program = source["program"]
        text = raw_texts.get(source_id, "")
        schools.setdefault(
            school,
            {
                "school": school,
                "region": source.get("region", ""),
                "source_url": source.get("url", ""),
                "source_id": source_id,
            },
        )
        programs.append(
            {
                "program_id": f"P{len(programs)+1:03d}",
                "school": school,
                "program": program,
                "level": source.get("level", ""),
                "region": source.get("region", ""),
                "confidence": source.get("confidence", "medium"),
                "source_id": source_id,
                "source_url": source.get("url", ""),
                "source_status": source_status.get(source_id, "unknown"),
            }
        )

        seeded_names = list(source.get("course_hints", []))
        extracted_names = candidate_course_lines(text, skills, matcher)
        course_names = []
        seen = set()
        for name in seeded_names + extracted_names:
            compact = normalize_space(name)
            if compact and compact not in seen:
                seen.add(compact)
                course_names.append(compact)

        for course_name in course_names:
            context = extract_context(text, course_name)
            if not context:
                context = f"{course_name}。来源用途：{source.get('use', '')}"
            courses.append(
                {
                    "course_id": f"C{len(courses)+1:04d}",
                    "school": school,
                    "program": program,
                    "course_name": course_name,
                    "course_description": context,
                    "course_type": "公开课程/方向线索" if course_name in seeded_names else "网页抽取候选",
                    "source_id": source_id,
                    "source_url": source.get("url", ""),
                    "source_status": source_status.get(source_id, "unknown"),
                }
            )

    schools_df = pd.DataFrame(schools.values())
    programs_df = pd.DataFrame(programs)
    courses_df = pd.DataFrame(courses)
    if not programs_df.empty and not courses_df.empty:
        count_df = courses_df.groupby(["school", "program"]).size().reset_index(name="course_count")
        programs_df = programs_df.merge(count_df, on=["school", "program"], how="left")
        programs_df["course_count"] = programs_df["course_count"].fillna(0).astype(int)
    return schools_df, programs_df, courses_df, source_records


def detect_industry_growth(raw_texts: Dict[str, str]) -> Tuple[float, str]:
    configured = os.environ.get("DEMO_GROWTH_RATE", "").strip()
    if configured:
        try:
            growth = max(0.0, min(1.0, float(configured)))
            return growth, f"通过 DEMO_GROWTH_RATE 配置 {growth:.0%} 情景增长"
        except ValueError:
            pass
    combined = "\n".join(raw_texts.values())
    has_4800 = re.search(r"4800\s*亿", combined)
    has_3900 = re.search(r"3900\s*亿", combined)
    if has_4800 and has_3900:
        return 0.23, "检测到公开资料同时出现3900亿元与4800亿元级别产业规模信号，按约23%情景增长处理"
    if re.search(r"20\s*%|20%左右|年均增速达到20", combined):
        return 0.20, "检测到20%左右产业增速规划/公开表述，按20%情景增长处理"
    return 0.12, "未稳定抽取到产业增速，使用保守12%情景增长"


ROLE_CLASSIFIERS = {
    "数字 IC 设计": [
        "数字ic",
        "ic设计",
        "芯片设计",
        "设计服务",
        "数字电路",
        "rtl",
        "verilog",
        "vhdl",
        "asic设计",
        "soc",
        "逻辑设计",
        "计算机体系结构",
    ],
    "模拟 IC 设计": [
        "模拟",
        "analog",
        "adc",
        "dac",
        "ldo",
        "dcdc",
        "hspice",
        "spice",
        "混合信号",
        "射频",
        "rf",
    ],
    "IC 验证": [
        "验证",
        "uvm",
        "systemverilog",
        "testbench",
        "formal verification",
        "形式验证",
        "仿真验证",
    ],
    "工艺工程师": [
        "工艺",
        "制程",
        "晶圆",
        "光刻",
        "刻蚀",
        "薄膜",
        "离子注入",
        "设备",
        "opc",
        "良率",
        "fab",
    ],
    "测试/封装工程师": [
        "测试",
        "封装",
        "wat",
        "ate",
        "可靠性",
        "失效分析",
        "bring up",
        "实验室测试",
    ],
    "EDA/工具链工程师": [
        "eda",
        "后端",
        "自动布局布线",
        "布局布线",
        "pdk",
        "primetime",
        "design compiler",
        "verdi",
        "工具链",
        "设计自动化",
    ],
}


JOB_LINE_PATTERN = re.compile(
    r"(工程师|经理|研究员|开发|设计|验证|测试|工艺|设备|良率|封装|后端|EDA|PDK|岗位|招聘|实习)",
    re.IGNORECASE,
)


def infer_role_category(text: str) -> Tuple[str, int]:
    lowered = (text or "").casefold()
    title_head = lowered[:80]
    if any(keyword in title_head for keyword in ["设计服务", "数字ic", "数字电路", "rtl", "asic设计"]):
        return "数字 IC 设计", 3
    if any(keyword in title_head for keyword in ["模拟", "analog", "adc", "dac", "ldo", "dcdc"]):
        return "模拟 IC 设计", 3
    if any(keyword in title_head for keyword in ["验证", "uvm", "systemverilog"]):
        return "IC 验证", 3
    if any(keyword in title_head for keyword in ["wat", "测试", "封装"]):
        return "测试/封装工程师", 3
    if any(keyword in title_head for keyword in ["eda", "后端", "布局布线", "pdk"]):
        return "EDA/工具链工程师", 3
    if any(keyword in title_head for keyword in ["工艺", "设备", "良率", "制程"]):
        return "工艺工程师", 3
    scores: Dict[str, int] = {}
    for role, keywords in ROLE_CLASSIFIERS.items():
        scores[role] = sum(lowered.count(keyword.casefold()) for keyword in keywords)
    best_role, best_score = max(scores.items(), key=lambda item: item[1])
    if best_score == 0:
        return "数字 IC 设计", 0
    return best_role, best_score


def is_title_like(value: str) -> bool:
    text = normalize_space(value)
    if not (3 <= len(text) <= 80):
        return False
    if re.search(r"(有限公司|股份|集团|学校|学院|来源|点击|浏览|Copyright|http|www\.)", text, re.IGNORECASE):
        return False
    return bool(JOB_LINE_PATTERN.search(text))


def candidate_job_lines(text: str, limit: int = 20) -> List[str]:
    candidates: List[str] = []
    seen = set()
    for raw_line in (text or "").splitlines():
        line = normalize_space(raw_line)
        if not is_title_like(line):
            continue
        role, score = infer_role_category(line)
        if score == 0 and "工程师" not in line:
            continue
        if line in seen:
            continue
        seen.add(line)
        candidates.append(line)
        if len(candidates) >= limit:
            break
    return candidates


def build_public_job_samples(
    sources: List[Dict[str, Any]],
    source_records: pd.DataFrame,
    raw_texts: Dict[str, str],
    skills: pd.DataFrame,
    matcher: Optional[SkillVectorMatcher] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    source_status = dict(zip(source_records["source_id"], source_records["status"]))
    source_conf = dict(zip(source_records["source_id"], source_records["confidence_score"]))
    samples: List[Dict[str, Any]] = []
    skill_records: List[Dict[str, Any]] = []
    skill_lookup = skills.set_index("skill_id").to_dict("index")

    for source in sources:
        if source.get("type") != "job_page":
            continue
        source_id = source["id"]
        text = raw_texts.get(source_id, "")
        hint_text = "\n".join(source.get("job_hints", []))
        combined = f"{text}\n{hint_text}"
        title_candidates: List[str] = []
        seen = set()
        for title in candidate_job_lines(text) + [hint for hint in source.get("job_hints", []) if is_title_like(hint)]:
            compact = normalize_space(title)
            if compact and compact not in seen:
                seen.add(compact)
                title_candidates.append(compact)

        if not title_candidates and source.get("job_hints"):
            title_candidates = [f"{source.get('company', source['name'])}招聘岗位线索"]

        for title in title_candidates[:18]:
            context = extract_context(text, title, window=360)
            if not context:
                context = f"{title}。岗位线索：{hint_text}"
            role_category, role_score = infer_role_category(f"{title} {context}")
            match_details = skill_match_details_from_text(f"{title} {context}", skills, matcher)
            vector = {skill_id: detail["score"] for skill_id, detail in match_details.items()}
            if not vector:
                # Keep the sample as demand evidence, but avoid emitting empty
                # skill rows. Role classification still contributes heat.
                vector = {}
            extracted = [
                skill_lookup[skill_id]["skill"]
                for skill_id, score in sorted(vector.items(), key=lambda item: item[1], reverse=True)
                if score > 0
            ]
            sample_id = f"OJ{len(samples)+1:04d}"
            evidence_weight = round(max(0.45, min(1.0, source_conf.get(source_id, 65) / 100)), 2)
            samples.append(
                {
                    "open_job_id": sample_id,
                    "job_title": title,
                    "role_category": role_category,
                    "company": source.get("company", source["name"]),
                    "region": source.get("region", "上海/长三角"),
                    "education": "公开文本抽取/未结构化",
                    "experience": "公开文本抽取/未结构化",
                    "salary": "not_available",
                    "description": textwrap.shorten(context.replace("\n", " "), width=420, placeholder="..."),
                    "extracted_skills": "；".join(extracted[:12]),
                    "source_id": source_id,
                    "source_url": source.get("url", ""),
                    "source_status": source_status.get(source_id, "unknown"),
                    "source_confidence_score": source_conf.get(source_id, 65),
                    "evidence_weight": evidence_weight,
                    "role_match_score": role_score,
                }
            )
            for skill_id, score in vector.items():
                skill = skill_lookup[skill_id]
                detail = match_details.get(skill_id, {})
                skill_records.append(
                    {
                        "open_job_id": sample_id,
                        "role_category": role_category,
                        "skill_id": skill_id,
                        "skill": skill["skill"],
                        "category": skill["category"],
                        "mention_score": round(score * 100 * evidence_weight, 2),
                        "keyword_score": round(float(detail.get("keyword_score", 0)) * 100, 2),
                        "vector_similarity": round(float(detail.get("vector_similarity", 0)) * 100, 2),
                        "vector_score": round(float(detail.get("vector_score", 0)) * 100, 2),
                        "match_method": detail.get("match_method", ""),
                        "source_id": source_id,
                    }
                )

    return pd.DataFrame(samples), pd.DataFrame(skill_records)


def build_job_and_role_tables(
    skills: pd.DataFrame,
    growth_rate: float,
    sources: List[Dict[str, Any]],
    source_records: pd.DataFrame,
    raw_texts: Dict[str, str],
    matcher: Optional[SkillVectorMatcher] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    skill_lookup = skills.set_index("skill_id").to_dict("index")
    jobs: List[Dict[str, Any]] = []
    matrix: List[Dict[str, Any]] = []
    forecast: List[Dict[str, Any]] = []
    public_jobs, job_skill_mentions = build_public_job_samples(sources, source_records, raw_texts, skills, matcher)
    role_job_counts = public_jobs.groupby("role_category").size().to_dict() if not public_jobs.empty else {}
    max_role_count = max(role_job_counts.values()) if role_job_counts else 0
    role_skill_signal: Dict[str, Dict[str, float]] = {}
    if not job_skill_mentions.empty:
        grouped = job_skill_mentions.groupby(["role_category", "skill_id"])["mention_score"].sum().reset_index()
        for role_category, subset in grouped.groupby("role_category"):
            max_signal = max(float(subset["mention_score"].max()), 1.0)
            role_skill_signal[role_category] = {
                row["skill_id"]: float(row["mention_score"]) / max_signal * 100 for _, row in subset.iterrows()
            }

    for role in ROLE_PROFILES:
        public_count = int(role_job_counts.get(role["role_category"], 0))
        job_heat = (public_count / max_role_count * 100) if max_role_count else 0
        role_signal = role_skill_signal.get(role["role_category"], {})
        all_skill_ids = sorted(set(role["skills"].keys()) | set(role_signal.keys()))
        weighted_skills = []
        for skill_id in all_skill_ids:
            base_weight = float(role["skills"].get(skill_id, 0))
            job_weight = float(role_signal.get(skill_id, 0))
            if role_signal:
                weight = 0.72 * base_weight + 0.28 * job_weight
            else:
                weight = base_weight
            if weight <= 0:
                continue
            skill_row = skill_lookup[skill_id]
            weighted_skills.append(f"{skill_row['skill']}({round(weight, 1)})")
            matrix.append(
                {
                    "role_id": role["role_id"],
                    "role_category": role["role_category"],
                    "skill_id": skill_id,
                    "skill": skill_row["skill"],
                    "category": skill_row["category"],
                    "value_chain": skill_row["value_chain"],
                    "weight": round(weight, 2),
                    "base_role_weight": round(base_weight, 2),
                    "open_job_skill_signal": round(job_weight, 2),
                    "source": "岗位能力标准 + 公开招聘样本融合" if role_signal else "岗位能力标准 + 上海产业方向映射",
                }
            )
        base_forecast = min(100, role["current_demand_index"] * (1 + growth_rate * role["direction_factor"]))
        if max_role_count:
            demand_index = min(100, 0.55 * base_forecast + 0.45 * job_heat)
        else:
            demand_index = base_forecast
        if public_count >= 3:
            confidence = "中高（公开招聘样本+情景基线）"
        elif public_count >= 1:
            confidence = "中（公开招聘线索+情景基线）"
        else:
            confidence = "中低（岗位标准+情景基线）"
        forecast.append(
            {
                "role_id": role["role_id"],
                "role_category": role["role_category"],
                "current_demand_index": role["current_demand_index"],
                "direction_factor": role["direction_factor"],
                "public_job_samples": public_count,
                "open_job_heat_index": round(job_heat, 2),
                "forecast_growth_rate": round(growth_rate, 4),
                "forecast_demand_index": round(demand_index, 2),
                "forecast_confidence": confidence,
                "forecast_method": "公开招聘样本热度 × 45% + 产业增速情景基线 × 55%；不解释为绝对招聘人数",
            }
        )
        jobs.append(
            {
                "job_id": f"J{len(jobs)+1:03d}",
                "role_id": role["role_id"],
                "role_category": role["role_category"],
                "job_title": role["title"],
                "company": "公开资料岗位原型",
                "region": "上海",
                "salary": "not_available",
                "education": "本科及以上/岗位能力口径",
                "experience": "应届-3年/原型口径",
                "description": "；".join(weighted_skills[:8]),
                "posted_date": "",
                "source": "miitec_ic_role_standard + Shanghai industry sources",
                "source_id": "miitec_ic_role_standard",
                "source_url": "",
                "source_confidence_score": 90,
                "extracted_skills": "；".join(item.split("(")[0] for item in weighted_skills[:12]),
                "evidence_weight": 0.9,
                "evidence_type": "role_standard_archetype",
            }
        )

    public_job_rows: List[Dict[str, Any]] = []
    for _, row in public_jobs.iterrows():
        role_id = next((role["role_id"] for role in ROLE_PROFILES if role["role_category"] == row["role_category"]), "")
        public_job_rows.append(
            {
                "job_id": row["open_job_id"],
                "role_id": role_id,
                "role_category": row["role_category"],
                "job_title": row["job_title"],
                "company": row["company"],
                "region": row["region"],
                "salary": row["salary"],
                "education": row["education"],
                "experience": row["experience"],
                "description": row["description"],
                "posted_date": "",
                "source": row["source_url"],
                "source_id": row["source_id"],
                "source_url": row["source_url"],
                "source_confidence_score": row["source_confidence_score"],
                "extracted_skills": row["extracted_skills"],
                "evidence_weight": row["evidence_weight"],
                "evidence_type": "public_job_page_sample",
            }
        )

    jobs_df = pd.concat([pd.DataFrame(jobs), pd.DataFrame(public_job_rows)], ignore_index=True)
    forecast_df = pd.DataFrame(forecast)
    role_demand_heat = forecast_df[
        [
            "role_id",
            "role_category",
            "public_job_samples",
            "open_job_heat_index",
            "current_demand_index",
            "forecast_demand_index",
            "forecast_confidence",
        ]
    ].copy()
    if job_skill_mentions.empty:
        skill_demand_heat = pd.DataFrame(
            columns=["skill_id", "skill", "category", "public_job_mentions", "open_job_skill_heat"]
        )
    else:
        skill_demand_heat = (
            job_skill_mentions.groupby(["skill_id", "skill", "category"])
            .agg(public_job_mentions=("open_job_id", "nunique"), open_job_skill_heat=("mention_score", "sum"))
            .reset_index()
        )
        max_heat = max(float(skill_demand_heat["open_job_skill_heat"].max()), 1.0)
        skill_demand_heat["open_job_skill_heat"] = (skill_demand_heat["open_job_skill_heat"] / max_heat * 100).round(2)
        skill_demand_heat = skill_demand_heat.sort_values("open_job_skill_heat", ascending=False).reset_index(drop=True)

    return jobs_df, pd.DataFrame(matrix), forecast_df, public_jobs, job_skill_mentions, role_demand_heat, skill_demand_heat


def build_course_skill_matrix(
    courses: pd.DataFrame,
    skills: pd.DataFrame,
    matcher: Optional[SkillVectorMatcher] = None,
) -> pd.DataFrame:
    records: List[Dict[str, Any]] = []
    if courses.empty:
        return pd.DataFrame(columns=["course_id", "school", "program", "skill_id", "skill", "category", "score"])

    for _, course in courses.iterrows():
        text = f"{course['course_name']} {course['course_description']}"
        match_details = skill_match_details_from_text(text, skills, matcher)
        for _, skill in skills.iterrows():
            detail = match_details.get(skill["skill_id"], {})
            score = round(float(detail.get("score", 0.0)) * 100, 2)
            if score > 0:
                records.append(
                    {
                        "course_id": course["course_id"],
                        "school": course["school"],
                        "program": course["program"],
                        "course_name": course["course_name"],
                        "skill_id": skill["skill_id"],
                        "skill": skill["skill"],
                        "category": skill["category"],
                        "score": score,
                        "keyword_score": round(float(detail.get("keyword_score", 0)) * 100, 2),
                        "vector_similarity": round(float(detail.get("vector_similarity", 0)) * 100, 2),
                        "vector_score": round(float(detail.get("vector_score", 0)) * 100, 2),
                        "match_method": detail.get("match_method", ""),
                    }
                )
    return pd.DataFrame(records)


def build_program_skill_matrix(
    programs: pd.DataFrame,
    courses: pd.DataFrame,
    skills: pd.DataFrame,
    matcher: Optional[SkillVectorMatcher] = None,
) -> pd.DataFrame:
    course_skill = build_course_skill_matrix(courses, skills, matcher)
    records: List[Dict[str, Any]] = []
    confidence_scale = {"high": 1.0, "medium": 0.82, "low": 0.65}
    for _, program in programs.iterrows():
        subset = course_skill[
            (course_skill["school"] == program["school"]) & (course_skill["program"] == program["program"])
        ]
        grouped = subset.groupby("skill_id")["score"].sum().to_dict() if not subset.empty else {}
        max_score = max(grouped.values()) if grouped else 0
        scale = confidence_scale.get(program.get("confidence", "medium"), 0.82)
        for _, skill in skills.iterrows():
            raw = grouped.get(skill["skill_id"], 0.0)
            normalized = (raw / max_score * 100 * scale) if max_score else 0.0
            records.append(
                {
                    "program_id": program["program_id"],
                    "school": program["school"],
                    "program": program["program"],
                    "skill_id": skill["skill_id"],
                    "skill": skill["skill"],
                    "category": skill["category"],
                    "supply_weight": round(min(100, normalized), 2),
                    "course_evidence_count": int((subset["skill_id"] == skill["skill_id"]).sum()) if not subset.empty else 0,
                }
            )
    return pd.DataFrame(records), course_skill


def vector_from_long(df: pd.DataFrame, id_col: str, id_value: str, value_col: str, skill_ids: List[str]) -> np.ndarray:
    subset = df[df[id_col] == id_value]
    mapping = dict(zip(subset["skill_id"], subset[value_col]))
    return np.array([float(mapping.get(skill_id, 0.0)) for skill_id in skill_ids], dtype=float)


def cosine_score(a: np.ndarray, b: np.ndarray) -> float:
    denom = float(np.linalg.norm(a) * np.linalg.norm(b))
    if denom <= 0:
        return 0.0
    return max(0.0, min(100.0, float(np.dot(a, b) / denom * 100)))


def js_distance_score(a: np.ndarray, b: np.ndarray) -> float:
    a = np.maximum(a.astype(float), 0)
    b = np.maximum(b.astype(float), 0)
    if a.sum() <= 0 or b.sum() <= 0:
        return 100.0
    p = a / a.sum()
    q = b / b.sum()
    m = (p + q) / 2

    def kl(x: np.ndarray, y: np.ndarray) -> float:
        mask = x > 0
        return float(np.sum(x[mask] * np.log(x[mask] / y[mask])))

    jsd = (kl(p, m) + kl(q, m)) / 2
    return max(0.0, min(100.0, math.sqrt(jsd / math.log(2)) * 100))


def skill_gap_score(role_vector: np.ndarray, program_vector: np.ndarray) -> float:
    if role_vector.sum() <= 0:
        return 0.0
    role_norm = role_vector / max(role_vector.max(), 1) * 100
    prog_norm = program_vector / max(program_vector.max(), 1) * 100 if program_vector.max() > 0 else program_vector
    gap = np.maximum(role_norm - prog_norm, 0)
    return float(np.sum(gap * role_norm) / np.sum(role_norm))


def clamp(value: float, low: float = 0, high: float = 100) -> float:
    return max(low, min(high, value))


def build_regional_absorption_table() -> pd.DataFrame:
    rows = []
    for row in REGION_SIGNALS:
        index = 0.48 * row["industry_signal"] + 0.34 * row["job_signal"] + 0.18 * row["salary_signal"]
        rows.append({**row, "regional_absorption_index": round(index, 2)})
    return pd.DataFrame(rows)


def build_metrics(
    programs: pd.DataFrame,
    role_matrix: pd.DataFrame,
    program_matrix: pd.DataFrame,
    forecast: pd.DataFrame,
    regional_absorption: pd.DataFrame,
    skills: pd.DataFrame,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    skill_ids = list(skills["skill_id"])
    metrics: List[Dict[str, Any]] = []
    total_demand_vector = np.zeros(len(skill_ids))

    forecast_map = forecast.set_index("role_id").to_dict("index")
    for role in ROLE_PROFILES:
        role_vector = vector_from_long(role_matrix, "role_id", role["role_id"], "weight", skill_ids)
        total_demand_vector += role_vector * float(forecast_map[role["role_id"]]["forecast_demand_index"])

    shanghai_absorption = float(
        regional_absorption.loc[regional_absorption["region"] == "上海整体", "regional_absorption_index"].iloc[0]
    )
    low_region_risk = 100 - shanghai_absorption

    for _, program in programs.iterrows():
        program_vector = vector_from_long(program_matrix, "program_id", program["program_id"], "supply_weight", skill_ids)
        structural_deviation = js_distance_score(program_vector, total_demand_vector)
        for role in ROLE_PROFILES:
            role_vector = vector_from_long(role_matrix, "role_id", role["role_id"], "weight", skill_ids)
            match = cosine_score(role_vector, program_vector)
            skill_gap = skill_gap_score(role_vector, program_vector)
            demand_index = float(forecast_map[role["role_id"]]["forecast_demand_index"])
            job_gap = clamp(demand_index - match)
            warning = clamp(0.35 * (100 - match) + 0.25 * structural_deviation + 0.25 * skill_gap + 0.15 * low_region_risk)
            metrics.append(
                {
                    "program_id": program["program_id"],
                    "school": program["school"],
                    "program": program["program"],
                    "role_id": role["role_id"],
                    "role_category": role["role_category"],
                    "supply_demand_match_score": round(match, 2),
                    "structural_deviation_score": round(structural_deviation, 2),
                    "skill_gap_index": round(skill_gap, 2),
                    "job_gap_index": round(job_gap, 2),
                    "professional_warning_index": round(warning, 2),
                    "regional_absorption_index": round(shanghai_absorption, 2),
                    "forecast_demand_index": round(demand_index, 2),
                    "forecast_confidence": forecast_map[role["role_id"]]["forecast_confidence"],
                    "note": "指数为demo口径，不代表真实缺口人数",
                }
            )

    metrics_df = pd.DataFrame(metrics)

    demand_by_skill = pd.DataFrame(
        {
            "skill_id": skill_ids,
            "demand_weight": total_demand_vector / max(total_demand_vector.max(), 1) * 100,
        }
    )
    supply_by_skill = program_matrix.groupby("skill_id")["supply_weight"].mean().reset_index(name="avg_supply_weight")
    gap = demand_by_skill.merge(supply_by_skill, on="skill_id", how="left").fillna(0)
    gap = gap.merge(skills[["skill_id", "skill", "category"]], on="skill_id", how="left")
    gap["skill_gap"] = (gap["demand_weight"] - gap["avg_supply_weight"]).clip(lower=0).round(2)
    gap["demand_weight"] = gap["demand_weight"].round(2)
    gap["avg_supply_weight"] = gap["avg_supply_weight"].round(2)
    gap = gap.sort_values("skill_gap", ascending=False).reset_index(drop=True)
    return metrics_df, gap


def save_processed_csv(tables: Dict[str, pd.DataFrame]) -> None:
    for name, df in tables.items():
        path = PROCESSED_DIR / f"{name}.csv"
        df.to_csv(path, index=False, encoding="utf-8-sig")


def classify_status(value: float, reverse: bool = False) -> str:
    if reverse:
        if value <= 35:
            return "低"
        if value <= 65:
            return "中"
        return "高"
    if value >= 75:
        return "高"
    if value >= 55:
        return "中"
    return "低"


def html_bar(value: float, color: str = "#2563eb") -> str:
    width = clamp(value)
    return (
        f'<div class="bar"><span style="width:{width:.1f}%;background:{color}"></span>'
        f'<em>{value:.1f}</em></div>'
    )


def score_color(score: float) -> str:
    score = clamp(score)
    hue = 5 + score * 1.15
    lightness = 88 - score * 0.34
    return f"hsl({hue:.0f}, 72%, {lightness:.0f}%)"


def generate_html_report(
    sources: pd.DataFrame,
    programs: pd.DataFrame,
    courses: pd.DataFrame,
    jobs: pd.DataFrame,
    public_job_samples: pd.DataFrame,
    role_demand_heat: pd.DataFrame,
    skill_demand_heat: pd.DataFrame,
    skills: pd.DataFrame,
    metrics: pd.DataFrame,
    skill_gap: pd.DataFrame,
    regional_absorption: pd.DataFrame,
    growth_note: str,
) -> str:
    out_path = OUTPUT_DIR / "demo_report.html"
    mean_match = metrics["supply_demand_match_score"].mean()
    high_warning = int((metrics["professional_warning_index"] >= 65).sum())
    usable_statuses = {"ok", "warning", "cached", "hint_only", "fallback"}
    source_ok = int(sources["status"].isin(usable_statuses).sum())
    source_total = len(sources)
    public_job_count = len(public_job_samples)
    best_match = metrics.sort_values("supply_demand_match_score", ascending=False).iloc[0]
    top_warning = metrics.sort_values("professional_warning_index", ascending=False).iloc[0]
    shnu_metrics = metrics[metrics["school"].astype(str).str.contains("上海师范大学", na=False)]
    shnu_warning = (
        shnu_metrics.sort_values("professional_warning_index", ascending=False).iloc[0]
        if not shnu_metrics.empty
        else top_warning
    )
    top_gap = skill_gap.sort_values("skill_gap", ascending=False).iloc[0]
    top_role = role_demand_heat.sort_values("forecast_demand_index", ascending=False).iloc[0]

    heatmap = metrics.pivot_table(
        index=["school", "program"], columns="role_category", values="supply_demand_match_score", aggfunc="mean"
    ).reset_index()
    role_cols = [role["role_category"] for role in ROLE_PROFILES]

    heatmap_rows = []
    for _, row in heatmap.iterrows():
        cells = [
            f"<td><strong>{html_escape.escape(str(row['school']))}</strong><br><small>{html_escape.escape(str(row['program']))}</small></td>"
        ]
        for col in role_cols:
            value = float(row.get(col, 0) or 0)
            cells.append(
                f'<td style="background:{score_color(value)}"><strong>{value:.1f}</strong><br><small>{classify_status(value)}</small></td>'
            )
        heatmap_rows.append("<tr>" + "".join(cells) + "</tr>")

    role_heat_rows = []
    for _, row in role_demand_heat.sort_values("forecast_demand_index", ascending=False).iterrows():
        role_heat_rows.append(
            "<tr>"
            f"<td>{html_escape.escape(str(row['role_category']))}</td>"
            f"<td>{int(row['public_job_samples'])}</td>"
            f"<td>{html_bar(float(row['open_job_heat_index']), '#7c3aed')}</td>"
            f"<td>{html_bar(float(row['forecast_demand_index']), '#dc2626')}</td>"
            f"<td>{html_escape.escape(str(row['forecast_confidence']))}</td>"
            "</tr>"
        )

    gap_rows = []
    for _, row in skill_gap.head(10).iterrows():
        gap_rows.append(
            "<tr>"
            f"<td>{html_escape.escape(str(row['skill']))}</td>"
            f"<td>{html_escape.escape(str(row['category']))}</td>"
            f"<td>{int(row.get('public_job_mentions', 0))}</td>"
            f"<td>{html_bar(float(row.get('open_job_skill_heat', 0)), '#7c3aed')}</td>"
            f"<td>{html_bar(float(row['demand_weight']), '#dc2626')}</td>"
            f"<td>{html_bar(float(row['avg_supply_weight']), '#16a34a')}</td>"
            f"<td>{html_bar(float(row['skill_gap']), '#f97316')}</td>"
            "</tr>"
        )

    region_rows = []
    for _, row in regional_absorption.iterrows():
        region_rows.append(
            "<tr>"
            f"<td>{html_escape.escape(str(row['region']))}</td>"
            f"<td>{html_bar(float(row['regional_absorption_index']), '#0f766e')}</td>"
            f"<td>{html_escape.escape(str(row['source_basis']))}</td>"
            "</tr>"
        )

    warning_rows = []
    for _, row in metrics.sort_values("professional_warning_index", ascending=False).head(12).iterrows():
        warning_rows.append(
            "<tr>"
            f"<td>{html_escape.escape(str(row['school']))}</td>"
            f"<td>{html_escape.escape(str(row['program']))}</td>"
            f"<td>{html_escape.escape(str(row['role_category']))}</td>"
            f"<td>{html_bar(float(row['supply_demand_match_score']), '#2563eb')}</td>"
            f"<td>{html_bar(float(row['skill_gap_index']), '#f97316')}</td>"
            f"<td>{html_bar(float(row['professional_warning_index']), '#b91c1c')}</td>"
            "</tr>"
        )

    public_job_rows = []
    if not public_job_samples.empty:
        for _, row in public_job_samples.head(16).iterrows():
            public_job_rows.append(
                "<tr>"
                f"<td>{html_escape.escape(str(row['job_title']))}</td>"
                f"<td>{html_escape.escape(str(row['role_category']))}</td>"
                f"<td>{html_escape.escape(str(row['company']))}</td>"
                f"<td>{html_escape.escape(str(row['region']))}</td>"
                f"<td>{html_escape.escape(str(row['extracted_skills']))}</td>"
                f"<td><a href=\"{html_escape.escape(str(row['source_url']))}\">source</a></td>"
                "</tr>"
            )

    quality_rows = []
    for _, row in sources.iterrows():
        quality_rows.append(
            "<tr>"
            f"<td>{html_escape.escape(str(row['name']))}</td>"
            f"<td>{html_escape.escape(str(row['type']))}</td>"
            f"<td>{html_escape.escape(str(row['status']))}</td>"
            f"<td>{html_escape.escape(str(row.get('confidence_label', '')))} / {int(row.get('confidence_score', 0))}</td>"
            f"<td>{int(row['text_chars'])}</td>"
            f"<td><a href=\"{html_escape.escape(str(row['url_or_path']))}\">source</a></td>"
            "</tr>"
        )

    html = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<link rel="icon" href="data:,">
<title>上海集成电路人才供需匹配预测 Demo v0.3</title>
<style>
body {{ margin:0; font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC",Arial,sans-serif; color:#172033; background:#f6f7f9; }}
header {{ padding:28px 40px; background:#111827; color:white; }}
h1 {{ margin:0 0 8px; font-size:28px; font-weight:750; letter-spacing:0; }}
h2 {{ margin:34px 0 14px; font-size:20px; }}
main {{ max-width:1240px; margin:0 auto; padding:26px 28px 48px; }}
.subtitle {{ color:#cbd5e1; max-width:900px; line-height:1.6; }}
.cards {{ display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:14px; margin:20px 0 8px; }}
.card {{ background:white; border:1px solid #e5e7eb; border-radius:8px; padding:16px; }}
.card strong {{ display:block; font-size:26px; margin-bottom:4px; }}
.card span {{ color:#64748b; font-size:13px; }}
table {{ width:100%; border-collapse:collapse; background:white; border:1px solid #e5e7eb; border-radius:8px; overflow:hidden; }}
th, td {{ padding:10px 11px; border-bottom:1px solid #e5e7eb; text-align:left; vertical-align:middle; font-size:13px; }}
th {{ background:#f1f5f9; color:#334155; font-weight:700; }}
tr:last-child td {{ border-bottom:0; }}
small {{ color:#475569; }}
.bar {{ position:relative; height:22px; background:#e5e7eb; border-radius:4px; overflow:hidden; min-width:120px; }}
.bar span {{ display:block; height:100%; }}
.bar em {{ position:absolute; inset:0; display:flex; align-items:center; justify-content:center; font-style:normal; font-size:12px; color:#111827; font-weight:650; }}
.note {{ background:#fff7ed; border:1px solid #fed7aa; border-radius:8px; padding:13px 15px; line-height:1.65; color:#7c2d12; }}
.method {{ background:white; border:1px solid #e5e7eb; border-radius:8px; padding:16px 18px; line-height:1.75; }}
.conclusions {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:12px; margin:18px 0 6px; }}
.conclusion {{ background:white; border:1px solid #dbe3ee; border-left:4px solid #2563eb; border-radius:8px; padding:14px 16px; line-height:1.65; }}
.conclusion strong {{ display:block; margin-bottom:4px; color:#0f172a; }}
.grid2 {{ display:grid; grid-template-columns:1.2fr .8fr; gap:16px; }}
a {{ color:#2563eb; }}
@media (max-width:900px) {{ .cards, .grid2, .conclusions {{ grid-template-columns:1fr; }} main {{ padding:18px 14px 34px; }} header {{ padding:24px 18px; }} table {{ display:block; overflow-x:auto; }} }}
</style>
</head>
<body>
<header>
  <h1>上海集成电路人才供需匹配预测 Demo v0.3</h1>
  <div class="subtitle">范围：上师大 + 上海集成电路产业。v0.3 使用公开数据自动采集，并在技能匹配层融合关键词命中与字符 n-gram TF-IDF 向量检索。</div>
</header>
<main>
  <div class="cards">
    <div class="card"><strong>{source_ok}/{source_total}</strong><span>公开数据源可用</span></div>
    <div class="card"><strong>{public_job_count}</strong><span>公开招聘岗位样本</span></div>
    <div class="card"><strong>{len(programs)}</strong><span>学校/专业供给画像</span></div>
    <div class="card"><strong>{mean_match:.1f}</strong><span>平均供需匹配度</span></div>
  </div>
  <div class="note">预测口径：{html_escape.escape(growth_note)}。v0.3 已引入公开招聘样本热度和向量检索匹配，但仍只输出指数，不把公开网页样本解释为真实岗位缺口人数。高预警组合数：{high_warning}。</div>

  <h2>核心结论</h2>
  <div class="conclusions">
    <div class="conclusion"><strong>公开需求热度最高</strong>{html_escape.escape(str(top_role['role_category']))}，预测需求指数 {float(top_role['forecast_demand_index']):.1f}，公开岗位样本 {int(top_role['public_job_samples'])} 条。</div>
    <div class="conclusion"><strong>当前最大技能缺口</strong>{html_escape.escape(str(top_gap['skill']))}，缺口指数 {float(top_gap['skill_gap']):.1f}，公开岗位技能热度 {float(top_gap.get('open_job_skill_heat', 0)):.1f}。</div>
    <div class="conclusion"><strong>公开数据下最佳匹配</strong>{html_escape.escape(str(best_match['school']))} - {html_escape.escape(str(best_match['program']))} 对 {html_escape.escape(str(best_match['role_category']))}，匹配度 {float(best_match['supply_demand_match_score']):.1f}。</div>
    <div class="conclusion"><strong>上师大关注点</strong>{html_escape.escape(str(shnu_warning['program']))} 在 {html_escape.escape(str(shnu_warning['role_category']))} 上预警最高，需优先补齐课程证据和实践项目文本。</div>
  </div>

  <h2>公开招聘需求热度</h2>
  <table>
    <thead><tr><th>岗位方向</th><th>公开岗位样本</th><th>招聘热度</th><th>预测需求指数</th><th>置信度</th></tr></thead>
    <tbody>{''.join(role_heat_rows)}</tbody>
  </table>

  <h2>岗位-专业供需匹配热力图</h2>
  <table>
    <thead><tr><th>学校 / 专业</th>{''.join(f'<th>{html_escape.escape(col)}</th>' for col in role_cols)}</tr></thead>
    <tbody>{''.join(heatmap_rows)}</tbody>
  </table>

  <h2>技能缺口 Top 10</h2>
  <table>
    <thead><tr><th>技能</th><th>类别</th><th>岗位提及</th><th>公开岗位热度</th><th>需求权重</th><th>平均供给权重</th><th>缺口指数</th></tr></thead>
    <tbody>{''.join(gap_rows)}</tbody>
  </table>

  <h2>公开岗位样本</h2>
  <table>
    <thead><tr><th>岗位/线索</th><th>归类</th><th>企业/来源</th><th>区域</th><th>抽取技能</th><th>来源</th></tr></thead>
    <tbody>{''.join(public_job_rows)}</tbody>
  </table>

  <div class="grid2">
    <section>
      <h2>预警最高组合</h2>
      <table>
        <thead><tr><th>学校</th><th>专业</th><th>岗位</th><th>匹配度</th><th>技能缺口</th><th>预警指数</th></tr></thead>
        <tbody>{''.join(warning_rows)}</tbody>
      </table>
    </section>
    <section>
      <h2>区域吸纳指数</h2>
      <table>
        <thead><tr><th>区域</th><th>吸纳指数</th><th>依据</th></tr></thead>
        <tbody>{''.join(region_rows)}</tbody>
      </table>
    </section>
  </div>

  <h2>方法与口径</h2>
  <div class="method">
    <p><strong>供需匹配度</strong>：岗位技能向量与专业课程技能向量的余弦相似度，0-100分。</p>
    <p><strong>技能匹配模型</strong>：显式技能词命中 + 字符 n-gram TF-IDF 向量检索融合；关键词保证可解释，向量检索补足近义表达和中英文变体。</p>
    <p><strong>公开招聘需求热度</strong>：公开招聘页抽取岗位样本数、岗位能力标准和产业增长信号融合得到，不代表真实招聘总量。</p>
    <p><strong>结构偏离度</strong>：整体需求技能分布与专业供给技能分布之间的 Jensen-Shannon 距离，缩放到0-100。</p>
    <p><strong>技能缺口指数</strong>：岗位技能权重中尚未被课程供给覆盖的正差额。</p>
    <p><strong>专业预警指数</strong>：0.35×匹配不足 + 0.25×结构偏离 + 0.25×技能缺口 + 0.15×低区域吸纳风险。</p>
    <p><strong>来源可信度</strong>：官方文件、岗位标准、PDF和高校官网权重较高；公开招聘页作为需求热度证据，但不直接等同于真实招聘总量。</p>
  </div>

  <h2>数据质量</h2>
  <table>
    <thead><tr><th>来源</th><th>类型</th><th>状态</th><th>可信度</th><th>抽取字符数</th><th>链接</th></tr></thead>
    <tbody>{''.join(quality_rows)}</tbody>
  </table>
</main>
</body>
</html>
"""
    out_path.write_text(html, encoding="utf-8")
    return str(out_path)


def autofit_sheet(ws) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            value = cell.value
            if value is None:
                continue
            max_len = max(max_len, len(str(value)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 42)
    ws.freeze_panes = "A2"
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def write_excel_workbook(tables: Dict[str, pd.DataFrame], html_path: str) -> str:
    out_path = OUTPUT_DIR / "talent_supply_demand_demo.xlsx"
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        for sheet_name, df in tables.items():
            safe_sheet = sheet_name[:31]
            df.to_excel(writer, index=False, sheet_name=safe_sheet)

    wb = load_workbook(out_path)
    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        if ws.max_row >= 1:
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        autofit_sheet(ws)

    for sheet_name in [
        "metrics",
        "match_heatmap",
        "skill_gap_top10",
        "regional_absorption",
        "role_demand_heat",
        "skill_demand_heat",
    ]:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            if ws.max_row > 1 and ws.max_column > 1:
                data_range = f"B2:{get_column_letter(ws.max_column)}{ws.max_row}"
                ws.conditional_formatting.add(
                    data_range,
                    ColorScaleRule(
                        start_type="min",
                        start_color="FCA5A5",
                        mid_type="percentile",
                        mid_value=50,
                        mid_color="FEF08A",
                        end_type="max",
                        end_color="86EFAC",
                    ),
                )

    if "README" not in wb.sheetnames:
        ws = wb.create_sheet("README", 0)
        ws["A1"] = "上海集成电路人才供需匹配预测 Demo"
        ws["A2"] = "HTML报告"
        ws["B2"] = "outputs/demo_report.html"
        ws["A3"] = "口径说明"
        ws["B3"] = "首版只输出指数，不输出真实缺口人数；所有来源链接见 sources / data_quality。"
        ws["A1"].font = Font(bold=True, size=14)
        autofit_sheet(ws)

    wb.save(out_path)
    return str(out_path)


def write_data_quality_markdown(
    sources: pd.DataFrame,
    growth_note: str,
    tables: Dict[str, pd.DataFrame],
    html_path: str,
    excel_path: str,
) -> str:
    path = OUTPUT_DIR / "data_quality.md"
    lines = [
        "# 数据质量说明",
        "",
        "## 本次 demo 口径",
        "",
        "- 版本：v0.3 开源数据增强 + 向量检索匹配版。",
        "- 范围：上师大 + 上海集成电路产业；横向参照若干上海高校公开培养方案/课程页，并引入公开招聘页岗位样本。",
        "- 数据策略：优先自动采集公开网页、PDF、公开招聘信息和高校公开课程信息，不以外部单位人工填表为前提。",
        "- 预测：使用公开招聘样本热度、公开产业增长信号和岗位方向修正因子构造情景基线。",
        "- 技能匹配：融合显式技能词命中和字符 n-gram TF-IDF 向量检索；当前环境未安装深度神经网络 embedding 依赖。",
        "- 限制：未获得真实招生、毕业、就业、留沪、企业招聘人数，因此不输出真实岗位缺口人数。",
        f"- 增长信号：{growth_note}",
        "",
        "## 来源抓取状态",
        "",
        "| 来源 | 类型 | 状态 | 可信度 | 抽取字符数 | URL/路径 | 备注 |",
        "|---|---:|---:|---:|---:|---|---|",
    ]
    for _, row in sources.iterrows():
        error = str(row.get("error", "") or "").replace("|", " ")
        lines.append(
            f"| {row['name']} | {row['type']} | {row['status']} | {row.get('confidence_label', '')}/{int(row.get('confidence_score', 0))} | {int(row['text_chars'])} | {row['url_or_path']} | {error} |"
        )
    lines.extend(
        [
            "",
            "## 输出文件",
            "",
            "- HTML报告：`outputs/demo_report.html`",
            "- Excel底表：`outputs/talent_supply_demand_demo.xlsx`",
            "",
            "## 结构化表检查",
            "",
        ]
    )
    for name, df in tables.items():
        lines.append(f"- `{name}`：{len(df)} 行，{len(df.columns)} 列")
    lines.extend(
        [
            "",
            "## 后续接入真实数据后应替换/新增",
            "",
            "- 高校：继续自动抓取就业质量报告、招生计划、课程大纲全文；人工数据作为后续增强，不作为当前前置条件。",
            "- 产业：继续扩展企业官网、校园招聘页、政府招聘专场和公开招聘页，形成季度级岗位样本库。",
            "- 模型：公开样本量足够后，用岗位时间序列替代情景增长因子；获得真实供给人数后再把岗位缺口指数升级为人数缺口。",
        ]
    )
    path.write_text("\n".join(lines), encoding="utf-8")
    return str(path)


def run_self_tests(skills: pd.DataFrame, matcher: Optional[SkillVectorMatcher] = None) -> None:
    v1 = np.array([1.0, 1.0, 0.0])
    v2 = np.array([1.0, 1.0, 0.0])
    v3 = np.array([0.0, 0.0, 1.0])
    assert cosine_score(v1, v2) > 99.9
    assert cosine_score(v1, v3) == 0
    assert skill_gap_score(np.array([100.0, 50.0]), np.array([100.0, 50.0])) < 1
    assert skill_gap_score(np.array([100.0, 50.0]), np.array([0.0, 0.0])) > 80
    vector = skill_vector_from_text("硬件描述语言 Verilog 与 SystemVerilog UVM 验证", skills, matcher)
    assert vector.get("S017", 0) > 0 and vector.get("S018", 0) > 0 and vector.get("S019", 0) > 0
    vector_only = skill_vector_from_text("静态时序收敛与 PrimeTime timing signoff", skills, matcher)
    assert vector_only.get("S022", 0) > 0


def build_skill_match_audit(course_skill_matrix: pd.DataFrame, job_skill_mentions: pd.DataFrame) -> pd.DataFrame:
    rows: List[Dict[str, Any]] = []
    if not course_skill_matrix.empty:
        cols = [
            "course_id",
            "school",
            "program",
            "course_name",
            "skill_id",
            "skill",
            "category",
            "score",
            "keyword_score",
            "vector_similarity",
            "vector_score",
            "match_method",
        ]
        for _, row in course_skill_matrix[cols].head(600).iterrows():
            rows.append(
                {
                    "evidence_type": "course",
                    "evidence_id": row["course_id"],
                    "evidence_name": row["course_name"],
                    "owner": f"{row['school']} - {row['program']}",
                    "skill_id": row["skill_id"],
                    "skill": row["skill"],
                    "category": row["category"],
                    "final_score": row["score"],
                    "keyword_score": row["keyword_score"],
                    "vector_similarity": row["vector_similarity"],
                    "vector_score": row["vector_score"],
                    "match_method": row["match_method"],
                }
            )
    if not job_skill_mentions.empty:
        cols = [
            "open_job_id",
            "role_category",
            "skill_id",
            "skill",
            "category",
            "mention_score",
            "keyword_score",
            "vector_similarity",
            "vector_score",
            "match_method",
            "source_id",
        ]
        for _, row in job_skill_mentions[cols].head(600).iterrows():
            rows.append(
                {
                    "evidence_type": "public_job",
                    "evidence_id": row["open_job_id"],
                    "evidence_name": row["role_category"],
                    "owner": row["source_id"],
                    "skill_id": row["skill_id"],
                    "skill": row["skill"],
                    "category": row["category"],
                    "final_score": row["mention_score"],
                    "keyword_score": row["keyword_score"],
                    "vector_similarity": row["vector_similarity"],
                    "vector_score": row["vector_score"],
                    "match_method": row["match_method"],
                }
            )
    audit = pd.DataFrame(rows)
    if not audit.empty:
        audit = audit.sort_values(["match_method", "final_score"], ascending=[True, False]).reset_index(drop=True)
    return audit


def validate_outputs(tables: Dict[str, pd.DataFrame], html_path: str, excel_path: str, quality_path: str) -> None:
    required = [
        "schools",
        "programs",
        "courses",
        "jobs",
        "public_job_samples",
        "skills",
        "role_skill_matrix",
        "program_skill_matrix",
        "role_demand_heat",
        "skill_demand_heat",
        "metrics",
        "sources",
    ]
    for name in required:
        if name not in tables:
            raise RuntimeError(f"missing table: {name}")
        if tables[name].empty:
            raise RuntimeError(f"table is empty: {name}")
    for path in [html_path, excel_path, quality_path]:
        if not Path(path).exists() or Path(path).stat().st_size <= 0:
            raise RuntimeError(f"output not created: {path}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Run Shanghai IC talent supply-demand demo")
    parser.add_argument("--skip-fetch", action="store_true", help="Use cached raw text files where available")
    args = parser.parse_args()

    start = time.time()
    ensure_dirs()
    sources = read_json(SOURCES_PATH)
    skills = load_skills()
    skill_matcher = SkillVectorMatcher(skills)
    run_self_tests(skills, skill_matcher)

    if args.skip_fetch:
        records = []
        raw_texts = {}
        for source in sources:
            confidence_label, confidence_score = source_confidence(source)
            text_path = RAW_DIR / f"{safe_filename(source['id'])}.txt"
            text = text_path.read_text(encoding="utf-8") if text_path.exists() else ""
            fallback_note = ""
            configured_hints = source.get("course_hints", []) or source.get("job_hints", [])
            if not text and source["type"] == "local_docx" and source.get("fallback_text"):
                text = normalize_space(str(source["fallback_text"]))
                fallback_note = "used configured fallback summary"
            elif not text and configured_hints:
                text = "\n".join(configured_hints)
                fallback_note = "used configured public evidence hints"
            raw_texts[source["id"]] = text
            records.append(
                {
                    "source_id": source["id"],
                    "name": source["name"],
                    "type": source["type"],
                    "url_or_path": source_url(source),
                    "use": source.get("use", ""),
                    "status": "fallback" if fallback_note else ("ok" if text else "failed"),
                    "confidence_label": confidence_label,
                    "confidence_score": confidence_score,
                    "text_chars": len(text),
                    "raw_cache_path": "",
                    "text_cache_path": str(text_path),
                    "content_type": "",
                    "error": fallback_note or ("" if text else "missing cache"),
                }
            )
        source_records = pd.DataFrame(records)
    else:
        source_records, raw_texts = cache_and_extract_sources(sources)

    schools, programs, courses, source_records = build_school_program_course_tables(
        sources, source_records, raw_texts, skills, skill_matcher
    )
    growth_rate, growth_note = detect_industry_growth(raw_texts)
    (
        jobs,
        role_matrix,
        forecast,
        public_job_samples,
        job_skill_mentions,
        role_demand_heat,
        skill_demand_heat,
    ) = build_job_and_role_tables(skills, growth_rate, sources, source_records, raw_texts, skill_matcher)
    program_matrix, course_skill_matrix = build_program_skill_matrix(programs, courses, skills, skill_matcher)
    regional_absorption = build_regional_absorption_table()
    metrics, skill_gap = build_metrics(programs, role_matrix, program_matrix, forecast, regional_absorption, skills)
    if skill_demand_heat.empty:
        skill_gap["public_job_mentions"] = 0
        skill_gap["open_job_skill_heat"] = 0.0
    else:
        skill_gap = skill_gap.merge(
            skill_demand_heat[["skill_id", "public_job_mentions", "open_job_skill_heat"]],
            on="skill_id",
            how="left",
        )
        skill_gap["public_job_mentions"] = skill_gap["public_job_mentions"].fillna(0).astype(int)
        skill_gap["open_job_skill_heat"] = skill_gap["open_job_skill_heat"].fillna(0).round(2)

    match_heatmap = metrics.pivot_table(
        index=["school", "program"], columns="role_category", values="supply_demand_match_score", aggfunc="mean"
    ).reset_index()
    raw_text_samples = pd.DataFrame(
        [
            {
                "source_id": source_id,
                "text_sample": textwrap.shorten(text.replace("\n", " "), width=900, placeholder="..."),
            }
            for source_id, text in raw_texts.items()
        ]
    )
    method_notes = pd.DataFrame(
        [
            {"item": "供需匹配度", "definition": "岗位技能向量与专业课程技能向量余弦相似度，0-100分"},
            {"item": "技能匹配模型", "definition": "显式技能词命中 + 字符n-gram TF-IDF向量检索融合；当前无深度embedding依赖，后续可替换为BGE/SentenceTransformer"},
            {"item": "结构偏离度", "definition": "需求技能分布与供给技能分布的Jensen-Shannon距离，0-100分"},
            {"item": "技能缺口指数", "definition": "岗位技能权重中未被课程供给覆盖的正差额，0-100分"},
            {"item": "公开招聘需求热度", "definition": "公开招聘页抽取岗位样本数、岗位能力标准和产业增长信号融合得到，不代表真实招聘总量"},
            {"item": "岗位缺口指数", "definition": "预测需求指数减供给匹配能力；当前版本不代表真实人数"},
            {"item": "专业预警指数", "definition": "0.35×匹配不足 + 0.25×结构偏离 + 0.25×技能缺口 + 0.15×低区域吸纳风险"},
            {"item": "区域吸纳指数", "definition": "产业信号、岗位信号、薪资可得性三类公开信号加权"},
            {"item": "来源可信度", "definition": "官方文件/标准/PDF较高，公开招聘页和新闻辅助较中等；分值进入岗位样本证据权重"},
            {"item": "预测口径", "definition": growth_note},
        ]
    )
    skill_match_audit = build_skill_match_audit(course_skill_matrix, job_skill_mentions)

    tables = {
        "sources": source_records,
        "raw_text_samples": raw_text_samples,
        "schools": schools,
        "programs": programs,
        "courses": courses,
        "jobs": jobs,
        "public_job_samples": public_job_samples,
        "job_skill_mentions": job_skill_mentions,
        "skill_match_audit": skill_match_audit,
        "skills": skills.drop(columns=["alias_list"]),
        "role_skill_matrix": role_matrix,
        "program_skill_matrix": program_matrix,
        "course_skill_matrix": course_skill_matrix,
        "forecast": forecast,
        "role_demand_heat": role_demand_heat,
        "skill_demand_heat": skill_demand_heat,
        "metrics": metrics,
        "match_heatmap": match_heatmap,
        "skill_gap_top10": skill_gap.head(10),
        "regional_absorption": regional_absorption,
        "method_notes": method_notes,
    }
    save_processed_csv(tables)
    html_path = generate_html_report(
        source_records,
        programs,
        courses,
        jobs,
        public_job_samples,
        role_demand_heat,
        skill_demand_heat,
        skills,
        metrics,
        skill_gap,
        regional_absorption,
        growth_note,
    )
    excel_path = write_excel_workbook(tables, html_path)
    quality_path = write_data_quality_markdown(source_records, growth_note, tables, html_path, excel_path)
    validate_outputs(tables, html_path, excel_path, quality_path)

    log(f"done in {time.time() - start:.1f}s")
    log(f"html: {html_path}")
    log(f"excel: {excel_path}")
    log(f"quality: {quality_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
