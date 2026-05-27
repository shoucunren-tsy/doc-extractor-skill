#!/usr/bin/env python3
"""
文献指标提取器 (Document Indicator Extractor)
==============================================
从 PDF、Word、Excel、TXT 中批量提取结构化指标，自动分类统计并输出多工作表 Excel。

流程:
  1. 快速列出文献 → 2. 样本文献测试 (2-3篇, 需用户确认) → 3. 批量提取 → 4. 输出 Excel

用法:
    python doc_extractor.py

依赖:
    pip install pdfplumber python-docx openpyxl pandas tqdm anthropic openai
"""

import os
import sys
import json
import random
import base64
import argparse
from datetime import datetime
from typing import List, Dict, Optional, Tuple
from dataclasses import dataclass, field, asdict
from collections import Counter, defaultdict

import pdfplumber
import docx
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from tqdm import tqdm
from concurrent.futures import ThreadPoolExecutor, as_completed


# ============================================================
# 配置
# ============================================================

@dataclass
class Config:
    """提取任务配置。"""
    doc_dir: str = ""
    output_path: str = ""
    indicators: List[str] = field(default_factory=list)
    api_type: str = "claude"
    api_key: str = ""
    model: str = ""
    sample_test: bool = True
    sample_size: int = 3
    max_text_length: int = 0
    max_workers: int = 1
    domain: str = ""                 # 文献领域
    references: List[str] = field(default_factory=list)  # 参考文件路径

    def save(self, path: str):
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(asdict(self), f, ensure_ascii=False, indent=2)
        print(f"配置已保存: {path}")

    @staticmethod
    def load(path: str) -> "Config":
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return Config(**data)


# ============================================================
# 模块 1: 文档解析器
# ============================================================

class DocumentReader:
    """支持 PDF(文本型)、DOCX、XLSX、TXT 的读取与扫描件检测。"""

    SUPPORTED_FORMATS = {'.pdf', '.docx', '.xlsx', '.xls', '.txt'}

    @staticmethod
    def is_supported(filepath: str) -> bool:
        return os.path.splitext(filepath)[1].lower() in DocumentReader.SUPPORTED_FORMATS

    def read_text(self, filepath: str) -> List[Dict]:
        """读取文档内容，返回 [{page_num, text}, ...]。"""
        ext = os.path.splitext(filepath)[1].lower()
        reader = {
            '.pdf': self._read_pdf,
            '.docx': self._read_docx,
            '.xlsx': self._read_xlsx,
            '.xls': self._read_xlsx,
            '.txt': self._read_txt,
        }.get(ext)
        if not reader:
            raise ValueError(f"不支持的文件格式: {ext}")
        return reader(filepath)

    def _read_pdf(self, filepath: str) -> List[Dict]:
        text_pages = []
        with pdfplumber.open(filepath) as pdf:
            for i, page in enumerate(pdf.pages):
                page_text = page.extract_text() or ""
                text_pages.append({"page_num": i + 1, "text": page_text.strip()})

        total_chars = sum(len(p["text"]) for p in text_pages)
        if total_chars < 30:
            raise ValueError(f"扫描件或不可读PDF (仅有 {total_chars} 个字符)")
        return text_pages

    def _read_docx(self, filepath: str) -> List[Dict]:
        doc = docx.Document(filepath)
        text = "\n".join(p.text for p in doc.paragraphs)
        return [{"page_num": 0, "text": text}]

    def _read_xlsx(self, filepath: str) -> List[Dict]:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        all_text = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows_text = []
            for row in ws.iter_rows(values_only=True):
                row_str = " | ".join(str(c) for c in row if c is not None)
                if row_str.strip():
                    rows_text.append(row_str)
            if rows_text:
                all_text.append(f"=== Sheet: {sheet_name} ===\n" + "\n".join(rows_text))
        return [{"page_num": 0, "text": "\n".join(all_text)}]

    def _read_txt(self, filepath: str) -> List[Dict]:
        with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
            return [{"page_num": 0, "text": f.read()}]


# ============================================================
# 模块 2: 指标提取器 (LLM API)
# ============================================================

# 图片格式常量
IMAGE_EXTENSIONS = {'.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp'}

# 支持 Vision 能力的 API
VISION_API_TYPES = {"claude", "openai", "qwen"}


class IndicatorExtractor:
    """调用 LLM API 从文本中提取结构化指标。
    支持：
    - 多模态参考（图片/文档样例，vision API 直接传图）
    - 自动读取参考文件内容辅助提取
    - 重试机制
    """

    def __init__(self, api_type: str = "claude", api_key: str = None, model: str = None, max_text_length: int = 0):
        self.api_type = api_type
        self._max_text_length = max_text_length
        api_key = api_key or os.environ.get(f"{api_type.upper()}_API_KEY", "")
        if not api_key:
            raise ValueError(
                f"请提供 {api_type} 的 API Key（通过参数或在环境变量设置 {api_type.upper()}_API_KEY）"
            )

        if api_type == "claude":
            from anthropic import Anthropic
            self.client = Anthropic(api_key=api_key)
            self.model = model or "claude-sonnet-4-20250514"
        elif api_type in ("openai", "deepseek", "qwen"):
            from openai import OpenAI
            base_urls = {
                "deepseek": "https://api.deepseek.com",
                "qwen": "https://dashscope.aliyuncs.com/compatible-mode/v1",
            }
            base_url = base_urls.get(api_type)
            self.client = OpenAI(api_key=api_key, base_url=base_url)
            model_defaults = {
                "deepseek": "deepseek-chat",
                "qwen": "qwen-max",
                "openai": "gpt-4o",
            }
            self.model = model or model_defaults[api_type]
        else:
            raise ValueError(f"不支持的 API 类型: {api_type}。支持: claude, openai, deepseek, qwen")

        self._vision = api_type in VISION_API_TYPES

    def _load_references(self, references: List[str]) -> Tuple[str, List[str]]:
        """
        加载参考文件，返回 (文本上下文, 图片路径列表)。
        - 文本文件 (PDF/DOCX/TXT): 提取文本
        - 图片文件 (PNG/JPG/等): 返回路径（vision API 可直接传图）
        - 其他文件: 仅提及文件名
        """
        text_parts = []
        image_paths = []

        for ref_path in references:
            ref_path = ref_path.strip().strip('"').strip("'")
            if not os.path.exists(ref_path):
                text_parts.append(f"  [参考文件不存在: {ref_path}]")
                continue

            ext = os.path.splitext(ref_path)[1].lower()
            basename = os.path.basename(ref_path)

            # 图片文件
            if ext in IMAGE_EXTENSIONS:
                image_paths.append(ref_path)
                text_parts.append(f"  [参考图片: {basename}]")
                continue

            # PDF / DOCX / TXT — 提取文本
            try:
                if ext == ".pdf":
                    reader = DocumentReader()
                    pages = reader._read_pdf(ref_path)
                    ref_text = "\n".join(p["text"] for p in pages)
                elif ext == ".docx":
                    doc = docx.Document(ref_path)
                    ref_text = "\n".join(p.text for p in doc.paragraphs)
                elif ext == ".txt":
                    with open(ref_path, "r", encoding="utf-8", errors="replace") as f:
                        ref_text = f.read()
                else:
                    text_parts.append(f"  [参考文件: {basename}]")
                    continue

                # 截断过长的参考文本
                if len(ref_text) > 2000:
                    ref_text = ref_text[:2000] + "\n...(截断)"
                text_parts.append(f"  [参考文档: {basename}]\n{ref_text}")

            except Exception as e:
                text_parts.append(f"  [参考文件读取失败: {basename} - {e}]")

        ref_context = ""
        if text_parts:
            ref_context = "\n--- 参考样例（请严格按照此格式提取指标）---\n" + "\n\n".join(text_parts) + "\n--- 参考结束 ---\n"

        return ref_context, image_paths

    def _build_prompt(self, text: str, domain: str = "", ref_text_context: str = "") -> str:
        """构建提取 prompt：提取引用信息 + 指标清单。（中英文通用）"""
        domain_str = f"\n文献所属领域：{domain}\n" if domain else ""

        prompt = f"""你是一个文献指标提取专家。请从以下文献文本中提取所有出现在表格或正文中的指标性数据。

文献所属领域：{domain_str}

【语言自适应说明】
- 本系统支持中英文文献
- 如果文献是英文，指标名称和含义保留英文；如果文献是中文，保留中文
- 引用格式根据文献语言自动适配：中文文献用 GB/T 7714，英文文献用 APA

任务一：提取引用信息
- title：文献完整标题（保留原文语言）
- authors：所有作者（逗号分隔）
- year：发表年份
- journal：期刊名称
- doi：DOI号
- citation_format：根据文献语言自动适配格式
  · 中文文献：GB/T 7714（作者. 题名[J]. 期刊名, 年, 卷(期): 页码.）
  · 英文文献：APA（Author, A. A., & Author, B. B. (Year). Title. Journal Name, Volume(Issue), Pages.）

任务二：提取指标层级结构
提取该文献中所有表格和正文里列出的指标，无论是指标体系、评价维度、还是统计数据，只要具备"类别→指标名称→含义/说明"这种结构都提取。

注意：不同文献对指标的组织层级不同。有的只有 1 级（直接列指标），有的分 2 级（类别→指标），有的分 3 级（一级→二级→三级）。
请根据文献实际内容，动态判断层级深度并提取。

提取规则：
1. **完整提取**：提取每一个指标行，不要遗漏表格中的任何一行
2. **层级对应**：如果文献表格有"一级指标""二级指标""三级指标"，则 level1=一级, dimension=二级, indicator_name=三级
3. **权重保留**：如果指标带有权重值或数值，在 indicator_name 中保留（如"指标名（0.025）"）
4. **语言保留**：indicator_name 和 indicator_meaning 使用与文献正文相同的语言（英文文献用英文，中文文献用中文）

每个指标输出的字段：
- level1：最顶层类别 / 一级指标（没有则 null）
- dimension：中间层类别 / 二级指标（没有则 null）
- indicator_name：具体指标名称 / 三级指标（必填）
- indicator_meaning：该指标的含义或测量内容，一句话概括（语言与文献一致）

JSON格式输出：
{{"citation":{{"title":"...","authors":"...","year":数字,"journal":"...","doi":"...","citation_format":"..."}},"indicators":[{{"level1":"...或null","dimension":"...或null","indicator_name":"...","indicator_meaning":"..."}}]}}

重要原则：
- level1、dimension、indicator_name 三者层级依次递减，不要重复
- **提取每一个指标，不要遗漏**
- 尽量保留指标在原文中的原始名称
- 没有找到任何指标则 indicators 设为 []
- 只输出 JSON，不要其他内容

文献文本：
{text[:self._get_max_text_length()]}"""
        return prompt

    def extract(self, text: str,
                metadata: Optional[Dict] = None,
                domain: str = "",
                references: List[str] = None) -> dict:
        """
        从文本中提取引用信息 + 评价指标清单。

        Returns:
            dict: {
                "citation": {"title", "authors", "year", "journal", "doi", "citation_format"},
                "indicators": [{"level1", "dimension", "indicator_name", "indicator_meaning"}, ...]
            }
        - references: 参考文件路径列表
        - domain: 文献领域
        """
        ref_text_context = ""
        ref_images = []
        if references:
            ref_text_context, ref_images = self._load_references(references)

        prompt = self._build_prompt(text, domain, ref_text_context)

        filename = (metadata or {}).get("filename", "")
        default_citation = {
            "title": filename, "authors": None, "year": None,
            "journal": None, "doi": None, "citation_format": filename
        }

        max_retries = 2
        for attempt in range(max_retries + 1):
            try:
                content = self._call_api(prompt, ref_images)
                json_str = self._extract_json(content)
                result = json.loads(json_str)
                break
            except Exception as e:
                if attempt < max_retries:
                    continue
                result = {"citation": dict(default_citation), "indicators": []}

        # 添加来源信息到每条指标
        for ind in result.get("indicators", []):
            ind["source_file"] = filename

        return result

    def _call_api(self, prompt: str, images: List[str] = None) -> str:
        """调用 LLM API，支持多模态（图片 + 文本）。"""
        images = images or []

        if self.api_type == "claude":
            # Claude 多模态
            content_parts = [{"type": "text", "text": prompt}]
            for img_path in images:
                try:
                    ext = os.path.splitext(img_path)[1].lower().lstrip(".")
                    if ext == "jpg":
                        ext = "jpeg"
                    with open(img_path, "rb") as f:
                        img_b64 = base64.b64encode(f.read()).decode()
                    content_parts.append({
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": f"image/{ext}",
                            "data": img_b64,
                        }
                    })
                except Exception as e:
                    content_parts.append({"type": "text", "text": f"[图片加载失败: {img_path} - {e}]"})

            response = self.client.messages.create(
                model=self.model,
                max_tokens=16000,
                temperature=0.05,
                messages=[{"role": "user", "content": content_parts}],
            )
            return response.content[0].text

        else:
            # OpenAI 格式（含 Qwen、DeepSeek）
            content_parts = [{"type": "text", "text": prompt}]
            for img_path in images:
                try:
                    ext = os.path.splitext(img_path)[1].lower().lstrip(".")
                    if ext == "jpg":
                        ext = "jpeg"
                    with open(img_path, "rb") as f:
                        img_b64 = base64.b64encode(f.read()).decode()
                    content_parts.append({
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/{ext};base64,{img_b64}",
                            "detail": "high",
                        }
                    })
                except Exception as e:
                    content_parts.append({"type": "text", "text": f"[图片加载失败: {img_path} - {e}]"})

            # DeepSeek 不支持图片，只用文本
            if self.api_type == "deepseek":
                content_parts = [{"type": "text", "text": prompt}]
                if images:
                    content_parts.append({
                        "type": "text",
                        "text": f"\n[注: 用户提供了 {len(images)} 张参考图片，但当前模型不支持视觉识别。图片路径: {', '.join(images)}]"
                    })

            response = self.client.chat.completions.create(
                model=self.model,
                messages=[{"role": "user", "content": content_parts}],
                temperature=0.05,
                max_tokens=16000,
            )
            return response.choices[0].message.content

    def _extract_json(self, text: str) -> str:
        """从 LLM 回复中提取 JSON 部分。"""
        # 优先处理```json或```包裹
        if "```json" in text:
            start = text.index("```json") + 7
            end = text.index("```", start)
            return text[start:end].strip()
        if "```" in text:
            parts = text.split("```")
            for part in parts:
                part = part.strip()
                if part.startswith("{") or part.startswith("["):
                    return part

        # 处理纯 JSON（以 { 开头）
        stripped = text.strip()
        if stripped.startswith("{"):
            depth = 0
            for i in range(len(stripped)):
                if stripped[i] == "{":
                    depth += 1
                elif stripped[i] == "}":
                    depth -= 1
                    if depth == 0:
                        return stripped[:i + 1]

        # 处理纯 JSON 数组（以 [ 开头）
        if stripped.startswith("["):
            depth = 0
            for i in range(len(stripped)):
                if stripped[i] == "[":
                    depth += 1
                elif stripped[i] == "]":
                    depth -= 1
                    if depth == 0:
                        return stripped[:i + 1]

        # 在文本中查找 JSON
        if "{" in stripped:
            start = stripped.index("{")
            depth = 0
            for i in range(start, len(stripped)):
                if stripped[i] == "{":
                    depth += 1
                elif stripped[i] == "}":
                    depth -= 1
                    if depth == 0:
                        return stripped[start:i + 1]
        if "[" in stripped:
            start = stripped.index("[")
            depth = 0
            for i in range(start, len(stripped)):
                if stripped[i] == "[":
                    depth += 1
                elif stripped[i] == "]":
                    depth -= 1
                    if depth == 0:
                        return stripped[start:i + 1]
        return stripped

    def _get_max_text_length(self):
        return self._max_text_length if self._max_text_length > 0 else 10**9


# ============================================================
# 模块 3: 分类统计引擎
# ============================================================

class StatsEngine:
    """对提取的指标数据进行自动分类和统计。"""

    @staticmethod
    def completeness_report(df: pd.DataFrame, total_files: int,
                            indicators: List[str]) -> pd.DataFrame:
        rows = []
        for ind in indicators:
            subset = df[df["indicator"] == ind]
            found = subset[subset["value"] != "未找到"]
            rows.append({
                "指标名称": ind,
                "应提取数": total_files,
                "成功提取": len(found),
                "未找到": total_files - len(found),
                "提取率": f"{len(found) / total_files * 100:.1f}%",
            })
        return pd.DataFrame(rows)

    @staticmethod
    def frequency_by_indicator(df: pd.DataFrame) -> pd.DataFrame:
        """统计每个指标在多少篇不同文献中出现。"""
        if "paper_name" in df.columns and "indicator_name" in df.columns:
            # 按 (paper_name, indicator_name) 去重，避免同一篇文献重复计数
            unique_pairs = df[["paper_name", "indicator_name"]].drop_duplicates()
            freq = unique_pairs.groupby("indicator_name").size().reset_index(name="出现次数")
        else:
            freq = df.groupby("indicator_name").size().reset_index(name="出现次数")
        return freq.sort_values("出现次数", ascending=False)

    @staticmethod
    def dimension_stats(df: pd.DataFrame) -> pd.DataFrame:
        """按维度分组统计（过滤空维度）。"""
        df_f = df[df["dimension"].notna() & (df["dimension"] != "")].copy() if "dimension" in df.columns else df
        grouped = df_f.groupby("dimension").agg(
            指标出现总次数=("indicator_name", "count"),
            唯一指标数=("indicator_name", lambda x: x.nunique()),
        ).reset_index()
        return grouped.sort_values("指标出现总次数", ascending=False)

    @staticmethod
    def level1_stats(df: pd.DataFrame) -> pd.DataFrame:
        """按一级分类 (level1) 分组统计（过滤空分类）。"""
        if "level1" not in df.columns:
            return pd.DataFrame()
        df_f = df[df["level1"].notna() & (df["level1"] != "")].copy()
        if df_f.empty:
            return pd.DataFrame()
        grouped = df_f.groupby("level1").agg(
            指标出现总次数=("indicator_name", "count"),
            唯一指标数=("indicator_name", lambda x: x.nunique()),
        ).reset_index()
        return grouped.sort_values("指标出现总次数", ascending=False)

    @staticmethod
    def paper_richness_rank(df: pd.DataFrame) -> pd.DataFrame:
        """每篇论文贡献了多少个唯一指标。"""
        if "paper_name" in df.columns and "indicator_name" in df.columns:
            unique = df[["paper_name", "indicator_name"]].drop_duplicates()
            rank = unique.groupby("paper_name").size().reset_index(name="提取指标数量")
        else:
            rank = df.groupby("paper_name").size().reset_index(name="提取指标数量")
        # 合并引用格式
        if "citation_format" in df.columns:
            cites = df[["paper_name", "citation_format"]].drop_duplicates("paper_name")
            rank = rank.merge(cites, on="paper_name", how="left")
        return rank.sort_values("提取指标数量", ascending=False)

    @staticmethod
    def top5_by_dimension(df: pd.DataFrame) -> pd.DataFrame:
        """每个维度出现频率最高的5个指标（过滤空维度）。"""
        df_f = df[df["dimension"].notna() & (df["dimension"] != "")].copy() if "dimension" in df.columns else df
        if df_f.empty:
            return pd.DataFrame()

        if "paper_name" in df_f.columns and "indicator_name" in df_f.columns:
            unique_pairs = df_f[["dimension", "paper_name", "indicator_name"]].drop_duplicates()
            grouped = unique_pairs.groupby(["dimension", "indicator_name"]).size().reset_index(name="count")
        else:
            grouped = df_f.groupby(["dimension", "indicator_name"]).size().reset_index(name="count")

        top5 = grouped.groupby("dimension", group_keys=False)[["dimension", "indicator_name", "count"]].apply(
            lambda x: x.nlargest(min(5, len(x)), "count")
        ).reset_index(drop=True)
        return top5.sort_values(["dimension", "count"], ascending=[True, False])

    @staticmethod
    def cross_analysis(df: pd.DataFrame, indicator_x: str,
                       indicator_y: str) -> pd.DataFrame:
        x_data = df[df["indicator"] == indicator_x][["source_file", "value"]]
        y_data = df[df["indicator"] == indicator_y][["source_file", "value"]]
        merged = pd.merge(x_data, y_data, on="source_file",
                          suffixes=(f"_{indicator_x}", f"_{indicator_y}"))
        return merged

    @staticmethod
    def auto_classify_texts(values: List[str]) -> Dict[str, List[str]]:
        patterns = {
            "年份类": lambda v: len(v) == 4 and v.isdigit(),
            "法律法规": lambda v: any(k in v for k in ["法", "条例", "规定", "办法", "通知"]),
            "机构类": lambda v: any(k in v for k in ["部", "局", "委", "办", "厅", "院"]),
            "标准规范": lambda v: any(k in v for k in ["标准", "规范", "指南", "规程"]),
        }
        result = defaultdict(list)
        for v in values:
            matched = False
            for cat, pred in patterns.items():
                if pred(v):
                    result[cat].append(v)
                    matched = True
                    break
            if not matched:
                result["其他"].append(v)
        return dict(result)

    @staticmethod
    def source_statistics(df: pd.DataFrame) -> pd.DataFrame:
        stats = df.groupby("source_file").agg(
            指标数量=("indicator", "count"),
            成功提取=("value", lambda x: (x != "未找到").sum()),
            未找到=("value", lambda x: (x == "未找到").sum()),
        ).reset_index()
        stats["提取率"] = (stats["成功提取"] / stats["指标数量"] * 100).round(1).astype(str) + "%"
        return stats.sort_values("指标数量", ascending=False)


# ============================================================
# 模块 4: Excel 输出器
# ============================================================

class ExcelWriter:
    """将提取结果输出为多工作表 Excel。"""

    THEMES = {
        "detail": {"header_fill": "4472C4", "header_font": "FFFFFF"},
        "stats": {"header_fill": "548235", "header_font": "FFFFFF"},
        "completeness": {"header_fill": "BF8F00", "header_font": "FFFFFF"},
        "sources": {"header_fill": "7030A0", "header_font": "FFFFFF"},
        "rank": {"header_fill": "C00000", "header_font": "FFFFFF"},
        "top5": {"header_fill": "2F5496", "header_font": "FFFFFF"},
        "failure": {"header_fill": "808080", "header_font": "FFFFFF"},
        "citlist": {"header_fill": "385723", "header_font": "FFFFFF"},
    }

    def __init__(self, output_path: str):
        self.output_path = output_path
        self.wb = Workbook()
        self.wb.remove(self.wb.active)

    def _write_sheet(self, sheet_name: str, df: pd.DataFrame, theme_key: str):
        ws = self.wb.create_sheet(sheet_name)
        theme = self.THEMES.get(theme_key, self.THEMES["detail"])

        headers = list(df.columns)
        header_fill = PatternFill(
            start_color=theme["header_fill"],
            end_color=theme["header_fill"],
            fill_type="solid"
        )
        for col_idx, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = Font(bold=True, color=theme["header_font"], size=11)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for row_idx, (_, row) in enumerate(df.iterrows(), 2):
            for col_idx, header in enumerate(headers, 1):
                val = row[header]
                if pd.isna(val):
                    val = ""
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        ws.freeze_panes = "A2"

        for col_idx, header in enumerate(headers, 1):
            col_letter = get_column_letter(col_idx)
            col_width = max(10, min(40, len(str(header)) * 2))
            for row_idx in range(2, min(len(df) + 2, 20)):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val:
                    col_width = max(col_width, min(50, len(str(val)) * 1.5))
            ws.column_dimensions[col_letter].width = col_width

    def add_detail_sheet(self, df: pd.DataFrame):
        self._write_sheet("指标明细", df, "detail")

    def add_stats_sheet(self, df: pd.DataFrame):
        self._write_sheet("指标频次统计", df, "stats")

    def add_dimension_stats_sheet(self, df: pd.DataFrame):
        self._write_sheet("维度分组统计", df, "stats")

    def add_paper_richness_sheet(self, df: pd.DataFrame):
        self._write_sheet("论文丰富度排名", df, "rank")

    def add_dimension_top5_sheet(self, df: pd.DataFrame):
        self._write_sheet("各维度TOP5指标", df, "top5")

    def add_failure_sheet(self, df: pd.DataFrame):
        self._write_sheet("失败论文列表", df, "failure")

    def add_source_list_sheet(self, df: pd.DataFrame):
        self._write_sheet("文献来源清单", df, "citlist")

    def add_completeness_sheet(self, df: pd.DataFrame):
        self._write_sheet("提取完整率", df, "completeness")

    def add_source_sheet(self, df: pd.DataFrame):
        self._write_sheet("文献清单", df, "sources")

    def add_cross_sheet(self, df: pd.DataFrame, title: str = "来源统计"):
        self._write_sheet(title, df, "stats")

    def save(self):
        self.wb.save(self.output_path)
        print(f"\n✓ 结果已保存: {self.output_path}")


# ============================================================
# 模块 5: 主流程
# ============================================================

def list_documents(doc_dir: str) -> List[str]:
    """快速列出目录中所有支持的文献（仅扫描文件名，不读取内容）。"""
    all_files = []
    for f in sorted(os.listdir(doc_dir)):
        fpath = os.path.join(doc_dir, f)
        if os.path.isfile(fpath) and DocumentReader.is_supported(fpath):
            all_files.append(fpath)
    return all_files


def read_single_file(fpath: str) -> Tuple[str, List[Dict]]:
    """读取单个文献内容。"""
    reader = DocumentReader()
    text_pages = reader.read_text(fpath)
    return fpath, text_pages


def run_sample_test(file_list: List[str],
                    extractor: IndicatorExtractor,
                    sample_size: int = 3,
                    domain: str = "",
                    references: List[str] = None) -> Tuple[List[Dict], List[str], List[Dict]]:
    """
    样本文献测试:
    1. 从文件列表中随机抽取 sample_size 篇
    2. 逐篇读取 → 调用API提取引用信息+指标 → 展示结果
    3. 返回 (指标结果列表, 失败文件列表, 引用信息列表)
    """
    sample = random.sample(file_list, min(sample_size, len(file_list)))

    print(f"\n{'='*60}")
    print(f"🧪 样本文献测试 (随机抽取 {len(sample)} 篇)")
    print(f"{'='*60}")

    all_indicators = []   # 展平的指标记录
    citation_records = []  # 引用信息
    failed_samples = []

    for fpath in sample:
        filename = os.path.basename(fpath)

        print(f"\n{'─'*50}")
        print(f"  📄 [{filename}]")
        sys.stdout.flush()

        # ---- Step 1: 读取文档 ----
        print(f"  → 正在解析文档...", end="")
        sys.stdout.flush()
        try:
            _, text_pages = read_single_file(fpath)
            full_text = "\n".join(p["text"] for p in text_pages)
            char_count = len(full_text)
            page_count = len(text_pages)
            print(f" 完成 ({page_count} 页, {char_count:,} 字符)")
        except Exception as e:
            print(f"  ✗ 读取失败: {e}")
            failed_samples.append((filename, str(e)))
            continue

        # ---- Step 2: API 提取 ----
        print(f"  → 正在调用API提取引用信息+指标...", end="")
        sys.stdout.flush()

        try:
            start_time = __import__('time').time()
            result = extractor.extract(full_text,
                                       {"filename": filename, "filepath": fpath},
                                       domain=domain, references=references)
            elapsed = __import__('time').time() - start_time
            citation = result.get("citation", {})
            indicators = result.get("indicators", [])

            print(f" 完成 ({elapsed:.1f}s)")

            # 显示引用信息
            title = citation.get("title", "")[:60]
            cite = citation.get("citation_format", "")
            print(f"  📋 标题: {title}")
            if cite:
                print(f"     引用: {cite[:80]}")
            if citation.get("doi"):
                print(f"     DOI: {citation['doi']}")

            # 显示指标
            if not indicators:
                print(f"  ⚠ 该文献未讨论指标，跳过")
            else:
                print(f"  ✓ 提取到 {len(indicators)} 个指标:")
                for ind in indicators:
                    dim = ind.get("dimension", "?")
                    name = ind.get("indicator_name", "?")
                    meaning = ind.get("indicator_meaning", "")[:60]
                    print(f"     [{dim}] {name}: {meaning}")

                # 构建展平记录（每条指标一行，包含完整引用信息）
                for ind in indicators:
                    record = {
                        "paper_name": filename,
                        "title": citation.get("title", filename),
                        "citation_format": citation.get("citation_format", ""),
                        "doi": citation.get("doi", ""),
                        "year": citation.get("year"),
                        "authors": citation.get("authors", ""),
                        "journal": citation.get("journal", ""),
                        "level1": ind.get("level1") or "",
                        "dimension": ind.get("dimension", ""),
                        "indicator_name": ind.get("indicator_name", ""),
                        "indicator_meaning": ind.get("indicator_meaning", ""),
                    }
                    all_indicators.append(record)

                # 记录引用信息（去重）
                cit_rec = {k: v for k, v in record.items()
                           if k in ("paper_name", "title", "citation_format",
                                    "doi", "year", "authors", "journal")}
                citation_records.append(cit_rec)

        except Exception as e:
            elapsed = __import__('time').time() - start_time
            print(f"  ✗ 提取失败 ({elapsed:.1f}s): {e}")
            failed_samples.append((filename, str(e)))

    # 汇总
    print(f"\n{'─'*50}")
    print(f"  测试汇总:")
    print(f"  测试文献: {len(sample)} 篇 | 成功: {len(sample) - len(failed_samples)} | 失败: {len(failed_samples)}")
    print(f"  共提取到 {len(all_indicators)} 条指标记录")
    if failed_samples:
        print(f"  失败的文献:")
        for name, err in failed_samples:
            print(f"    - {name}: {err}")
    print(f"{'─'*50}")

    return all_indicators, failed_samples, citation_records


def _process_single_file(fpath: str, extractor: IndicatorExtractor,
                         max_text_length: int, domain: str,
                         references: List[str] = None) -> dict:
    """处理单个文件：读取 + API 提取，返回结果字典。"""
    filename = os.path.basename(fpath)
    result = {"filename": filename, "fpath": fpath,
              "records": [], "citation": None, "error": None,
              "no_indicators": False, "indicator_count": 0}

    # Step 1: 读取文档
    try:
        _, text_pages = read_single_file(fpath)
        full_text = "\n".join(p["text"] for p in text_pages)
        char_count = len(full_text)
        page_count = len(text_pages)
        result["char_count"] = char_count
        result["page_count"] = page_count
    except Exception as e:
        result["error"] = str(e)
        return result

    if max_text_length > 0 and char_count > max_text_length:
        full_text = full_text[:max_text_length]

    # Step 2: API 提取
    try:
        start_time = __import__('time').time()
        api_result = extractor.extract(full_text,
                                       {"filename": filename, "filepath": fpath},
                                       domain=domain, references=references)
        elapsed = __import__('time').time() - start_time
        result["elapsed"] = elapsed

        citation = api_result.get("citation", {})
        indicators = api_result.get("indicators", [])

        result["citation"] = citation
        if not indicators:
            result["no_indicators"] = True
            return result

        paper_records = []
        for ind in indicators:
            record = {
                "paper_name": filename,
                "title": citation.get("title", filename),
                "citation_format": citation.get("citation_format", ""),
                "doi": citation.get("doi", ""),
                "year": citation.get("year"),
                "authors": citation.get("authors", ""),
                "journal": citation.get("journal", ""),
                "level1": ind.get("level1") or "",
                "dimension": ind.get("dimension", ""),
                "indicator_name": ind.get("indicator_name", ""),
                "indicator_meaning": ind.get("indicator_meaning", ""),
            }
            paper_records.append(record)

        result["records"] = paper_records
        result["indicator_count"] = len(indicators)

    except Exception as e:
        elapsed = __import__('time').time() - start_time
        result["error"] = f"提取失败 ({elapsed:.1f}s): {e}"

    return result


def batch_extract(file_list: List[str],
                  extractor: IndicatorExtractor,
                  max_text_length: int = 0,
                  domain: str = "",
                  references: List[str] = None,
                  max_workers: int = 1) -> Tuple[List[Dict], List[Tuple], List[Dict]]:
    """
    批量提取:
    读取 → API提取 → 返回 (指标记录列表, 失败列表, 引用记录列表)
    max_workers > 1 时启用多线程并行提取。
    """
    total = len(file_list)
    print(f"\n{'='*60}")
    print(f"📦 批量提取开始 (共 {total} 篇)")
    if max_workers > 1:
        print(f"⚡ 多线程并行模式（同时处理 {max_workers} 篇文献）")
    print(f"{'='*60}\n")

    all_indicators = []
    all_citations = []
    skipped_files = []
    paper_names_seen = set()
    no_indicator_count = 0

    if max_workers <= 1:
        # ─── 顺序模式（保持原有详细输出） ───
        for idx, fpath in enumerate(file_list, 1):
            filename = os.path.basename(fpath)
            print(f"{'─'*50}")
            print(f"  [{idx}/{total}] {filename}")

            # 读取
            print(f"  → 正在解析文档...", end="")
            sys.stdout.flush()
            res = _process_single_file(fpath, extractor, max_text_length, domain, references)

            if res["error"]:
                print(f"  ✗ 跳过 (不可读: {res['error']})" if "不可读" in str(res['error'])
                      else f"  ✗ {res['error']}")
                skipped_files.append((filename, res["error"]))
                continue

            print(f" 完成 ({res['page_count']} 页, {res['char_count']:,} 字符)")

            if res["no_indicators"]:
                no_indicator_count += 1
                print(f"  → API提取完成 ({res['elapsed']:.1f}s)")
                print(f"  ⚠ 该文献未讨论指标，跳过")
                continue

            print(f"  → API提取完成 ({res['elapsed']:.1f}s)")
            print(f"  ✓ 提取到 {res['indicator_count']} 个指标")
            for rec in res["records"][:5]:
                print(f"     [{rec.get('dimension','?')}] {rec.get('indicator_name','')}")
            if res["indicator_count"] > 5:
                print(f"     ... 及其他 {res['indicator_count']-5} 个指标")

            # 引用记录
            if filename not in paper_names_seen:
                paper_names_seen.add(filename)
                cit_rec = {k: v for k, v in res["records"][0].items()
                           if k in ("paper_name", "title", "citation_format",
                                    "doi", "year", "authors", "journal")}
                all_citations.append(cit_rec)

            all_indicators.extend(res["records"])

    else:
        # ─── 并行模式（使用 tqdm 进度条） ───
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {executor.submit(
                _process_single_file, fpath, extractor,
                max_text_length, domain, references
            ): fpath for fpath in file_list}

            for future in tqdm(as_completed(futures), total=total,
                               desc="并行提取中", unit="篇"):
                res = future.result()
                filename = res["filename"]

                if res["error"]:
                    skipped_files.append((filename, res["error"]))
                    continue

                if res["no_indicators"]:
                    no_indicator_count += 1
                    continue

                # 引用记录
                if filename not in paper_names_seen:
                    paper_names_seen.add(filename)
                    cit_rec = {k: v for k, v in res["records"][0].items()
                               if k in ("paper_name", "title", "citation_format",
                                        "doi", "year", "authors", "journal")}
                    all_citations.append(cit_rec)

                all_indicators.extend(res["records"])

    # 汇总
    success_count = total - len(skipped_files)
    print(f"\n{'='*50}")
    print(f"📊 批量提取完成")
    print(f"  总文献: {total} | 成功: {success_count} | 失败: {len(skipped_files)}")
    print(f"  含指标的文献: {len(all_citations)} | 无指标的文献: {no_indicator_count}")
    print(f"  共提取 {len(all_indicators)} 条指标记录")
    if skipped_files:
        print(f"\n  失败详情:")
        for name, err in skipped_files:
            print(f"    - {name}: {err}")
    print(f"{'='*50}")

    return all_indicators, skipped_files, all_citations


# 全局变量：存储提取结果
all_results = []
all_citation_records = []
all_failed_papers = []


def build_output(config: Config, indicators_df: pd.DataFrame,
                 failed_list: List[Tuple], cit_records: List[Dict],
                 total_papers: int):
    """构建多工作表 Excel。"""
    if indicators_df.empty:
        print("没有提取到任何指标。")
        return

    df = indicators_df

    # ---- 各工作表 ----
    freq = StatsEngine.frequency_by_indicator(df)
    dim_stats = StatsEngine.dimension_stats(df)
    l1_stats = StatsEngine.level1_stats(df)
    richness = StatsEngine.paper_richness_rank(df)
    top5 = StatsEngine.top5_by_dimension(df)

    # 失败列表
    failure_df = pd.DataFrame(failed_list,
                               columns=["论文名称", "失败原因"]) if failed_list else pd.DataFrame()

    # 文献来源清单（去重）
    cit_df = pd.DataFrame(cit_records) if cit_records else pd.DataFrame()

    # ---- 列选择（明细表只保留关键列） ----
    detail_cols = ["paper_name", "citation_format",
                   "level1", "dimension", "indicator_name", "indicator_meaning",
                   "doi", "year", "authors", "journal"]
    available_cols = [c for c in detail_cols if c in df.columns]
    detail_df = df[available_cols] if available_cols else df

    # ---- 写入 Excel ----
    writer = ExcelWriter(config.output_path)
    writer.add_detail_sheet(detail_df)
    writer.add_stats_sheet(freq)
    writer.add_dimension_stats_sheet(dim_stats)
    writer.add_paper_richness_sheet(richness)
    writer.add_dimension_top5_sheet(top5)
    if not l1_stats.empty:
        writer._write_sheet("一级分类统计", l1_stats, "stats")

    if not cit_df.empty:
        writer.add_source_list_sheet(cit_df)
    if not failure_df.empty:
        writer.add_failure_sheet(failure_df)

    writer.save()

    # ---- 摘要 ----
    n_papers_with_indicators = df["paper_name"].nunique() if "paper_name" in df.columns else 0
    n_indicators = df["indicator_name"].nunique() if "indicator_name" in df.columns else 0
    n_dimensions = df["dimension"].nunique() if "dimension" in df.columns else 0
    n_level1 = l1_stats["level1"].nunique() if not l1_stats.empty else 0

    print(f"\n{'='*60}")
    print("📊 提取摘要")
    print(f"{'='*60}")
    print(f"  总文献数: {total_papers}")
    print(f"  成功提取文献: {n_papers_with_indicators} 篇")
    print(f"  提取指标记录: {len(df)} 条")
    print(f"  唯一指标数: {n_indicators}")
    print(f"  指标维度数: {n_dimensions}")
    if n_level1:
        print(f"  一级分类数: {n_level1}")
    print(f"  提取失败: {len(failed_list)} 篇")
    print(f"\n  指标频次 TOP10:")
    for _, row in freq.head(10).iterrows():
        print(f"    {row['indicator_name']}: {row['出现次数']} 篇")
    print(f"\n  维度分布:")
    for _, row in dim_stats.iterrows():
        print(f"    {row['dimension']}: {row['唯一指标数']} 个唯一指标 (共 {row['指标出现总次数']} 次)")
    if not l1_stats.empty:
        print(f"\n  一级分类分布:")
        for _, row in l1_stats.iterrows():
            print(f"    {row['level1']}: {row['唯一指标数']} 个唯一指标 (共 {row['指标出现总次数']} 次)")


# 各 API 推荐模型列表
MODEL_SUGGESTIONS = {
    "claude": [
        "claude-sonnet-4-20250514    (推荐，平衡速度与质量)",
        "claude-opus-4-7-20250514    (最强，适合复杂提取)",
        "claude-haiku-4-20250514     (快速，适合简单提取)",
    ],
    "deepseek": [
        "deepseek-chat         (推荐，通用对话模型)",
        "deepseek-reasoner     (深度推理，适合复杂分析)",
        "deepseek-v4-flash     (快速推理，低延迟)",
        "deepseek-v4-pro       (专业增强版)",
        "deepseek-coder        (适合代码与技术分析)",
    ],
    "openai": [
        "gpt-4o            (推荐，最强通用模型)",
        "gpt-4o-mini       (轻量快速，性价比高)",
        "gpt-4.1           (最新增强版)",
        "gpt-4.1-mini      (轻量增强版)",
        "gpt-4.1-nano      (极速轻量版)",
    ],
    "qwen": [
        "qwen-max                (推荐，千问最强模型)",
        "qwen-plus               (增强版，平衡速度与质量)",
        "qwen-turbo              (快速版，适合简单任务)",
        "qwen2.5-72b-instruct    (千问2.5大模型, 强推理)",
        "qwen2.5-32b-instruct    (千问2.5中型, 性价比高)",
    ],
}

MODEL_DEFAULTS = {
    "claude": "claude-sonnet-4-20250514",
    "deepseek": "deepseek-chat",
    "openai": "gpt-4o",
    "qwen": "qwen-max",
}

# 领域指标建议
DOMAIN_SUGGESTIONS = {
    "人才评价": {
        "基本信息": "学历、职称、研究方向、所属机构、人才称号……",
        "科研产出": "论文数量、专利数量、著作数量、报告数量……",
        "科研影响力": "他引次数、H指数、ESI高被引论文、期刊影响因子……",
        "项目与经费": "主持项目数、国家级项目数、项目经费总额……",
        "团队建设": "团队规模、博硕导数量、培养人才数……",
        "社会服务": "决策咨询采纳、标准制定、成果转化收益……",
    },
    "关键核心技术": {
        "技术特征": "技术领域、IPC分类号、技术关键词、核心技术描述……",
        "发明人/团队": "发明人数量、申请人数量、合作机构、团队类型……",
        "创新竞争力": "被引用专利数量、引用科学文献数量、技术融合度……",
        "技术影响力": "扩展同族被引频次、技术基础、科学关联度……",
        "法律特征": "权利要求数、专利授权时间、法律状态、专利稳定性……",
        "市场特征": "扩展同族地区数量、质押次数、许可次数、市场活跃度……",
    },
    "高价值专利": {
        "法律维度": "权利要求数量、专利类型、授权时间、剩余有效期、法律状态……",
        "技术维度": "IPC分类号数量、被引次数、科学关联度、技术覆盖范围……",
        "市场维度": "专利族大小、许可次数、质押次数、诉讼情况、布局国家数……",
        "经济维度": "维持年数、转让次数、作价入股、质押融资金额……",
    },
    "政策分析": {
        "基本信息": "政策名称、文号、发布机构、发布日期、实施日期……",
        "政策类型": "法律/法规/规章/规范性文件、效力级别……",
        "核心内容": "政策目标、适用范围、核心条款、关键词……",
        "实施效果": "配套措施、监督机制、评估方式……",
    },
    "技术创新": {
        "技术基础": "技术领域、技术路线、关键技术、创新点……",
        "研发投入": "研发经费、研发人员、研发周期……",
        "产出成果": "专利产出、论文产出、标准制定、成果形式……",
        "应用前景": "产业化前景、市场应用、经济社会效益……",
    },
}

OTHER_DOMAIN = "其他领域"


def get_domain_suggestions(domain: str) -> dict:
    """根据领域返回指标维度建议。"""
    domain = domain.strip().lower()
    for key, suggestions in DOMAIN_SUGGESTIONS.items():
        if key in domain or domain in key:
            return suggestions
    return {}


def interactive_config() -> Config:
    """交互式配置引导。"""
    print("\n" + "="*60)
    print("📋 文献指标提取器 - 配置引导")
    print("="*60)

    cfg = Config()

    # 文献目录
    while True:
        path = input("\n📁 文献目录路径: ").strip().strip('"').strip("'")
        if os.path.isdir(path):
            cfg.doc_dir = path
            break
        print(f"  目录不存在: {path}，请重新输入")

    # 输出路径
    default_output = os.path.join(
        os.path.dirname(cfg.doc_dir.rstrip("/\\")),
        f"提取结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    )
    path = input(f"📄 输出 Excel 路径 (回车默认: {default_output}): ").strip().strip('"').strip("'")
    cfg.output_path = path or default_output

    # 领域识别
    print("\n" + "="*60)
    print("📌 第一步：文献领域识别")
    print("="*60)
    print("  这些文献属于哪个领域/主题？这有助于精准推荐指标。")
    print("  常见领域: 人才评价 | 关键核心技术 | 高价值专利 | 政策分析 | 技术创新")
    print("  您也可以自由输入其他领域名称。")
    domain = input("  领域: ").strip()
    cfg.domain = domain

    # 提供领域建议
    domain_suggestions = get_domain_suggestions(domain)
    if domain_suggestions:
        print(f"\n  📋 根据领域「{domain}」推荐的指标维度:")
        for dim, examples in domain_suggestions.items():
            print(f"     [{dim}] {examples}")
    else:
        print(f"  ✓ 已记录领域: {domain}")

    # 样本文档参考
    print("\n" + "="*60)
    print("📎 第二步：提供提取范例（可选但强烈推荐）")
    print("="*60)
    print("  提供 1-2 篇已标注好指标的样本文献或截图，AI 能更精准地")
    print("  理解您想要的提取格式和粒度。")
    print()
    print("  📍 文件需已存在于您电脑上，输入完整的文件路径即可")
    print("  📍 支持格式:")
    print("     · 图片 (.png/.jpg) — vision API 可直接看图理解提取样式")
    print("     · PDF / Word / TXT — 自动提取文字作为参考样例")
    print("  📍 多个文件用逗号分隔")
    print("  📍 直接回车跳过此项")
    print()
    ref_paths = input("  参考文件路径: ").strip()
    if ref_paths:
        cfg.references = [p.strip().strip('"').strip("'") for p in ref_paths.split(",")]
        print(f"  ✓ 已记录 {len(cfg.references)} 个参考文件")
    else:
        cfg.references = []
        print("  - 跳过，后续提取将基于通用指令")

    # 指标输入（改为动态提取方式）
    print("\n" + "="*60)
    print("📌 第三步：指标提取设置")
    print("="*60)
    print("  本系统会自动从每篇文献中提取它讨论/使用的指标。")
    print("  不需要手动输入指标名称，AI 会自动识别。")
    print()
    print("  ✅ 提取内容:")
    print("     · 文献引用信息（标题、作者、期刊、DOI、引用格式）")
    print("     · 指标清单（维度、指标名称、指标含义）")
    print("     · 每个指标自动标注来源文献")
    print()
    if domain_suggestions:
        print(f"  📋 领域「{domain}」的常见指标维度参考:")
        for dim, examples in domain_suggestions.items():
            print(f"     [{dim}] {examples}")
    print()
    print("  ⚠️  没有讨论指标的文献会被自动跳过。")
    cfg.indicators = []

    # API 类型
    print("\n🔌 API 类型:")
    print("   1) Claude (推荐，提取质量最好)")
    print("   2) DeepSeek (性价比高)")
    print("   3) OpenAI")
    print("   4) 阿里千问 Qwen")
    choice = input("  请选择 (1/2/3/4，默认 1): ").strip()
    api_type_map = {"2": "deepseek", "3": "openai", "4": "qwen"}
    cfg.api_type = api_type_map.get(choice, "claude")

    # API Key
    env_var = f"{cfg.api_type.upper()}_API_KEY"
    env_val = os.environ.get(env_var, "")
    key = input(f"🔑 API Key (回车则从环境变量 {env_var} 读取): ").strip()
    cfg.api_key = key or env_val

    # 模型
    print(f"\n🤖 可用模型推荐 ({cfg.api_type}):")
    for m in MODEL_SUGGESTIONS.get(cfg.api_type, []):
        print(f"   {m}")
    default_model = MODEL_DEFAULTS.get(cfg.api_type, "")
    model = input(f"  模型名 (回车默认 {default_model}): ").strip()
    cfg.model = model or default_model

    # 测试
    test = input("\n🧪 是否先做样本文献测试? (Y/n，默认 Y): ").strip().lower()
    cfg.sample_test = test != "n"

    if cfg.sample_test:
        n = input(f"   测试样本数 (默认 3): ").strip()
        cfg.sample_size = int(n) if n.isdigit() else 3

    # 线程数（max_workers：最大并发工作线程数）
    print("\n⚡ 并行提取设置（多线程提取）：")
    print("   多线程可大幅提升批量提取速度，适合文献数量较多时使用。")
    workers = input(f"   并发线程数 / 最大并发数 (1-5, 默认 1): ").strip()
    cfg.max_workers = int(workers) if workers.isdigit() and 1 <= int(workers) <= 5 else 1
    if cfg.max_workers > 1:
        print(f"   ✓ 多线程并行: {cfg.max_workers} 个线程同时处理不同文献")

    print("\n" + "="*60)
    print("✅ 配置完成!")
    print(f"  文献目录: {cfg.doc_dir}")
    print(f"  输出路径: {cfg.output_path}")
    print(f"  领域: {cfg.domain or '(未指定)'}")
    refs = cfg.references if cfg.references else []
    print(f"  参考样例: {len(refs)} 个文件" if refs else "  参考样例: 无")
    print(f"  提取方式: AI 自动识别指标 + 引用信息")
    print(f"  API: {cfg.api_type} | 模型: {cfg.model}")
    print(f"  并发线程数（最大同时处理文献数）: {cfg.max_workers}")
    print("="*60)

    return cfg


# ============================================================
# 入口
# ============================================================

def main():
    global all_results, all_citation_records, all_failed_papers
    all_results = []
    all_citation_records = []
    all_failed_papers = []

    parser = argparse.ArgumentParser(description="文献指标提取器")
    parser.add_argument("--config", "-c", help="配置文件路径 (JSON)")
    parser.add_argument("--doc-dir", help="文献目录")
    parser.add_argument("--output", "-o", help="输出 Excel 路径")
    parser.add_argument("--api-type", default="deepseek",
                        choices=["claude", "openai", "deepseek", "qwen"])
    parser.add_argument("--api-key", help="API Key")
    parser.add_argument("--model", default="deepseek-chat", help="模型名")
    parser.add_argument("--no-sample", action="store_true", help="跳过样本文献测试")
    parser.add_argument("--sample-size", type=int, default=3, help="测试样本数")
    parser.add_argument("--domain", default="", help="文献领域")
    parser.add_argument("--references", nargs="+", help="参考文件路径")
    parser.add_argument("--max-workers", type=int, default=1, choices=range(1, 6),
                        help="并行线程数 / 最大并发数 (1-5, 默认 1: 即顺序处理)")
    parser.add_argument("--save-config", help="保存配置到文件")
    args = parser.parse_args()

    # 加载配置
    if args.config and os.path.exists(args.config):
        cfg = Config.load(args.config)
        print(f"已加载配置: {args.config}")
    elif len(sys.argv) <= 1:
        cfg = interactive_config()
    else:
        if not args.doc_dir:
            print("错误: 命令行模式需要 --doc-dir")
            sys.exit(1)
        cfg = Config(
            doc_dir=args.doc_dir,
            output_path=args.output or os.path.join(
                os.path.dirname(args.doc_dir.rstrip("/\\")),
                f"指标提取结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            ),
            indicators=[],
            api_type=args.api_type,
            api_key=args.api_key or "",
            model=args.model or "",
            sample_test=not args.no_sample,
            sample_size=args.sample_size,
            domain=args.domain or "",
            references=args.references or [],
            max_workers=args.max_workers,
        )

    if args.save_config:
        cfg.save(args.save_config)

    # ============================================================
    # Phase 1: 快速列出文献
    # ============================================================
    print(f"\n{'='*60}")
    print("🔍 Phase 1/4: 扫描文献目录")
    print(f"{'='*60}")
    file_list = list_documents(cfg.doc_dir)
    total = len(file_list)

    if total == 0:
        print("没有找到支持的文献文件。程序退出。")
        return

    print(f"  发现 {total} 个支持的文件 (PDF/DOCX/XLSX/TXT)")
    for f in file_list[:10]:
        print(f"    · {os.path.basename(f)}")
    if total > 10:
        print(f"    ... 及其他 {total - 10} 个文件")
    print()

    # ============================================================
    # Phase 2: 样本文献测试
    # ============================================================
    extractor = None
    test_approved = False

    if cfg.sample_test and total >= 2:
        print(f"{'='*60}")
        print("🧪 Phase 2/4: 样本文献测试")
        print(f"{'='*60}")
        print("  (随机抽 2-3 篇测试提取效果，确认后才批量跑)")
        print()

        try:
            extractor = IndicatorExtractor(cfg.api_type, cfg.api_key, cfg.model,
                                            max_text_length=cfg.max_text_length)
        except ValueError as e:
            print(f"错误: {e}")
            return

        test_indicators, test_failed, test_citations = run_sample_test(
            file_list, extractor, cfg.sample_size,
            domain=cfg.domain, references=cfg.references
        )

        # 导出测试结果到 Excel
        test_output = os.path.join(
            os.path.dirname(cfg.output_path),
            f"测试结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        if test_indicators:
            df_test = pd.DataFrame(test_indicators)

            # ---- 完整统计（与批量输出一致） ----
            freq_test = StatsEngine.frequency_by_indicator(df_test)
            dim_stats_test = StatsEngine.dimension_stats(df_test)
            l1_stats_test = StatsEngine.level1_stats(df_test)
            richness_test = StatsEngine.paper_richness_rank(df_test)
            top5_test = StatsEngine.top5_by_dimension(df_test)

            # 测试汇总
            summary_data = []
            if "indicator_name" in df_test.columns:
                for name in df_test["indicator_name"].unique():
                    subset = df_test[df_test["indicator_name"] == name]
                    summary_data.append({
                        "指标": name,
                        "出现次数": len(subset),
                        "示例含义": subset.iloc[0].get("indicator_meaning", "")[:60]
                    })

            writer = ExcelWriter(test_output)
            detail_cols = ["paper_name", "citation_format",
                          "level1", "dimension", "indicator_name", "indicator_meaning",
                          "doi", "year", "authors", "journal"]
            avail = [c for c in detail_cols if c in df_test.columns]
            writer.add_detail_sheet(df_test[avail] if avail else df_test)
            writer.add_stats_sheet(freq_test)
            writer.add_dimension_stats_sheet(dim_stats_test)
            if not l1_stats_test.empty:
                writer._write_sheet("一级分类统计", l1_stats_test, "stats")
            writer.add_paper_richness_sheet(richness_test)
            writer.add_dimension_top5_sheet(top5_test)
            if summary_data:
                writer._write_sheet("测试汇总", pd.DataFrame(summary_data), "completeness")

            # 失败列表
            fail_rows = []
            for f in test_failed:
                name, err = f if isinstance(f, tuple) else (f, "")
                fail_rows.append({"文件名": name, "状态": "读取失败", "原因": err})
            if test_failed:
                # 添加成功但无指标的
                tested_names = {os.path.basename(f) for f in file_list[:cfg.sample_size]}
                for cit in test_citations:
                    if cit.get("paper_name") in tested_names:
                        tested_names.discard(cit.get("paper_name"))
                for leftover in tested_names:
                    fail_rows.append({"文件名": leftover, "状态": "跳过", "原因": "未找到指标"})

            if fail_rows:
                writer.add_failure_sheet(pd.DataFrame(fail_rows))
            writer.save()

            # 打印统计摘要
            n_papers_test = df_test["paper_name"].nunique() if "paper_name" in df_test.columns else 0
            n_inds_test = df_test["indicator_name"].nunique() if "indicator_name" in df_test.columns else 0
            n_dims_test = dim_stats_test["dimension"].nunique() if not dim_stats_test.empty else 0
            print(f"\n{'─'*50}")
            print(f"  📊 测试统计摘要")
            print(f"  含指标文献: {n_papers_test} 篇 | 唯一指标: {n_inds_test} 个 | 维度: {n_dims_test} 个")
            if not l1_stats_test.empty:
                print(f"  一级分类: {l1_stats_test['level1'].nunique()} 个")
            print(f"  {'─'*40}")
            if not dim_stats_test.empty:
                print(f"  维度分布 TOP5:")
                for _, row in dim_stats_test.head(5).iterrows():
                    print(f"    {row['dimension']}: {row['唯一指标数']} 个唯一指标")
            print(f"{'─'*50}")

        # 用户确认
        print(f"\n{'='*60}")
        if os.path.exists(test_output):
            print(f"📁 测试结果已导出: {test_output}")
        print(f"{'='*60}")
        confirm = input("以上测试结果是否满意?\n"
                       "  y = 满意，继续批量提取\n"
                       "  n = 不满意，退出调整\n"
                       "  请输入 (y/n): ").strip().lower()

        if confirm != "y":
            print("用户中止。请调整后重新运行。")
            return

        test_approved = True
        # 保存测试结果到全局（防止批处理重复提取已测试的文献）
        all_results = test_indicators
        all_citation_records = test_citations
        all_failed_papers = test_failed
        print(f"\n✅ 测试通过，进入批量提取阶段...\n")

    # ============================================================
    # Phase 3: 批量提取
    # ============================================================
    print(f"{'='*60}")
    print("📦 Phase 3/4: 批量提取")
    print(f"{'='*60}")

    if not extractor:
        try:
            extractor = IndicatorExtractor(cfg.api_type, cfg.api_key, cfg.model,
                                            max_text_length=cfg.max_text_length)
        except ValueError as e:
            print(f"错误: {e}")
            return

    # 如果已做过测试，跳过已测试的文件
    remaining_files = file_list
    if test_approved and all_citation_records:
        tested = {r["paper_name"] for r in all_citation_records}
        tested.update(name for name, _ in all_failed_papers)
        remaining_files = [f for f in file_list if os.path.basename(f) not in tested]
        if len(remaining_files) < len(file_list):
            print(f"  已跳过 {len(file_list) - len(remaining_files)} 篇已测试文献")
            print(f"  剩余 {len(remaining_files)} 篇待提取\n")

    if remaining_files:
        batch_indicators, batch_failed, batch_citations = batch_extract(
            remaining_files, extractor, cfg.max_text_length,
            domain=cfg.domain, references=cfg.references,
            max_workers=cfg.max_workers
        )
        all_results.extend(batch_indicators)
        all_citation_records.extend(batch_citations)
        all_failed_papers.extend(batch_failed)
    else:
        print("  所有文献已完成提取，无需重复处理。")

    # ============================================================
    # Phase 4: 输出 Excel
    # ============================================================
    if all_results:
        print(f"\n{'='*60}")
        print("📊 Phase 4/4: 生成 Excel 报告")
        print(f"{'='*60}")
        df = pd.DataFrame(all_results)
        build_output(cfg, df, all_failed_papers, all_citation_records, total)
    else:
        print("没有提取到任何结果。")


def _cleanup_pycache():
    """清理运行产生的 __pycache__ 缓存目录。"""
    import shutil
    pycache = os.path.join(os.path.dirname(os.path.abspath(__file__)), "__pycache__")
    if os.path.isdir(pycache):
        try:
            shutil.rmtree(pycache)
        except Exception:
            pass


if __name__ == "__main__":
    try:
        main()
    finally:
        _cleanup_pycache()
