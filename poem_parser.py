# -*- coding: utf-8 -*-
"""工作簿 -> 诗词库 / 标签库（表头行驱动的解析器）。

解析规则：
1. 以“表头行”切分段落：一行同时含“序号”与“诗词篇目”或“诗句”即视为表头行，
   表头行之间的行属于同一段落；每个段落独立重新识别列结构，不沿用上一段落。
2. 正文列只取“原文”“节选原文”“诗句”三列（按此优先级），其余列一律不进入正文。
3. “语气 / 场景氛围 / 情感色彩 / 画面色调 / 参考标签 / 核心意象 / 备注 / 适用拍摄”
   属于描述列，既不取正文，也不当作正文兜底。
4. 过滤“苍凉 / 清新 / 明媚 / 陈述 / 惊喜 / 备注”等非诗句短词：既内置停用词表，
   也把本段落描述列出现过的全部取值动态加入屏蔽集，避免列错位时把标签当诗句。
"""

import json
import math
import os
import re
from collections import defaultdict
from datetime import datetime

import openpyxl

# ---------- 解析常量 ----------

# 正文候选列，按优先级排列
CONTENT_HEADERS = ("原文", "节选原文", "诗句")

# 描述性列：不参与正文，也不作为标签
NON_BODY_KEYWORDS = (
    "语气", "场景氛围", "情感色彩", "画面色调", "参考标签",
    "核心意象", "备注", "适用拍摄",
)

# 第一类表头（诗词篇目）的标签维度
DIM_HEADERS = ("自然元素", "季节时间", "空间场景", "情绪氛围", "意象关键词")

# 诗句表头（第二类）的标签列
TAG_HEADER_SECOND_SCHEMA = "参考标签"

SCHEMA_TITLE = "诗词篇目"
SCHEMA_VERSE = "诗句"

# 内置停用词：语气 / 氛围 / 色调 / 备注类短词
STOP_TEXT = {
    "陈述", "疑问", "感叹", "追忆", "祈使", "反问", "假设", "惊问",
    "备注", "解析", "说明", "暂无", "无", "略",
    "苍凉", "清新", "明媚", "宁静", "雅致", "幽静", "萧瑟", "朦胧", "空灵",
    "温馨", "孤寂", "凄清", "壮阔", "恬淡", "闲适", "活泼", "悠闲",
    "田园牧歌", "冷色调", "暖色调", "中性色调",
    "nan", "none", "null", "-", "—", "",
}

_SEPARATORS = re.compile(r"[,，、;；/\s]+")
_SENTENCE_SPLIT = re.compile(r"[，。！？；、：,.!?;:…—\s/]+")
_PUNCT = re.compile(r"[，。！？；、：,.!?;:…—]")
_HAN = re.compile(r"[\u4e00-\u9fff]")


def normalize_text(value):
    """单元格取值标准化：去首尾空白与书名号，保留内部原文。"""
    if value is None:
        return ""
    text = str(value).replace("\u3000", " ").strip()
    if text.startswith("《") and text.endswith("》"):
        text = text[1:-1].strip()
    return text


def clean_poem_content(text):
    return str(text or "").strip().strip("《》").strip()


def clean_tag_list(value):
    if value is None:
        return []
    text = str(value).strip()
    if not text or text.lower() in ("nan", "none"):
        return []
    text = re.sub(r"[★☆]", "", text)
    return [p.strip() for p in _SEPARATORS.split(text) if p.strip()]


def is_header_row(cells):
    if "序号" not in cells:
        return False
    return SCHEMA_TITLE in cells or SCHEMA_VERSE in cells


def detect_schema(cells):
    if SCHEMA_VERSE in cells and SCHEMA_TITLE not in cells:
        return SCHEMA_VERSE
    return SCHEMA_TITLE


def pick_content_column(cells):
    for header in CONTENT_HEADERS:
        if header in cells:
            return cells.index(header), header
    return None, None


def describe_segments(worksheet):
    """按表头行切分段落，返回段落结构（行号区间、正文列、被忽略的列）。"""
    rows = [
        [normalize_text(v) for v in row]
        for row in worksheet.iter_rows(values_only=True)
    ]

    header_positions = [
        (idx + 1, cells)
        for idx, cells in enumerate(rows)
        if any(cells) and is_header_row(cells)
    ]

    segments = []
    for order, (row_no, cells) in enumerate(header_positions):
        end_row = header_positions[order + 1][0] - 1 if order + 1 < len(header_positions) else len(rows)
        content_index, content_header = pick_content_column(cells)
        ignored = [
            {"column": header, "index": idx}
            for idx, header in enumerate(cells)
            if header and any(kw in header for kw in NON_BODY_KEYWORDS)
        ]
        segments.append({
            "order": order + 1,
            "sheet": worksheet.title,
            "schema": detect_schema(cells),
            "header_row": row_no,
            "data_start_row": row_no + 1,
            "data_end_row": end_row,
            "headers": [h for h in cells if h],
            "content_column": content_header,
            "content_index": content_index,
            "ignored_columns": ignored,
        })
    return rows, segments


def build_blocklist(rows, segment):
    """把本段落描述列里出现过的所有取值加入屏蔽集。"""
    blocked = set()
    start = segment["data_start_row"] - 1
    end = min(segment["data_end_row"], len(rows))
    indexes = [col["index"] for col in segment["ignored_columns"]]
    for row in rows[start:end]:
        for idx in indexes:
            if idx >= len(row):
                continue
            blocked.update(clean_tag_list(row[idx]))
    return blocked


def is_verse_text(text, blocklist):
    """判定单元格文本是否为诗句正文，而不是语气/氛围/标签一类的短词。"""
    content = clean_poem_content(text)
    if not content:
        return False

    compact = re.sub(r"\s+", "", content)
    if compact.lower() in STOP_TEXT or compact in blocklist:
        return False

    parts = [p for p in _SENTENCE_SPLIT.split(compact) if p]
    if parts and all(p in STOP_TEXT or p in blocklist for p in parts):
        return False

    # 形如“树，山，落晖，犊”的多段短词，是标签串而非诗句
    if len(parts) >= 4 and all(len(_HAN.findall(p)) <= 3 for p in parts):
        return False

    han = len(_HAN.findall(compact))
    if han < 4:
        return False

    # 标签串通常没有句读，纯文字说明也按停用词处理；诗句至少带标点或足够长
    if not _PUNCT.search(compact) and han < 10:
        return False
    return True


def parse_poems(worksheet):
    """解析单个工作表，返回 (诗词列表, 段落结构报告, 过滤明细)。"""
    rows, segments = describe_segments(worksheet)
    poems = []
    filtered = []

    for segment in segments:
        schema = segment["schema"]
        content_index = segment["content_index"]
        if content_index is None:
            segment.update({"rows_total": 0, "rows_blank": 0, "rows_kept": 0, "rows_filtered": 0})
            continue

        blocklist = build_blocklist(rows, segment)
        start = segment["data_start_row"] - 1
        end = min(segment["data_end_row"], len(rows))
        blank = kept = 0

        # 按表头名取列值，未声明的列返回空
        header_index = {
            h: i for i, h in enumerate(rows[segment["header_row"] - 1]) if h
        }

        for row_no, row in enumerate(rows[start:end], start=start + 1):
            if not any(row):
                blank += 1
                continue

            raw_content = row[content_index] if content_index < len(row) else ""
            if not clean_poem_content(raw_content):
                blank += 1
                continue

            if not is_verse_text(raw_content, blocklist):
                filtered.append({
                    "row": row_no,
                    "segment": segment["order"],
                    "content_column": segment["content_column"],
                    "value": clean_poem_content(raw_content),
                })
                continue

            def value_of(header, row=row):
                idx = header_index.get(header)
                if idx is None or idx >= len(row):
                    return ""
                return row[idx]

            content = clean_poem_content(raw_content)
            tags_by_dim = {}
            all_tags = []

            if schema == SCHEMA_VERSE:
                title = value_of("出处") or content[:10]
                author = value_of("作者") or "佚名"
                era = "名句"
                tag_values = clean_tag_list(value_of(TAG_HEADER_SECOND_SCHEMA))
                if tag_values:
                    tags_by_dim[TAG_HEADER_SECOND_SCHEMA] = list(dict.fromkeys(tag_values))
                    all_tags.extend(tag_values)
            else:
                title = value_of(SCHEMA_TITLE)
                author = value_of("作者") or "佚名"
                era = value_of("朝代") or "未知"
                for dim in DIM_HEADERS:
                    values = clean_tag_list(value_of(dim))
                    if values:
                        tags_by_dim[dim] = values
                        all_tags.extend(values)

            all_tags = list(dict.fromkeys(all_tags))
            poems.append({
                "title": title,
                "era": era,
                "author": author,
                "content": content,
                "tags_by_dim": tags_by_dim,
                "all_tags": all_tags,
                "source_row": row_no,
                "content_column": segment["content_column"],
            })
            kept += 1

        segment.update({
            "rows_total": end - start,
            "rows_blank": blank,
            "rows_kept": kept,
            "rows_filtered": len([f for f in filtered if f["segment"] == segment["order"]]),
        })

    for idx, poem in enumerate(poems, start=1):
        poem["id"] = idx

    ordered = []
    for poem in poems:
        ordered.append({
            "id": poem["id"],
            "title": poem["title"],
            "era": poem["era"],
            "author": poem["author"],
            "content": poem["content"],
            "tags_by_dim": poem["tags_by_dim"],
            "all_tags": poem["all_tags"],
            "source_row": poem["source_row"],
            "content_column": poem["content_column"],
        })
    return ordered, segments, filtered


def _compute_tag_stats(poem_list, dimension_tags):
    dim_counts = {dim: len(tags) for dim, tags in dimension_tags.items()}
    total_dim_area = sum(dim_counts.values()) or 1
    dimension_area_ratio = {
        dim: round(dim_counts[dim] / total_dim_area, 4) for dim in dimension_tags
    }

    unique_tags_all = sorted({t for tags in dimension_tags.values() for t in tags})
    n_unique = len(unique_tags_all)
    comb_1 = math.comb(n_unique, 1) if n_unique >= 1 else 0
    comb_2 = math.comb(n_unique, 2) if n_unique >= 2 else 0
    comb_3 = math.comb(n_unique, 3) if n_unique >= 3 else 0
    dim_sizes = [len(s) for s in dimension_tags.values() if s]

    tag_freq = defaultdict(int)
    for poem in poem_list:
        for tag in poem["all_tags"]:
            tag_freq[tag] += 1

    return {
        "dimension_tags": {k: sorted(v) for k, v in dimension_tags.items()},
        "dimension_counts": dim_counts,
        "dimension_area_ratio": dimension_area_ratio,
        "unique_tags_all": unique_tags_all,
        "n_unique": n_unique,
        "comb_1": comb_1,
        "comb_2": comb_2,
        "comb_3": comb_3,
        "total_combo_ways": comb_1 + comb_2 + comb_3,
        "cartesian_ways": math.prod(dim_sizes) if dim_sizes else 0,
        "tag_freq": dict(tag_freq),
    }


def find_workbook(base_dir):
    for name in ("工作簿.xlsx", "工作簿.xlsm"):
        path = os.path.join(base_dir, name)
        if os.path.exists(path):
            return path
    return None


def build_libraries(base_dir):
    excel_path = find_workbook(base_dir)
    segments, filtered = [], []
    poem_list = []

    if excel_path:
        workbook = openpyxl.load_workbook(excel_path, data_only=True)
        try:
            for worksheet in workbook.worksheets:
                if worksheet.sheet_state != "visible":
                    continue
                poems, segs, filt = parse_poems(worksheet)
                poem_list.extend(poems)
                segments.extend(segs)
                filtered.extend(filt)
        finally:
            workbook.close()

    dimension_tags = defaultdict(set)
    for poem in poem_list:
        for dim, tags in poem["tags_by_dim"].items():
            dimension_tags[dim].update(tags)

    stats = _compute_tag_stats(poem_list, dimension_tags)
    built_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    tag_lib = {
        "source_file": os.path.basename(excel_path) if excel_path else "fallback",
        "built_at": built_at,
        **stats,
    }
    poem_lib = {
        "source_file": os.path.basename(excel_path) if excel_path else "fallback",
        "total_poems": len(poem_list),
        "content_rule": "正文仅取自“原文/节选原文/诗句”列，描述列与标签列一律不取正文",
        "segments": segments,
        "filtered_total": len(filtered),
        "filtered_samples": filtered[:30],
        "poems": poem_list,
        "built_at": built_at,
    }
    return poem_lib, tag_lib


def build_and_persist_dual_libraries(base_dir=None):
    base_dir = base_dir or os.path.dirname(os.path.abspath(__file__))
    poem_lib, tag_lib = build_libraries(base_dir)
    try:
        with open(os.path.join(base_dir, "poem_library.json"), "w", encoding="utf-8") as f:
            json.dump(poem_lib, f, ensure_ascii=False, indent=2)
        with open(os.path.join(base_dir, "tag_library.json"), "w", encoding="utf-8") as f:
            json.dump(tag_lib, f, ensure_ascii=False, indent=2)
    except OSError:
        pass
    return poem_lib, tag_lib


if __name__ == "__main__":
    lib, tag = build_and_persist_dual_libraries()
    print("诗词数量:", lib["total_poems"])
    print("过滤行数:", lib["filtered_total"])
    for seg in lib["segments"]:
        print(
            "段落{order} 表头行{header_row} 行{data_start_row}-{data_end_row} "
            "表头={schema} 正文列={content_column} 收录{rows_kept} 过滤{rows_filtered} 空白{rows_blank}".format(**seg)
        )
    print("标签维度:", {k: len(v) for k, v in tag["dimension_tags"].items()})
    print("标签总数:", tag["n_unique"])
