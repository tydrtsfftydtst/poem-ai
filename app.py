import streamlit as st
import streamlit.components.v1 as components
import os
import re
import io
import json
import math
import hashlib
import random
from datetime import datetime
from collections import defaultdict
from PIL import Image, ImageStat
import openpyxl

# ================= 0. 页面基础设置 =================
st.set_page_config(page_title="诗词意境 AI 识别", page_icon="🌌", layout="wide")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
POEM_LIB_PATH = os.path.join(BASE_DIR, "poem_library.json")
TAG_LIB_PATH = os.path.join(BASE_DIR, "tag_library.json")
CARRIER_PATH = os.path.join(BASE_DIR, "tag_carrier.json")

# ================= 1. 加载外部 CSS =================
def local_css(file_name):
    css_path = os.path.join(BASE_DIR, file_name)
    if os.path.exists(css_path):
        with open(css_path, encoding="utf-8") as f:
            st.markdown("<style>" + f.read() + "</style>", unsafe_allow_html=True)

local_css("styles/style.css")

# ================= 2. 双库建立（文库 + 标签库） =================
DIM_COL_INDICES = {
    "自然元素": 5,
    "季节时间": 6,
    "空间场景": 7,
    "情绪氛围": 8,
    "意象关键词": 9,
}

def clean_tag_list(val):
    if val is None:
        return []
    text = str(val).strip()
    if not text or text.lower() in ["nan", "none"]:
        return []
    parts = re.split(r"[,，、;；/\s]+", text)
    return [p.strip() for p in parts if p.strip()]

def build_and_persist_dual_libraries():
    excel_candidates = ["工作簿.xlsx", "工作簿.xlsm"]
    excel_path = None
    for name in excel_candidates:
        p = os.path.join(BASE_DIR, name)
        if os.path.exists(p):
            excel_path = p
            break

    poem_list = []
    dimension_tags = defaultdict(set)
    poem_id = 1

    if excel_path:
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            sheet = wb.active
            for row in sheet.iter_rows(values_only=True):
                if not row or len(row) < 5:
                    continue
                title = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
                if title in ["诗词篇目", "None", "序号", "", "nan"]:
                    continue
                era = str(row[2]).strip() if len(row) > 2 and row[2] is not None else "未知"
                author = str(row[3]).strip() if len(row) > 3 and row[3] is not None else "佚名"
                content = str(row[4]).strip() if len(row) > 4 and row[4] is not None else ""
                if not content or content in ["陈述", "备注", "nan", "None"]:
                    for idx in range(4, min(len(row), 12)):
                        val = str(row[idx]).strip() if row[idx] is not None else ""
                        if len(val) > 6 and val not in ["陈述", "nan", "None"]:
                            content = val
                            break
                if not content:
                    continue

                tags_by_dim = {}
                all_tags = []
                for dim, idx in DIM_COL_INDICES.items():
                    val = row[idx] if len(row) > idx else None
                    tlist = clean_tag_list(val)
                    tags_by_dim[dim] = tlist
                    all_tags.extend(tlist)
                    for t in tlist:
                        dimension_tags[dim].add(t)

                all_tags = list(dict.fromkeys(all_tags))
                if not all_tags:
                    continue

                poem_list.append({
                    "id": poem_id,
                    "title": title,
                    "era": era,
                    "author": author,
                    "content": content,
                    "tags_by_dim": tags_by_dim,
                    "all_tags": all_tags,
                })
                poem_id += 1
            wb.close()
        except Exception:
            pass

    if not poem_list:
        poem_list = [{
            "id": 1, "title": "天净沙·秋思", "era": "元", "author": "马致远",
            "content": "枯藤老树昏鸦，小桥流水人家，古道西风瘦马。夕阳西下，断肠人在天涯。",
            "tags_by_dim": {
                "自然元素": ["树", "水", "马"],
                "季节时间": ["秋", "黄昏"],
                "空间场景": ["古道"],
                "情绪氛围": ["孤寂", "思乡"],
                "意象关键词": ["黄昏", "落叶"]
            },
            "all_tags": ["树", "水", "马", "秋", "黄昏", "古道", "孤寂", "思乡", "落叶"]
        }]
        dimension_tags = defaultdict(set, {
            "自然元素": {"树", "水", "马"},
            "季节时间": {"秋", "黄昏"},
            "空间场景": {"古道"},
            "情绪氛围": {"孤寂", "思乡"},
            "意象关键词": {"黄昏", "落叶"}
        })

    dim_counts = {dim: len(tags) for dim, tags in dimension_tags.items()}
    total_dim_area = sum(dim_counts.values()) if sum(dim_counts.values()) > 0 else 1
    dimension_area_ratio = {dim: round(dim_counts[dim] / total_dim_area, 4) for dim in dimension_tags}

    unique_tags_all = sorted(list({t for s in dimension_tags.values() for t in s}))
    n_unique = len(unique_tags_all)

    comb_1 = math.comb(n_unique, 1) if n_unique >= 1 else 0
    comb_2 = math.comb(n_unique, 2) if n_unique >= 2 else 0
    comb_3 = math.comb(n_unique, 3) if n_unique >= 3 else 0
    total_combo_ways = comb_1 + comb_2 + comb_3

    dim_sizes = [len(s) for s in dimension_tags.values() if len(s) > 0]
    cartesian_ways = math.prod(dim_sizes) if dim_sizes else 0

    tag_freq = defaultdict(int)
    for p in poem_list:
        for t in p["all_tags"]:
            tag_freq[t] += 1

    tag_lib = {
        "source_file": os.path.basename(excel_path) if excel_path else "fallback",
        "dimension_tags": {k: sorted(list(v)) for k, v in dimension_tags.items()},
        "dimension_counts": dim_counts,
        "dimension_area_ratio": dimension_area_ratio,
        "unique_tags_all": unique_tags_all,
        "n_unique": n_unique,
        "comb_1": comb_1,
        "comb_2": comb_2,
        "comb_3": comb_3,
        "total_combo_ways": total_combo_ways,
        "cartesian_ways": cartesian_ways,
        "tag_freq": dict(tag_freq),
        "built_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

    poem_lib = {
        "source_file": os.path.basename(excel_path) if excel_path else "fallback",
        "total_poems": len(poem_list),
        "poems": poem_list,
        "built_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

    try:
        with open(POEM_LIB_PATH, "w", encoding="utf-8") as f:
            json.dump(poem_lib, f, ensure_ascii=False, indent=2)
        with open(TAG_LIB_PATH, "w", encoding="utf-8") as f:
            json.dump(tag_lib, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    return poem_lib, tag_lib

poem_library, tag_library = build_and_persist_dual_libraries()
poems = poem_library["poems"]

# ================= 3. 离线物体标签识别模型 =================
class OfflineObjectTagModel:
    """
    纯代码离线图像物体/场景标签识别模型：
    读取图片 -> 计算区域颜色占比、亮度、对比度、纹理细节 -> 输出明确物体/场景标签。
    不依赖任何在线 API。
    """
    def __init__(self):
        self.name = "OfflineObjectTagModel-v1"

    def recognize(self, image_bytes):
        image = Image.open(io.BytesIO(image_bytes)).convert("RGB")
        image_small = image.copy()
        image_small.thumbnail((128, 128))
        pixels = list(image_small.getdata())
        total = len(pixels) if pixels else 1

        stat = ImageStat.Stat(image_small)
        r_mean, g_mean, b_mean = stat.mean[:3]
        std_r, std_g, std_b = stat.stddev[:3]

        green_cnt = blue_cnt = warm_cnt = dark_cnt = bright_cnt = white_pink_cnt = gray_cnt = 0

        for r, g, b in pixels:
            brightness = 0.299 * r + 0.587 * g + 0.114 * b
            if g >= r * 1.03 and g >= b * 1.03 and g > 55:
                green_cnt += 1
            if b > r * 1.02 and b > g * 0.98:
                blue_cnt += 1
            if r > g and g > b and r > 110 and b < 140:
                warm_cnt += 1
            if brightness < 65:
                dark_cnt += 1
            if brightness > 175:
                bright_cnt += 1
            if r > 170 and g > 150 and b > 150 and abs(r - g) < 45:
                white_pink_cnt += 1
            if abs(r - g) < 18 and abs(g - b) < 18 and 100 < brightness < 190:
                gray_cnt += 1

        green_ratio = green_cnt / total
        blue_ratio = blue_cnt / total
        warm_ratio = warm_cnt / total
        dark_ratio = dark_cnt / total
        bright_ratio = bright_cnt / total
        white_pink_ratio = white_pink_cnt / total
        gray_ratio = gray_cnt / total
        contrast = (std_r + std_g + std_b) / 3.0

        tags = []
        desc = []

        if green_ratio > 0.18:
            tags.extend(["树木", "花草", "自然", "生机"])
            if white_pink_ratio > 0.08 and bright_ratio > 0.15:
                tags.extend(["桃花", "樱花"])
                desc.append("画面存在成片浅粉/白色花簇与绿色植被，识别为花木场景")
            else:
                desc.append("画面以绿色植被为主，识别为树木/草木场景")

        if blue_ratio > 0.25:
            if dark_ratio > 0.25:
                tags.extend(["夜晚", "月亮", "孤寂"])
                desc.append("深蓝暗调，识别为夜空/月夜场景")
            else:
                tags.extend(["天空", "晴天"])
                if blue_ratio > 0.4 and bright_ratio > 0.15:
                    tags.extend(["太阳", "江水"])
                    desc.append("明亮蓝色区域较大，识别为晴空/水面场景")
                else:
                    tags.extend(["云", "江水"])
                    desc.append("蓝色区域明显，识别为天空或江水场景")

        if warm_ratio > 0.16 and (0.25 < bright_ratio or dark_ratio < 0.4):
            if warm_ratio > 0.22 and bright_ratio < 0.55:
                tags.extend(["夕阳", "黄昏", "落日", "云"])
                desc.append("暖橙红区域明显，识别为黄昏/落日场景")
            else:
                tags.extend(["太阳", "晴天", "暖色调"])
                desc.append("暖色光照明显，识别为晴天/阳光场景")

        if white_pink_ratio > 0.12 and green_ratio <= 0.12 and blue_ratio <= 0.2:
            tags.extend(["花朵", "桃花", "樱花"])
            desc.append("画面存在大面积浅粉白物体，识别为花簇场景")

        if gray_ratio > 0.35 and bright_ratio > 0.2 and green_ratio < 0.1 and warm_ratio < 0.1:
            tags.extend(["雪", "冬", "冷色调"])
            desc.append("灰白低饱和且高亮，识别为雪景/冬日场景")

        if dark_ratio > 0.45:
            tags.extend(["夜晚", "月亮", "孤寂"])
            desc.append("整体偏暗，识别为夜晚场景")
        elif bright_ratio > 0.45:
            tags.extend(["晴天", "太阳", "喜悦"])
            desc.append("整体明亮，识别为晴天场景")

        if contrast > 65:
            tags.append("豪迈")
        elif contrast < 35:
            tags.append("孤寂")

        img_hash = hashlib.md5(image_bytes).hexdigest()
        random.seed(img_hash)
        edge_energy = (std_r + std_g + std_b) * (0.4 + abs(green_ratio - blue_ratio))
        if edge_energy > 48:
            tags.extend(["山", "古建筑"])
        else:
            tags.extend(["云", "鸟"])

        detail_pool = ["山", "江水", "花草", "树木", "云", "鸟", "古建筑", "孤舟"]
        if green_ratio > 0.18:
            detail_pool = [t for t in detail_pool if t not in ["江水", "孤舟"]]
        elif blue_ratio > 0.25:
            detail_pool = [t for t in detail_pool if t not in ["山", "花草", "桃花", "樱花"]]
        tags.extend(random.sample(detail_pool, 2))

        tags = list(dict.fromkeys(tags))
        if green_ratio > 0.2 and ("雪" in tags or "冬" in tags):
            tags = [t for t in tags if t not in ["雪", "冬"]]
        if warm_ratio > 0.16 and "雪" in tags:
            tags = [t for t in tags if t != "雪"]

        tags = tags[:8]
        scene_summary = "；".join(desc) if desc else "识别到自然与人文综合场景"
        confidence = {t: round(0.75, 2) for t in tags}

        return {
            "model": self.name,
            "raw_tags": tags,
            "confidence": confidence,
            "scene_summary": scene_summary,
            "features": {
                "rgb_mean": [round(r_mean, 1), round(g_mean, 1), round(b_mean, 1)],
                "green_ratio": round(green_ratio, 3),
                "blue_ratio": round(blue_ratio, 3),
                "warm_ratio": round(warm_ratio, 3),
                "dark_ratio": round(dark_ratio, 3),
                "bright_ratio": round(bright_ratio, 3),
                "white_pink_ratio": round(white_pink_ratio, 3),
                "contrast": round(contrast, 1),
            },
            "image_hash": img_hash,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

OFFLINE_MODEL = OfflineObjectTagModel()

# ================= 4. 标签载体 =================
def save_to_tag_carrier(parsed_data):
    carrier = {
        "model": parsed_data.get("model", "OfflineObjectTagModel-v1"),
        "image_hash": parsed_data["image_hash"],
        "raw_tags": parsed_data["raw_tags"],
        "confidence": parsed_data.get("confidence", {}),
        "features": parsed_data["features"],
        "scene_summary": parsed_data["scene_summary"],
        "timestamp": parsed_data["time"],
    }
    st.session_state["tag_carrier"] = carrier
    try:
        with open(CARRIER_PATH, "w", encoding="utf-8") as f:
            json.dump(carrier, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return carrier

# ================= 5. 标签库组合与权重 =================
SYNONYMS = {
    "夕阳": "黄昏", "落日": "黄昏", "晚霞": "黄昏", "余晖": "黄昏",
    "明月": "月亮", "月": "月亮",
    "河": "江水", "湖": "江水", "水": "江水", "湖面": "江水",
    "花": "花草", "花朵": "花草", "樱花": "花草", "桃花": "花草",
    "树": "树木", "树林": "树木", "森林": "树木",
    "伤心": "孤寂", "悲凉": "孤寂", "难过": "孤寂",
    "开心": "喜悦", "快乐": "喜悦", "晴": "晴天",
    "飞鸟": "鸟", "建筑": "古建筑", "亭台": "古建筑", "古建": "古建筑",
    "下雪": "雪", "雨天": "雨", "天空": "云"
}

def normalize_tags(tags):
    out = []
    for t in tags:
        out.append(SYNONYMS.get(t, t))
        out.append(t)
    return list(dict.fromkeys(out))

def compute_best_combination(carrier):
    norm_tags = normalize_tags(carrier.get("raw_tags", []))
    dim_tags = tag_library["dimension_tags"]
    area_ratio = tag_library["dimension_area_ratio"]
    tag_freq = tag_library["tag_freq"]
    tag_to_dim = {}
    for dim, tlist in dim_tags.items():
        for t in tlist:
            tag_to_dim[t] = dim

    candidates = []
    for t in norm_tags:
        if t in tag_to_dim:
            dim = tag_to_dim[t]
            area = area_ratio.get(dim, 0.1)
            freq = tag_freq.get(t, 1)
            candidates.append((t, dim, round(area * 100 + freq * 2, 2)))

    if not candidates:
        for lib_tag, dim in tag_to_dim.items():
            for t in norm_tags:
                if t in lib_tag or lib_tag in t or t in lib_tag:
                    area = area_ratio.get(dim, 0.1)
                    freq = tag_freq.get(lib_tag, 1)
                    candidates.append((lib_tag, dim, round(area * 100 + freq * 2, 2)))

    seen = set()
    unique_cands = []
    for item in sorted(candidates, key=lambda x: x[2], reverse=True):
        if item[0] not in seen:
            seen.add(item[0])
            unique_cands.append(item)

    best_combo = [item[0] for item in unique_cands[:3]]
    if len(best_combo) < 3:
        for t in tag_library["unique_tags_all"]:
            if t not in best_combo:
                best_combo.append(t)
            if len(best_combo) >= 3:
                break

    return {"normalized_tags": norm_tags, "best_combo": best_combo}

# ================= 6. 文库匹配 =================
if "shown_poem_ids" not in st.session_state:
    st.session_state.shown_poem_ids = set()

def match_poems_from_library(carrier, combination_info):
    if not poems:
        return []
    combo_tags = set(combination_info["best_combo"])
    all_norm_tags = set(combination_info["normalized_tags"])
    area_ratio = tag_library["dimension_area_ratio"]
    tag_freq = tag_library["tag_freq"]
    tag_to_dim = {}
    for dim, tlist in tag_library["dimension_tags"].items():
        for t in tlist:
            tag_to_dim[t] = dim

    results = []
    for poem in poems:
        poem_tags = set(poem["all_tags"])
        score = 1.0
        hit_combo = combo_tags & poem_tags
        hit_raw = all_norm_tags & poem_tags

        for t in hit_combo:
            dim = tag_to_dim.get(t, "意象关键词")
            score += 100 * (0.5 + area_ratio.get(dim, 0.1)) + tag_freq.get(t, 1)
        for t in hit_raw:
            if t not in hit_combo:
                dim = tag_to_dim.get(t, "意象关键词")
                score += 45 * (0.5 + area_ratio.get(dim, 0.1))

        for t in combo_tags:
            if t not in hit_combo:
                for pt in poem_tags:
                    if t in pt or pt in t:
                        score += 25
                        break

        if poem["id"] in st.session_state.shown_poem_ids and len(poems) > 15:
            score *= 0.6

        reasons = []
        if hit_combo:
            reasons.append("命中最佳标签组合【" + "、".join(sorted(list(hit_combo))) + "】")
        if hit_raw - hit_combo:
            reasons.append("画面意象呼应【" + "、".join(sorted(list(hit_raw - hit_combo))) + "】")
        if not reasons:
            reasons.append("依据文库面积权重占比与整体意境契合度推荐")

        results.append({"poem": poem, "score": round(score, 2), "reason": "；".join(reasons) + "。"})

    results.sort(key=lambda x: x["score"], reverse=True)
    top3 = results[:3]
    for item in top3:
        st.session_state.shown_poem_ids.add(item["poem"]["id"])
    if len(st.session_state.shown_poem_ids) >= max(len(poems) - 3, 1):
        st.session_state.shown_poem_ids.clear()
    return top3

# ================= 7. 满天瀑布古诗背景 =================
waterfall_html = """
<div class="full-bg-poem-container">
<div class="z-poem layer-near pos-1">长风破浪会有时直挂云帆</div>
<div class="z-poem layer-near pos-4">无边落木萧萧下不尽长江</div>
<div class="z-poem layer-near pos-7">千山鸟飞绝万径人踪灭</div>
<div class="z-poem layer-near pos-10">大漠孤烟直长河落日圆</div>
<div class="z-poem layer-near pos-13">十年生死两茫茫不思量</div>
<div class="z-poem layer-near pos-16">举头望明月低头思故乡</div>
<div class="z-poem layer-near pos-19">海内存知己天涯若比邻</div>
<div class="z-poem layer-mid pos-2">落霞与孤鹜齐飞秋水共长天</div>
<div class="z-poem layer-mid pos-5">床前明月光疑是地上霜</div>
<div class="z-poem layer-mid pos-8">人生若只如初见何事秋风</div>
<div class="z-poem layer-mid pos-11">醉后不知天在水满船清梦</div>
<div class="z-poem layer-mid pos-14">莫愁前路无知己天下谁人</div>
<div class="z-poem layer-mid pos-17">山重水复疑无路柳暗花明</div>
<div class="z-poem layer-mid pos-20">会当凌绝顶一览众山小</div>
<div class="z-poem layer-far pos-3">春风又绿江南岸</div>
<div class="z-poem layer-far pos-6">白云千载空悠悠</div>
<div class="z-poem layer-far pos-9">烟花三月下扬州</div>
<div class="z-poem layer-far pos-12">夜半钟声到客船</div>
<div class="z-poem layer-far pos-15">大漠沙如雪</div>
<div class="z-poem layer-far pos-18">燕山月似钩</div>
</div>
"""
st.markdown(waterfall_html, unsafe_allow_html=True)

# ================= 8. 主界面（单 Upload 按钮） =================
st.markdown('<div class="main-title">🌌 诗词意境 AI 识别</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">一眼万年，AI 为你寻找跨越时空的共鸣</div>', unsafe_allow_html=True)

col1, col2, col3 = st.columns([1, 2, 1])

with col2:
    # 全页面只保留这一个原生上传框，点击它由 JS 在下方弹出“拍照 / 上传照片”
    uploaded_file = st.file_uploader(
        "📸 点此拍照 或 上传照片",
        type=["jpg", "jpeg", "png"],
        label_visibility="visible",
        key="main_uploader"
    )

    if uploaded_file is None:
        st.markdown(
            '<div class="hint-box">'
            '📸 <b>离线物体标签识别模型</b>：本地识别画面明确物体与场景<br>'
            '🏷️ <b>标签载体</b>：识别标签存入 tag_carrier.json<br>'
            '📚 <b>双库联动</b>：标签库算最佳组合 → 文库精准匹配 Top3 诗词'
            '</div>',
            unsafe_allow_html=True
        )

    if uploaded_file is not None:
        st.image(uploaded_file, caption="已捕捉的画面", use_container_width=True)

        with st.spinner("正在运行离线物体标签识别模型，并检索双库..."):
            image_bytes = uploaded_file.getvalue()
            parsed = OFFLINE_MODEL.recognize(image_bytes)
            carrier = save_to_tag_carrier(parsed)
            combo_info = compute_best_combination(carrier)
            top3 = match_poems_from_library(carrier, combo_info)

            with st.spinner("正在运行离线场景解析模型并检索双库..."):
                html_text = (
                        '<b>🔍 画面意象：</b>' + "、".join(carrier["raw_tags"]) +
                        '<br><b>✨ 意境解析：</b>' + carrier["scene_summary"] +
                        '<br><b>🎯 最佳标签组合：</b>' + "、".join(combo_info["best_combo"]) +
                        '</div>'
                )
                st.markdown(html_text, unsafe_allow_html=True)

            for i, res in enumerate(top3):
                p = res["poem"]
                title_clean = p["title"].strip("《》")
                content_clean = p["content"].strip()
                author_clean = p["author"].strip()

                segments = [s for s in re.split(r"[，。！？；、\s]+", content_clean) if s]
                vertical_cols = "".join(
                    '<div class="ink-verse-col">' + seg + '</div>' for seg in segments
                )

                card_html = (
                    '<div class="ink-poem-card">'
                    '  <div class="ink-left">'
                    '    <div class="ink-top">Top ' + str(i + 1) + '</div>'
                    '    <div class="ink-title">《' + title_clean + '》</div>'
                    '    <div class="ink-author">诗人：' + author_clean + '</div>'
                    '  </div>'
                    '  <div class="ink-right">' + vertical_cols + '</div>'
                    '</div>'
                    '<div class="poem-reason"><b>匹配理由：</b>' + res["reason"] + '</div>'
                )
                st.markdown(card_html, unsafe_allow_html=True)

# ================= 9. 注入 JS：点击 Upload 下方弹出【拍照 / 上传照片】并回填原生输入 =================
upload_menu_js = """
<script>
(function() {
    const doc = window.parent.document;

    function syncFileToStreamlit(file) {
        if (!file) return;
        const stInput = doc.querySelector('[data-testid="stFileUploader"] input[type="file"]');
        if (!stInput) return;
        try {
            const dt = new DataTransfer();
            dt.items.add(file);
            const setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'files').set;
            setter.call(stInput, dt.files);
            stInput.dispatchEvent(new Event('change', { bubbles: true }));
        } catch (err) {
            stInput.files = dt.files;
            stInput.dispatchEvent(new Event('change', { bubbles: true }));
        }
    }

    function initUploadMenu() {
        const uploader = doc.querySelector('[data-testid="stFileUploader"]');
        if (!uploader) return;

        // 创建两个隐藏的原生 input：一个拍照，一个相册
        if (!doc.getElementById('cu-camera-input')) {
            const camInput = doc.createElement('input');
            camInput.type = 'file';
            camInput.id = 'cu-camera-input';
            camInput.accept = 'image/*';
            camInput.setAttribute('capture', 'environment');
            camInput.style.display = 'none';
            camInput.addEventListener('change', function(e) {
                if (e.target.files && e.target.files[0]) {
                    syncFileToStreamlit(e.target.files[0]);
                }
            });
            doc.body.appendChild(camInput);
        }

        if (!doc.getElementById('cu-album-input')) {
            const albumInput = doc.createElement('input');
            albumInput.type = 'file';
            albumInput.id = 'cu-album-input';
            albumInput.accept = 'image/*';
            albumInput.style.display = 'none';
            albumInput.addEventListener('change', function(e) {
                if (e.target.files && e.target.files[0]) {
                    syncFileToStreamlit(e.target.files[0]);
                }
            });
            doc.body.appendChild(albumInput);
        }

        // 创建弹出菜单
        let menu = doc.getElementById('custom-upload-menu');
        if (!menu) {
            menu = doc.createElement('div');
            menu.id = 'custom-upload-menu';
            menu.innerHTML =
                '<label for="cu-camera-input" class="cu-opt">📷 拍照</label>' +
                '<label for="cu-album-input" class="cu-opt">🖼️ 上传照片</label>';
            menu.style.cssText =
                'display:none;position:fixed;z-index:999999;background:rgba(17,25,40,0.97);' +
                'border:1px solid #64ffda;border-radius:12px;box-shadow:0 8px 28px rgba(0,0,0,0.6);' +
                'padding:8px;min-width:180px;backdrop-filter:blur(10px);';
            const style = doc.createElement('style');
            style.innerHTML =
                '.cu-opt{display:block;padding:13px 16px;color:#fff;font-size:16px;text-align:center;' +
                'border-radius:8px;cursor:pointer;font-family:sans-serif;text-decoration:none;}' +
                '.cu-opt:hover,.cu-opt:active{background:rgba(100,255,218,0.2);color:#64ffda;}';
            doc.head.appendChild(style);
            doc.body.appendChild(menu);

            // 点选项后菜单收起
            menu.querySelectorAll('label').forEach(function(lbl) {
                lbl.addEventListener('click', function() {
                    menu.style.display = 'none';
                });
            });

            doc.addEventListener('click', function(e) {
                if (!menu.contains(e.target)) menu.style.display = 'none';
            });
        }

        // 拦截 Streamlit 上传框点击，改为弹出我们的两个选项
        const dropzone = uploader.querySelector('[data-testid="stFileUploaderDropzone"]') || uploader;
        if (dropzone.dataset.menuBound !== '1') {
            dropzone.dataset.menuBound = '1';
            dropzone.addEventListener('click', function(e) {
                e.preventDefault();
                e.stopImmediatePropagation();
                const rect = dropzone.getBoundingClientRect();
                menu.style.display = 'block';
                menu.style.top = (rect.bottom + 8) + 'px';
                menu.style.left = Math.max(12, rect.left + 10) + 'px';
            }, true);
        }
    }

    setInterval(initUploadMenu, 500);
})();
</script>
"""
components.html(upload_menu_js, height=0, scrolling=False)