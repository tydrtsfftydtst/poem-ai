import streamlit as st
import streamlit.components.v1 as components
import os
import re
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
        json_path = os.path.join(BASE_DIR, "poems_db.json")
        if os.path.exists(json_path):
            try:
                with open(json_path, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                for item in raw:
                    tlist = [str(t).strip() for t in item.get("tags", []) if str(t).strip()]
                    if not tlist:
                        continue
                    poem_list.append({
                        "id": poem_id,
                        "title": item.get("title", "佚名"),
                        "era": item.get("era", "未知"),
                        "author": item.get("author", "佚名"),
                        "content": item.get("content", ""),
                        "tags_by_dim": {"意象关键词": tlist},
                        "all_tags": tlist,
                    })
                    dimension_tags["意象关键词"].update(tlist)
                    poem_id += 1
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

# ================= 3. 离线场景解析模型 =================
def offline_scene_analyzer(uploaded_file):
    image = Image.open(uploaded_file).convert("RGB")
    image.thumbnail((128, 128))
    stat = ImageStat.Stat(image)
    r, g, b = stat.mean[:3]
    std_r, std_g, std_b = stat.stddev[:3]
    brightness = 0.299 * r + 0.587 * g + 0.114 * b
    contrast = (std_r + std_g + std_b) / 3.0
    chroma = max(r, g, b) - min(r, g, b)

    tags = []
    scene_desc = []

    if g >= r and g >= b and g > 60:
        tags.extend(["花草", "树木", "生机"])
        scene_desc.append("绿色自然植被为主")
    elif b > r and b > g:
        tags.extend(["冷色调", "江水"])
        scene_desc.append("冷蓝色调，似水域或夜空")
    elif r > b and r > g:
        tags.extend(["暖色调", "太阳"])
        scene_desc.append("暖黄红色调，似阳光或晚霞")

    if brightness < 65:
        tags.extend(["夜晚", "月亮", "孤寂"])
        scene_desc.append("低亮度，似夜晚")
    elif brightness > 175:
        tags.extend(["晴天", "太阳", "喜悦"])
        scene_desc.append("高亮度，似晴朗白昼")
    else:
        if r > b and brightness > 110:
            tags.extend(["黄昏", "落日", "闲适"])
            scene_desc.append("中亮暖色，似黄昏")
        else:
            tags.extend(["云", "闲适"])
            scene_desc.append("光线柔和")

    if b >= r and chroma < 45 and brightness > 150:
        tags.append("雪")
        scene_desc.append("高亮冷白低饱和，疑似雪景")
    elif brightness < 80 and chroma < 30:
        tags.append("冬")

    if contrast > 65:
        tags.append("豪迈")
    elif contrast < 35:
        tags.append("孤寂")

    img_hash = hashlib.md5(uploaded_file.getvalue()).hexdigest()
    random.seed(img_hash)
    detail_pool = ["山", "江水", "花草", "树木", "云", "鸟", "建筑"]
    if b > r and brightness < 120:
        detail_pool.append("雨")
    tags.extend(random.sample(detail_pool, 2))

    tags = list(dict.fromkeys(tags))
    return {
        "raw_tags": tags,
        "features": {
            "rgb": [round(r, 1), round(g, 1), round(b, 1)],
            "brightness": round(brightness, 1),
            "contrast": round(contrast, 1),
            "chroma": round(chroma, 1),
        },
        "scene_summary": "；".join(scene_desc) if scene_desc else "自然光影画面",
        "image_hash": img_hash,
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

def save_to_tag_carrier(parsed_data):
    carrier = {
        "image_hash": parsed_data["image_hash"],
        "raw_tags": parsed_data["raw_tags"],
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

# ================= 4. 标签组合与文库匹配 =================
SYNONYMS = {
    "夕阳": "黄昏", "落日": "黄昏", "晚霞": "黄昏", "余晖": "黄昏",
    "明月": "月亮", "月": "月亮", "白玉盘": "月亮",
    "河": "江水", "湖": "江水", "水": "江水",
    "花": "花草", "花朵": "花草", "樱花": "花草", "桃花": "花草",
    "树": "树木", "树林": "树木", "森林": "树木",
    "伤心": "孤寂", "悲凉": "孤寂", "难过": "孤寂",
    "开心": "喜悦", "快乐": "喜悦", "晴": "晴天",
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
                if t in lib_tag or lib_tag in t:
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

    return {
        "normalized_tags": norm_tags,
        "best_combo": best_combo,
    }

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

        results.append({
            "poem": poem,
            "score": round(score, 2),
            "reason": "；".join(reasons) + "。",
        })

    results.sort(key=lambda x: x["score"], reverse=True)
    top3 = results[:3]
    for item in top3:
        st.session_state.shown_poem_ids.add(item["poem"]["id"])
    if len(st.session_state.shown_poem_ids) >= max(len(poems) - 3, 1):
        st.session_state.shown_poem_ids.clear()
    return top3

# ================= 5. 满天瀑布古诗背景 =================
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

# ================= 6. 主界面 =================
st.markdown('<div class="main-title">🌌 诗词意境 AI 识别</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">一眼万年，AI 为你寻找跨越时空的共鸣</div>', unsafe_allow_html=True)

col1, col2, col3 = st.columns([1, 2, 1])

with col2:
    uploaded_file = st.file_uploader(
        "📸 点此拍照 或 上传照片",
        type=["jpg", "jpeg", "png"],
        label_visibility="visible"
    )

    if uploaded_file is None:
        st.markdown(
            '<div class="hint-box">'
            '📸 <b>端侧离线解析</b>：纯代码 CV 模型，0 网络依赖<br>'
            '🧮 <b>标签组合引擎</b>：math.comb 计算组合空间与面积权重<br>'
            '📚 <b>双库联动</b>：标签库算最佳组合 → 文库精准匹配诗词'
            '</div>',
            unsafe_allow_html=True
        )

    if uploaded_file is not None:
        st.image(uploaded_file, caption="已捕捉的画面", use_container_width=True)

        with st.spinner("正在运行离线场景解析模型并检索双库..."):
            parsed = offline_scene_analyzer(uploaded_file)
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
                st.markdown(
                    '<div class="poem-card">'
                    '<div class="poem-title">Top ' + str(i + 1) + ' 《' + res["poem"]["title"] + '》 · ' + res["poem"]["author"] + ' · ' + res["poem"]["era"] + '</div>'
                    '<div class="poem-content">' + res["poem"]["content"] + '</div>'
                    '<div class="poem-reason"><b>匹配理由：</b>' + res["reason"] + '</div>'
                    '</div>',
                    unsafe_allow_html=True
                )

# ================= 7. 注入 JS：点击 Upload 下方弹出【拍照 / 上传照片】 =================
menu_js = """
<script>
(function() {
    const doc = window.parent.document;
    function initUploadMenu() {
        const uploader = doc.querySelector('[data-testid="stFileUploader"]');
        if (!uploader) return;
        const input = uploader.querySelector('input[type="file"]');
        if (!input) return;
        input.setAttribute('accept', 'image/*');

        const buttons = uploader.querySelectorAll('button');
        if (!buttons.length) return;
        const uploadBtn = buttons[0];

        if (uploadBtn.dataset.menuBound === '1') return;
        uploadBtn.dataset.menuBound = '1';

        let menu = doc.getElementById('custom-upload-menu');
        if (!menu) {
            menu = doc.createElement('div');
            menu.id = 'custom-upload-menu';
            menu.innerHTML = '<div class="cu-opt" id="cu-camera">📷 拍照</div><div class="cu-opt" id="cu-album">🖼️ 上传照片</div>';
            menu.style.cssText = 'display:none;position:absolute;z-index:999999;background:rgba(17,25,40,0.96);border:1px solid #64ffda;border-radius:12px;box-shadow:0 8px 28px rgba(0,0,0,0.6);padding:8px;min-width:170px;backdrop-filter:blur(10px);';
            const style = doc.createElement('style');
            style.innerHTML = '.cu-opt{padding:12px 16px;color:#fff;font-size:15px;text-align:center;border-radius:8px;cursor:pointer;font-family:sans-serif;} .cu-opt:hover,.cu-opt:active{background:rgba(100,255,218,0.2);color:#64ffda;}';
            doc.head.appendChild(style);
            doc.body.appendChild(menu);

            doc.getElementById('cu-camera').addEventListener('click', function(e) {
                e.stopPropagation();
                menu.style.display = 'none';
                input.setAttribute('accept', 'image/*');
                input.setAttribute('capture', 'environment');
                input.click();
            });
            doc.getElementById('cu-album').addEventListener('click', function(e) {
                e.stopPropagation();
                menu.style.display = 'none';
                input.setAttribute('accept', 'image/*');
                input.removeAttribute('capture');
                input.click();
            });
        }

        const dropzone = uploader.querySelector('[data-testid="stFileUploaderDropzone"]') || uploader;
        dropzone.addEventListener('click', function(e) {
            e.preventDefault();
            e.stopImmediatePropagation();
            const rect = dropzone.getBoundingClientRect();
            menu.style.display = 'block';
            menu.style.top = (rect.bottom + window.scrollY + 8) + 'px';
            menu.style.left = (rect.left + window.scrollX + 10) + 'px';
        }, true);

        doc.addEventListener('click', function(e) {
            if (!menu.contains(e.target)) menu.style.display = 'none';
        });
    }
    setInterval(initUploadMenu, 500);
})();
</script>
"""
components.html(menu_js, height=0, scrolling=False)