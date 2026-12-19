import os
os.environ.setdefault("HF_ENDPOINT", "https://hf-mirror.com")

import streamlit as st
import streamlit.components.v1 as components
import re
import io
import json
import math
import hashlib
from datetime import datetime
from collections import defaultdict
from PIL import Image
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

# ================= 3. 离线视觉模型加载（ChineseCLIP 零样本） =================
@st.cache_resource
def load_offline_clip_model():
    try:
        import torch
        from transformers import ChineseCLIPProcessor, ChineseCLIPModel
        model_name = "OFA-Sys/chinese-clip-vit-base-patch16"
        processor = ChineseCLIPProcessor.from_pretrained(model_name)
        model = ChineseCLIPModel.from_pretrained(model_name)
        model.eval()
        return model, processor, torch
    except Exception:
        return None, None, None

CLIP_MODEL, CLIP_PROCESSOR, TORCH = load_offline_clip_model()

def build_candidate_labels():
    # 不做任何过滤：标签库里的所有具体标签原样保留，再加常见意象词
    lib_tags = [str(t).strip() for t in tag_library.get("unique_tags_all", []) if str(t).strip()]
    specific_base = [
        "桃花", "樱花", "荷花", "梅花", "柳树", "松树", "竹子", "草地", "森林",
        "高山", "江水", "湖面", "瀑布", "沙漠", "落晖", "夕阳", "落日", "黄昏",
        "夜晚", "月亮", "明月", "残月", "太阳", "晴天", "雨天", "雪", "雪景",
        "云", "飞鸟", "孤舟", "古建筑", "亭台", "桥梁", "街道", "田园", "城市",
        "人物", "自拍", "花朵", "树木", "秋月", "寒蝉", "长亭", "杨柳", "梅子",
        "麦花", "菜花", "黄蝶", "莲叶", "白鹭", "翠柳", "西岭", "朝霞", "晚霞"
    ]
    merged = []
    seen = set()
    for t in lib_tags + specific_base:
        if t and t not in seen:
            seen.add(t)
            merged.append(t)
    return merged

CANDIDATE_LABELS = build_candidate_labels()

# ================= 4. 离线识别总入口（仅 ChineseCLIP，无像素兜底） =================
def offline_model_analyzer(image_bytes):
    image = Image.open(io.BytesIO(image_bytes)).convert("RGB")
    img_hash = hashlib.md5(image_bytes).hexdigest()

    if CLIP_MODEL is None or CLIP_PROCESSOR is None or TORCH is None:
        return {
            "model": "ChineseCLIP-ZeroShot (Not Loaded)",
            "raw_tags": [],
            "confidence": {},
            "scene_summary": "离线视觉模型未加载成功，请检查 transformers/torch 依赖或本地缓存。",
            "features": {"candidate_count": len(CANDIDATE_LABELS)},
            "image_hash": img_hash,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

    try:
        inputs = CLIP_PROCESSOR(
            text=CANDIDATE_LABELS,
            images=image,
            return_tensors="pt",
            padding=True
        )
        with TORCH.no_grad():
            outputs = CLIP_MODEL(**inputs)
            probs = outputs.logits_per_image.softmax(dim=1)[0]
            top_k = 6
            values, indices = probs.topk(min(top_k, len(CANDIDATE_LABELS)))
            labels = [CANDIDATE_LABELS[int(i)] for i in indices]
            conf = {labels[i]: round(float(values[i]), 4) for i in range(len(labels))}
        return {
            "model": "ChineseCLIP-ZeroShot",
            "raw_tags": labels,
            "confidence": conf,
            "scene_summary": "离线视觉模型识别到具体意象：" + "、".join(labels),
            "features": {"candidate_count": len(CANDIDATE_LABELS)},
            "image_hash": img_hash,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
    except Exception as e:
        return {
            "model": "ChineseCLIP-ZeroShot (Error)",
            "raw_tags": [],
            "confidence": {},
            "scene_summary": "离线视觉模型推理失败：" + str(e),
            "features": {"candidate_count": len(CANDIDATE_LABELS)},
            "image_hash": img_hash,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

# ================= 5. 标签载体 =================
def save_to_tag_carrier(parsed_data):
    carrier = {
        "model": parsed_data.get("model", "unknown"),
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

# ================= 6. 标签库具体标签组合与权重（不做同义词归一、不过滤词） =================
def compute_best_combination(carrier):
    raw_tags = list(dict.fromkeys(carrier.get("raw_tags", [])))
    dim_tags = tag_library["dimension_tags"]
    area_ratio = tag_library["dimension_area_ratio"]
    tag_freq = tag_library["tag_freq"]

    tag_to_dim = {}
    for dim, tlist in dim_tags.items():
        for t in tlist:
            tag_to_dim[t] = dim

    candidates = []
    used_tags = set()

    # 第一轮：精确具体标签命中
    for t in raw_tags:
        if t in tag_to_dim:
            dim = tag_to_dim[t]
            area = area_ratio.get(dim, 0.1)
            freq = tag_freq.get(t, 1)
            score = area * 100 + freq * 2 + 10
            candidates.append((t, dim, round(score, 2)))
            used_tags.add(t)

    # 第二轮：具体子串包含兜底（如“桃花”对“桃花”），但不改宽泛类别
    for t in raw_tags:
        if t in used_tags:
            continue
        for lib_tag, dim in tag_to_dim.items():
            if lib_tag in t or t in lib_tag:
                area = area_ratio.get(dim, 0.1)
                freq = tag_freq.get(lib_tag, 1)
                score = area * 100 + freq * 2
                candidates.append((lib_tag, dim, round(score, 2)))
                used_tags.add(lib_tag)
                break

    # 第三轮：原始具体标签直接保留
    for t in raw_tags:
        if len(candidates) >= 3:
            break
        if t not in used_tags:
            dim = tag_to_dim.get(t, "意象关键词")
            area = area_ratio.get(dim, 0.1)
            freq = tag_freq.get(t, 1)
            score = area * 80 + freq
            candidates.append((t, dim, round(score, 2)))
            used_tags.add(t)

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
        "raw_tags": raw_tags,
        "best_combo": best_combo,
        "best_combo_details": unique_cands[:3],
    }

# ================= 7. 文库匹配 =================
if "shown_poem_ids" not in st.session_state:
    st.session_state.shown_poem_ids = set()

def match_poems_from_library(carrier, combination_info):
    if not poems:
        return []

    raw_tags = set(combination_info.get("raw_tags", []))
    combo_tags = set(combination_info["best_combo"])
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
        hit_raw = raw_tags & poem_tags

        for t in hit_combo:
            dim = tag_to_dim.get(t, "意象关键词")
            score += 100 * (0.5 + area_ratio.get(dim, 0.1)) + tag_freq.get(t, 1)

        for t in hit_raw:
            if t not in hit_combo:
                dim = tag_to_dim.get(t, "意象关键词")
                score += 60 * (0.5 + area_ratio.get(dim, 0.1))

        for t in combo_tags:
            if t not in hit_combo:
                for pt in poem_tags:
                    if (len(t) >= 2 or len(pt) >= 2) and (t in pt or pt in t):
                        score += 30
                        break

        if poem["id"] in st.session_state.shown_poem_ids and len(poems) > 15:
            score *= 0.6

        reasons = []
        if hit_combo:
            reasons.append("命中具体标签【" + "、".join(sorted(list(hit_combo))) + "】")
        if hit_raw - hit_combo:
            reasons.append("画面具体意象呼应【" + "、".join(sorted(list(hit_raw - hit_combo))) + "】")
        if not reasons:
            reasons.append("依据具体标签权重与整体意境契合度推荐")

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

# ================= 8. 满天瀑布古诗背景 =================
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

# ================= 9. 主界面 =================
st.markdown('<div class="main-title">🌌 诗词意境 AI 识别</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">一眼万年，AI 为你寻找跨越时空的共鸣</div>', unsafe_allow_html=True)

col1, col2, col3 = st.columns([1, 2, 1])

with col2:
    uploaded_file = st.file_uploader(
        "📸 点此拍照 或 上传照片",
        type=["jpg", "jpeg", "png"],
        label_visibility="visible",
        key="main_uploader"
    )

    if uploaded_file is None:
        model_status = "ChineseCLIP 零样本模型已就绪" if CLIP_MODEL is not None else "ChineseCLIP 未加载（请检查依赖或缓存）"
        st.markdown(
            '<div class="hint-box">'
            '📸 <b>离线具体物体标签识别模型</b>：' + model_status + '<br>'
            '🏷️ <b>标签载体</b>：识别具体标签存入 tag_carrier.json<br>'
            '📚 <b>双库联动</b>：具体标签组合 → 文库精准匹配 Top3 诗词'
            '</div>',
            unsafe_allow_html=True
        )

    if uploaded_file is not None:
        st.image(uploaded_file, caption="已捕捉的画面", use_container_width=True)

        with st.spinner("正在运行离线具体物体标签识别模型，并检索双库..."):
            image_bytes = uploaded_file.getvalue()
            parsed = offline_model_analyzer(image_bytes)
            carrier = save_to_tag_carrier(parsed)

            if not carrier.get("raw_tags"):
                st.error("离线视觉模型未识别出具体标签：" + carrier.get("scene_summary", ""))
            else:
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

# ================= 10. 微信式 Upload 菜单 =================
upload_menu_js = """
<script>
(function() {
    const doc = window.parent.document;
    let programmaticClick = false;

    function initWeChatStyleMenu() {
        const uploader = doc.querySelector('[data-testid="stFileUploader"]');
        if (!uploader) return;
        const input = uploader.querySelector('input[type="file"]');
        if (!input) return;

        input.setAttribute('accept', 'image/*');
        const dropzone = uploader.querySelector('[data-testid="stFileUploaderDropzone"]') || uploader;

        let menu = doc.getElementById('wechat-upload-sheet');
        if (!menu) {
            menu = doc.createElement('div');
            menu.id = 'wechat-upload-sheet';
            menu.innerHTML =
                '<div class="wx-mask" id="wx-mask"></div>' +
                '<div class="wx-sheet">' +
                '  <div class="wx-opt" id="wx-camera">📷 拍照</div>' +
                '  <div class="wx-opt" id="wx-album">🖼️ 上传照片</div>' +
                '  <div class="wx-cancel" id="wx-cancel">取消</div>' +
                '</div>';
            const style = doc.createElement('style');
            style.innerHTML =
                '#wechat-upload-sheet{display:none;position:fixed;inset:0;z-index:2147483647;font-family:sans-serif;}' +
                '.wx-mask{position:absolute;inset:0;background:rgba(0,0,0,0.55);}' +
                '.wx-sheet{position:absolute;left:0;right:0;bottom:0;background:#1f1f1f;padding:12px 16px 24px;border-radius:18px 18px 0 0;color:#fff;}' +
                '.wx-opt{padding:16px;text-align:center;font-size:17px;border-bottom:1px solid rgba(255,255,255,0.08);cursor:pointer;}' +
                '.wx-opt:active{background:rgba(255,255,255,0.08);}' +
                '.wx-cancel{margin-top:10px;padding:14px;text-align:center;font-size:16px;color:#64ffda;background:rgba(255,255,255,0.06);border-radius:12px;cursor:pointer;}';
            doc.head.appendChild(style);
            doc.body.appendChild(menu);

            const hide = () => { menu.style.display = 'none'; };

            doc.getElementById('wx-mask').addEventListener('click', hide);
            doc.getElementById('wx-cancel').addEventListener('click', hide);

            doc.getElementById('wx-camera').addEventListener('click', function(e) {
                e.stopPropagation();
                hide();
                input.setAttribute('accept', 'image/*');
                input.setAttribute('capture', 'environment');
                programmaticClick = true;
                input.click();
            });

            doc.getElementById('wx-album').addEventListener('click', function(e) {
                e.stopPropagation();
                hide();
                input.setAttribute('accept', 'image/*');
                input.removeAttribute('capture');
                programmaticClick = true;
                input.click();
            });
        }

        if (dropzone.dataset.wxBound !== '1') {
            dropzone.dataset.wxBound = '1';
            dropzone.addEventListener('click', function(e) {
                if (programmaticClick) {
                    programmaticClick = false;
                    return;
                }
                e.preventDefault();
                e.stopImmediatePropagation();
                const menuEl = doc.getElementById('wechat-upload-sheet');
                if (menuEl) menuEl.style.display = 'block';
            }, true);
        }
    }

    setInterval(initWeChatStyleMenu, 400);
})();
</script>
"""
components.html(upload_menu_js, height=0, scrolling=False)