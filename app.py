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
st.set_page_config(page_title="诗词意境 AI 识别", page_icon="🖋️", layout="wide")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
POEM_LIB_PATH = os.path.join(BASE_DIR, "poem_library.json")
TAG_LIB_PATH = os.path.join(BASE_DIR, "tag_library.json")
CARRIER_PATH = os.path.join(BASE_DIR, "tag_carrier.json")

def local_css(file_name):
    css_path = os.path.join(BASE_DIR, file_name)
    if os.path.exists(css_path):
        with open(css_path, encoding="utf-8") as f:
            st.markdown("<style>" + f.read() + "</style>", unsafe_allow_html=True)

local_css("styles/style.css")

# ================= 1. 双库建立 =================
DIM_COL_INDICES = {
    "自然元素": 5,
    "季节时间": 6,
    "空间场景": 7,
    "情绪氛围": 8,
    "意象关键词": 9,
}

BAD_TEXT_VALUES = {
    "陈述", "备注", "解析", "惊喜", "悲伤", "说明", "悠闲", "活泼", "疑问",
    "感叹", "追忆", "祈使", "反问",
    "苍凉", "清新", "明媚", "宁静", "雅致", "幽静", "萧瑟", "朦胧", "空灵",
    "温馨", "孤寂", "凄清", "壮阔", "田园牧歌",
    "冷色调", "暖色调", "中性色调",
    "nan", "none", ""
}

def clean_tag_list(val):
    if val is None:
        return []
    text = str(val).strip()
    if not text or text.lower() in ["nan", "none"]:
        return []
    text = re.sub(r"[★☆]", "", text)
    parts = re.split(r"[,，、;；/\s]+", text)
    return [p.strip() for p in parts if p.strip()]

def is_valid_poem_content(text):
    if not text:
        return False
    t = str(text).strip().strip("《》")
    if t.lower() in BAD_TEXT_VALUES:
        return False
    if len(t) < 8:
        return False
    has_punct = any(p in t for p in "，。！？；、")
    han_count = len(re.findall(r"[\u4e00-\u9fff]", t))
    return has_punct and han_count >= 8

def clean_poem_content(text):
    return str(text or "").strip().strip("《》")

def build_and_persist_dual_libraries():
    excel_path = None
    for name in ["工作簿.xlsx", "工作簿.xlsm"]:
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

            content_col = 4
            dim_cols = dict(DIM_COL_INDICES)
            is_second_schema = False

            for row in sheet.iter_rows(values_only=True):
                if not row:
                    continue
                cells = [str(c).strip() if c is not None else "" for c in row]

                # 识别表头，动态更新列位置
                if "诗词篇目" in cells or "诗句" in cells:
                    content_col = None
                    dim_cols = {}
                    is_second_schema = ("诗句" in cells)

                    for idx, head in enumerate(cells):
                        if head in ["原文", "节选原文", "诗句", "诗词原文"]:
                            content_col = idx
                        if head == "自然元素":
                            dim_cols["自然元素"] = idx
                        if head == "季节时间":
                            dim_cols["季节时间"] = idx
                        if head == "空间场景":
                            dim_cols["空间场景"] = idx
                        if head == "情绪氛围":
                            dim_cols["情绪氛围"] = idx
                        if head == "意象关键词":
                            dim_cols["意象关键词"] = idx
                        if head == "参考标签":
                            dim_cols.setdefault("参考标签", idx)

                    if content_col is None:
                        content_col = 1 if is_second_schema else 4
                    continue

                if len(cells) < 5:
                    continue

                # 解析当前行字段
                if is_second_schema and len(cells) >= 4:
                    # 诗句 / 作者 / 出处 / 语气 / 场景氛围 / 核心意象 / 情感色彩 / 画面色调 / 参考标签
                    if not cells[0].isdigit():
                        continue
                    content_candidate = cells[1]
                    author = cells[2] or "佚名"
                    title = cells[3].strip("《》") if cells[3] else content_candidate[:8]
                    era = "近现代/古"
                    tags_raw_text = cells[8] if len(cells) > 8 and cells[8] else ""
                else:
                    title = cells[1] if len(cells) > 1 else ""
                    if title in ["诗词篇目", "None", "序号", "", "nan", "诗句"] or not title:
                        continue
                    if len(cells) <= content_col:
                        continue
                    content_candidate = cells[content_col]
                    era = cells[2] if len(cells) > 2 and cells[2] else "未知"
                    author = cells[3] if len(cells) > 3 and cells[3] else "佚名"
                    tags_raw_text = ""

                if not is_valid_poem_content(content_candidate):
                    continue

                content = clean_poem_content(content_candidate)
                if not content:
                    continue

                tags_by_dim = {}
                all_tags = []

                if is_second_schema:
                    for t in clean_tag_list(tags_raw_text):
                        all_tags.append(t)
                    tags_by_dim["参考标签"] = list(dict.fromkeys(all_tags))
                else:
                    for dim, idx in dim_cols.items():
                        if idx < len(cells):
                            tlist = clean_tag_list(cells[idx])
                            tags_by_dim[dim] = tlist
                            all_tags.extend(tlist)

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
        except Exception as e:
            st.warning("工作簿读取异常：" + str(e))

    if not poem_list:
        poem_list = [{
            "id": 1, "title": "天净沙·秋思", "era": "元", "author": "马致远",
            "content": "枯藤老树昏鸦，小桥流水人家，古道西风瘦马。夕阳西下，断肠人在天涯。",
            "tags_by_dim": {"自然元素": ["树", "水", "马"], "季节时间": ["秋", "黄昏"],
                            "空间场景": ["古道"], "情绪氛围": ["孤寂", "思乡"],
                            "意象关键词": ["黄昏", "落叶"]},
            "all_tags": ["树", "水", "马", "秋", "黄昏", "古道", "孤寂", "思乡", "落叶"]
        }]
        for p in poem_list:
            for dim, tlist in p["tags_by_dim"].items():
                for t in tlist:
                    dimension_tags[dim].add(t)
    else:
        for p in poem_list:
            for dim, tlist in p["tags_by_dim"].items():
                for t in tlist:
                    dimension_tags[dim].add(t)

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

# ================= 2. 标签库约束的离线 ChineseCLIP =================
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
    except Exception as e:
        st.warning("ChineseCLIP 模型加载失败：" + str(e))
        return None, None, None

CLIP_MODEL, CLIP_PROCESSOR, TORCH = load_offline_clip_model()

def build_candidate_labels():
    lib_tags = [
        str(t).strip()
        for t in tag_library.get("unique_tags_all", [])
        if str(t).strip()
    ]
    return list(dict.fromkeys(lib_tags))

CANDIDATE_LABELS = build_candidate_labels()

def offline_model_analyzer(image_bytes):
    image = Image.open(io.BytesIO(image_bytes)).convert("RGB")
    img_hash = hashlib.md5(image_bytes).hexdigest()

    if CLIP_MODEL is None or CLIP_PROCESSOR is None or TORCH is None:
        return {
            "model": "ChineseCLIP (Not Loaded)",
            "raw_tags": [],
            "confidence": {},
            "scene_summary": "离线视觉模型未加载成功。",
            "features": {},
            "image_hash": img_hash,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

    if not CANDIDATE_LABELS:
        return {
            "model": "ChineseCLIP-ZeroShot(Label-Constrained)",
            "raw_tags": [],
            "confidence": {},
            "scene_summary": "标签库为空，无法约束模型识别。",
            "features": {"candidate_count": 0},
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
            values, indices = probs.topk(min(8, len(CANDIDATE_LABELS)))
            labels = [CANDIDATE_LABELS[int(i)] for i in indices]
            conf = {labels[i]: round(float(values[i]), 4) for i in range(len(labels))}

        lib_tag_set = set(tag_library.get("unique_tags_all", []))
        labels = [t for t in labels if t in lib_tag_set]
        conf = {t: conf[t] for t in labels if t in conf}

        if not labels:
            return {
                "model": "ChineseCLIP-ZeroShot(Label-Constrained)",
                "raw_tags": [],
                "confidence": {},
                "scene_summary": "模型输出均不在标签库范围内。",
                "features": {
                    "candidate_count": len(CANDIDATE_LABELS),
                    "constrained_by_tag_library": True,
                },
                "image_hash": img_hash,
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }

        return {
            "model": "ChineseCLIP-ZeroShot(Label-Constrained)",
            "raw_tags": labels,
            "confidence": conf,
            "scene_summary": "标签库约束下识别到具体意象：" + "、".join(labels),
            "features": {
                "candidate_count": len(CANDIDATE_LABELS),
                "constrained_by_tag_library": True,
            },
            "image_hash": img_hash,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
    except Exception as e:
        return {
            "model": "ChineseCLIP (Error)",
            "raw_tags": [],
            "confidence": {},
            "scene_summary": "推理失败：" + str(e),
            "features": {},
            "image_hash": img_hash,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

# ================= 3. 载体、全标签组合、1:1 匹配 =================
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

def compute_best_combination(carrier):
    raw_tags = list(dict.fromkeys(carrier.get("raw_tags", [])))
    dim_tags = tag_library["dimension_tags"]
    area_ratio = tag_library["dimension_area_ratio"]
    tag_freq = tag_library["tag_freq"]
    tag_to_dim = {t: dim for dim, tlist in dim_tags.items() for t in tlist}

    details = []
    for t in raw_tags:
        if t in tag_to_dim:
            dim = tag_to_dim[t]
            score = round(area_ratio.get(dim, 0.1) * 100 + tag_freq.get(t, 1) * 2, 2)
            details.append((t, dim, score))
        else:
            details.append((t, "未收录", 0.0))
    details.sort(key=lambda x: x[2], reverse=True)
    return {
        "raw_tags": raw_tags,
        "best_combo": [d[0] for d in details],
        "best_combo_details": details,
    }

if "shown_poem_ids" not in st.session_state:
    st.session_state.shown_poem_ids = set()

def match_poems_from_library(carrier, combination_info):
    if not poems:
        return []
    combo_tags = list(combination_info.get("best_combo", []))
    area_ratio = tag_library["dimension_area_ratio"]
    tag_freq = tag_library["tag_freq"]
    tag_to_dim = {t: dim for dim, tlist in tag_library["dimension_tags"].items() for t in tlist}

    results = []
    for poem in poems:
        poem_tags = set(poem["all_tags"])
        score, hit_tags = 0.0, []
        for t in combo_tags:
            if t in poem_tags:
                dim = tag_to_dim.get(t, "意象关键词")
                score += 100 * area_ratio.get(dim, 0.1) + tag_freq.get(t, 1) * 2
                hit_tags.append(t)
        if score == 0:
            continue
        if poem["id"] in st.session_state.shown_poem_ids and len(poems) > 15:
            score *= 0.6
        results.append({
            "poem": poem,
            "score": round(score, 2),
            "reason": "命中具体标签【" + "、".join(hit_tags) + "】。" if hit_tags else "无精确命中。",
            "hit_count": len(hit_tags),
        })

    results.sort(key=lambda x: (x["score"], x["hit_count"]), reverse=True)
    top3 = results[:3]
    for item in top3:
        st.session_state.shown_poem_ids.add(item["poem"]["id"])
    if len(st.session_state.shown_poem_ids) >= max(len(poems) - 3, 1):
        st.session_state.shown_poem_ids.clear()
    return top3

# ================= 4. 60句水墨瀑布流 =================
WATERFALL_POEMS = [
    "蝉噪林逾静<br>鸟鸣山更幽",
    "余霞散成绮<br>澄江静如练",
    "池塘生春草<br>园柳变鸣禽",
    "暧暧远人村<br>依依墟里烟",
    "云无心以出岫<br>鸟倦飞而知还",
    "山际见来烟<br>竹中窥落日",
    "林断山更续<br>洲尽江复开",
    "微云淡河汉<br>疏雨滴梧桐",
    "山路元无雨<br>空翠湿人衣",
    "漠漠水田飞白鹭<br>阴阴夏木啭黄鹂",
    "曲径通幽处<br>禅房花木深",
    "细雨湿衣看不见<br>闲花落地听无声",
    "一年将尽夜<br>万里未归人",
    "不知何处吹芦管<br>一夜征人尽望乡",
    "烟销日出不见人<br>欸乃一声山水绿",
    "昆山玉碎凤凰叫<br>芙蓉泣露香兰笑",
    "我有迷魂招不得<br>雄鸡一声天下白",
    "鸡声茅店月<br>人迹板桥霜",
    "春水碧于天<br>画船听雨眠",
    "自在飞花轻似梦<br>无边丝雨细如愁",
    "叶上初阳干宿雨<br>水面清圆一一风荷举",
    "二十四桥仍在<br>波心荡冷月无声",
    "黄蜂频扑秋千索<br>有当时纤手香凝",
    "写不成书<br>只寄得相思一点",
    "流光容易把人抛<br>红了樱桃绿了芭蕉",
    "寒波澹澹起<br>白鸟悠悠下",
    "青山一发是中原",
    "夜深千帐灯",
    "赌书消得泼茶香<br>当时只道是寻常",
    "似此星辰非昨夜<br>为谁风露立中宵",
    "一箫一剑平生意<br>负尽狂名十五年",
    "共眠一舸听秋雨<br>小簟轻衾各自寒",
    "我亦飘零久<br>十年来深恩负尽死生师友",
    "残酒忆荆高<br>燕赵悲歌事未消",
    "吹灯窗更明<br>月照一天雪",
    "最是人间留不住<br>朱颜辞镜花辞树",
    "不惜千金买宝刀<br>貂裘换酒也堪豪",
    "休言女子非英物<br>夜夜龙泉壁上鸣",
    "春雨楼头尺八箫<br>何时归看浙江潮",
    "长亭外古道边<br>芳草碧连天",
    "寄意寒星荃不察<br>我以我血荐轩辕",
    "心事浩茫连广宇<br>于无声处听惊雷",
    "曾因酒醉鞭名马<br>生怕情多累美人",
    "一生负气成今日<br>四海无人对夕阳",
    "雄关漫道真如铁<br>而今迈步从头越",
    "轻轻的我走了<br>正如我轻轻的来",
    "我是天空里的一片云<br>偶尔投影在你的波心",
    "撑着油纸伞<br>独自彷徨在悠长又寂寥的雨巷",
    "你站在桥上看风景<br>看风景人在楼上看你",
    "你是一树一树的花开<br>是燕在梁间呢喃",
    "乡愁是一枚小小的邮票<br>我在这头母亲在那头",
    "如何让你遇见我<br>在我最美丽的时刻",
    "我如果爱你<br>绝不像攀援的凌霄花",
    "卑鄙是卑鄙者的通行证<br>高尚是高尚者的墓志铭",
    "黑夜给了我黑色的眼睛<br>我却用它寻找光明",
    "草在结它的种子<br>风在摇它的叶子",
    "从前的日色变得慢<br>车马邮件都慢",
    "目击众神死亡的草原上野花一片<br>远在远方的风比远方更远",
    "我打江南走过<br>那等在季节里的容颜如莲花的开落",
    "为什么我的眼里常含泪水<br>因为我对这土地爱得深沉",
]

def build_waterfall_html():
    divs = []
    for i, text in enumerate(WATERFALL_POEMS):
        left = (i * 1.62) % 95 + 2
        delay = round((i % 20) * 1.15 + (i // 20) * 0.45, 2)
        dur = 15 + (i % 8) * 2
        layer = "layer-near" if i % 3 == 0 else ("layer-mid" if i % 3 == 1 else "layer-far")
        divs.append(
            f'<div class="z-poem {layer}" style="left:{left:.2f}%;animation-delay:{delay}s;animation-duration:{dur}s;">{text}</div>'
        )
    return '<div class="full-bg-poem-container">' + "".join(divs) + '</div>'

# ================= 5. 页面状态 =================
if "page" not in st.session_state:
    st.session_state.page = "home"
if "result_payload" not in st.session_state:
    st.session_state.result_payload = None

# ================= 6. 首页 =================
if st.session_state.page == "home":
    st.markdown(build_waterfall_html(), unsafe_allow_html=True)

    st.markdown('<div class="main-title">诗词意境 AI 识别</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-title">一图一境 · 标签库约束 · 检索真实古近现代诗词</div>', unsafe_allow_html=True)

    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        uploaded_file = st.file_uploader(
            "📸 点此拍照 或 上传照片",
            type=["jpg", "jpeg", "png"],
            label_visibility="visible",
            key="main_uploader"
        )

        if uploaded_file is None:
            model_status = (
                "ChineseCLIP 离线模型已就绪（标签库约束）"
                if CLIP_MODEL is not None
                else "ChineseCLIP 未加载"
            )
            st.markdown(
                '<div class="hint-box">'
                '🖋️ <b>离线具体标签识别</b>：' + model_status + '<br>'
                '📜 <b>双库分离</b>：标签库组合权重 → 文库 1:1 精确匹配<br>'
                '⛰️ <b>60句水墨诗词</b>：古诗词 + 近现代旧体 + 现代新诗'
                '</div>',
                unsafe_allow_html=True
            )

        if uploaded_file is not None:
            with st.spinner("正在标签库约束下离线识别，并检索双库，即将跳转结果页..."):
                image_bytes = uploaded_file.getvalue()
                parsed = offline_model_analyzer(image_bytes)
                carrier = save_to_tag_carrier(parsed)
                combo_info = compute_best_combination(carrier)
                top3 = match_poems_from_library(carrier, combo_info)

                st.session_state.result_payload = {
                    "carrier": carrier,
                    "combo_info": combo_info,
                    "top3": top3,
                    "image_bytes": image_bytes,
                }
                st.session_state.page = "result"
                st.rerun()

    upload_menu_js = """
    <script>
    (function() {
        const doc = window.parent.document;
        let internalClick = false;
        function bindMenu() {
            const uploader = doc.querySelector('[data-testid="stFileUploader"]');
            if (!uploader) return;
            const input = uploader.querySelector('input[type="file"]');
            if (!input) return;
            input.setAttribute('accept', 'image/*');
            let menu = doc.getElementById('wx-upload-menu');
            if (!menu) {
                menu = doc.createElement('div');
                menu.id = 'wx-upload-menu';
                menu.innerHTML =
                    '<div class="wx-mask" id="wx-mask"></div>' +
                    '<div class="wx-sheet">' +
                    '  <div class="wx-opt" id="wx-camera">📷 拍照</div>' +
                    '  <div class="wx-opt" id="wx-album">🖼️ 上传照片</div>' +
                    '  <div class="wx-cancel" id="wx-cancel">取消</div>' +
                    '</div>';
                const style = doc.createElement('style');
                style.innerHTML =
                    '#wx-upload-menu{display:none;position:fixed;inset:0;z-index:2147483647;font-family:sans-serif;}' +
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
                    e.stopPropagation(); hide();
                    input.setAttribute('accept', 'image/*');
                    input.setAttribute('capture', 'environment');
                    internalClick = true; input.click();
                });
                doc.getElementById('wx-album').addEventListener('click', function(e) {
                    e.stopPropagation(); hide();
                    input.setAttribute('accept', 'image/*');
                    input.removeAttribute('capture');
                    internalClick = true; input.click();
                });
            }
            const dropzone = uploader.querySelector('[data-testid="stFileUploaderDropzone"]') || uploader;
            if (dropzone.dataset.wxBound !== '1') {
                dropzone.dataset.wxBound = '1';
                dropzone.addEventListener('click', function(e) {
                    if (internalClick) { internalClick = false; return; }
                    e.preventDefault(); e.stopImmediatePropagation();
                    const m = doc.getElementById('wx-upload-menu');
                    if (m) m.style.display = 'block';
                }, true);
            }
        }
        setInterval(bindMenu, 500);
    })();
    </script>
    """
    components.html(upload_menu_js, height=0, scrolling=False)

# ================= 7. 第二页：水墨错落结果页 =================
elif st.session_state.page == "result":
    payload = st.session_state.result_payload
    if not payload:
        st.session_state.page = "home"
        st.rerun()

    carrier = payload["carrier"]
    top3 = payload["top3"]

    top_c1, top_c2, top_c3 = st.columns([1, 2, 1])
    with top_c2:
        if st.button("← 返回首页 / 重新拍照", use_container_width=True, key="back_home"):
            st.session_state.page = "home"
            st.session_state.result_payload = None
            st.rerun()

        st.markdown(
            '<div class="result-header">'
            '<div class="result-title">墨韵诗境 · 匹配结果</div>'
            '<div class="result-tags">标签库约束识别标签：' + "、".join(carrier.get("raw_tags", [])) + '</div>'
            '</div>',
            unsafe_allow_html=True
        )

    if not top3:
        st.warning("没有匹配到诗词：标签库约束下未命中具体标签，或文库中没有对应标签的诗。")
    else:
        for i, res in enumerate(top3):
            p = res["poem"]
            title_clean = p["title"].strip("《》").strip()
            author_clean = p["author"].strip() or "佚名"
            era_clean = p["era"].strip() or "古"
            content_clean = clean_poem_content(p["content"])

            segments = [s for s in re.split(r"[，。！？；、\s]+", content_clean) if s]
            if not segments:
                segments = [content_clean]

            cols_html = []
            for idx, seg in enumerate(segments):
                stagger_class = "stagger-a" if idx % 2 == 0 else "stagger-b"
                contrast_class = "ink-black" if idx % 2 == 0 else "ink-white-outline"
                cols_html.append(
                    f'<div class="stagger-verse-col {stagger_class} {contrast_class}">{seg}</div>'
                )
            verses_html = "".join(cols_html)

            era_author = f"{era_clean} · {author_clean}"

            card_html = (
                '<div class="result-page-wrap">'
                '  <div class="ink-result-card">'
                '    <div class="card-top-meta">'
                '      <span class="top-badge">Top ' + str(i + 1) + '</span>'
                '      <span class="era-author">' + era_author + '</span>'
                '      <span class="poem-title-ink">' + title_clean + '</span>'
                '    </div>'
                '    <div class="card-divider"></div>'
                '    <div class="verses-stage">' + verses_html + '</div>'
                '    <div class="card-footer-meta">'
                '      <div class="author-vertical">' + author_clean + '</div>'
                '      <div class="ink-seal">窗</div>'
                '    </div>'
                '  </div>'
                '  <div class="result-reason">匹配理由：' + res["reason"] + '（得分：' + str(res["score"]) + '）</div>'
                '</div>'
            )
            st.markdown(card_html, unsafe_allow_html=True)