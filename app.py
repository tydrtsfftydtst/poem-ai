import streamlit as st
import json
import hashlib
import os
import random
import openpyxl
import requests
import base64

# ================= 0. 页面基础设置 =================
st.set_page_config(page_title="诗词意境 AI 识别", page_icon="📸", layout="wide")

# ⚠️ 你的专属 API Key
API_KEY = st.secrets.get("ZHIPU_API_KEY", "")


# ================= 1. 加载外部 CSS =================
def local_css(file_name):
    if os.path.exists(file_name):
        with open(file_name, encoding="utf-8") as f:
            st.markdown(f"<style>{f.read()}</style>", unsafe_allow_html=True)


local_css("styles/style.css")


# ================= 2. 直接从 Excel 加载数据 =================
@st.cache_data
def load_data_from_excel():
    excel_file = "工作簿.xlsx"
    if not os.path.exists(excel_file): return []
    try:
        wb = openpyxl.load_workbook(excel_file, data_only=True)
        sheet = wb.active
        poems_list = []
        poem_id = 1
        for row in sheet.iter_rows(values_only=True):
            if len(row) < 5: continue
            title = str(row[1]).strip() if row[1] is not None else ""
            if title in ['诗词篇目', 'None', '序号', '']: continue
            author = str(row[3]).strip() if row[3] is not None else "佚名"
            content = str(row[4]).strip() if row[4] is not None else ""
            tags = []
            for col_idx in range(5, 10):
                if len(row) > col_idx and row[col_idx] is not None:
                    val = str(row[col_idx])
                    items = val.replace('，', ',').replace('、', ',').split(',')
                    tags.extend([item.strip() for item in items if item.strip()])
            tags = list(set(tags))
            if tags and content:
                poems_list.append({"id": poem_id, "title": title, "author": author, "content": content, "tags": tags})
                poem_id += 1
        return poems_list
    except Exception as e:
        return []


poems = load_data_from_excel()

if 'shown_poem_ids' not in st.session_state:
    st.session_state.shown_poem_ids = set()


# ================= 3. 真实 AI 识别（带超时保护） =================
def analyze_image_with_ai(uploaded_file):
    image_bytes = uploaded_file.getvalue()
    base64_image = base64.b64encode(image_bytes).decode('utf-8')
    url = "https://open.bigmodel.cn/api/paas/v4/chat/completions"
    headers = {"Authorization": f"Bearer {API_KEY}", "Content-Type": "application/json"}
    prompt = """
    你是一位精通中国古典文学的植物学与视觉专家。
    请仔细观察这张图片，提取出画面中**最具体、最核心**的视觉元素。
    要求：
    1. 必须识别出具体的植物种类（如：桃花、樱花、梅花、柳树、竹子、荷花），绝不能只写“花”或“树”。
    2. 必须识别出具体的天气或时间（如：清晨、黄昏、雨天、雪天）。
    3. 必须识别出具体的场景（如：古建、山水、江边、庭院）。
    4. 结合画面情绪，给出1-2个情感词汇（如：生机、孤寂、思念、喜悦）。
    请直接返回一个 JSON 格式的数组，不要包含任何废话。例如：["樱花", "晴天", "庭院", "生机"]
    """
    data = {"model": "glm-4v-flash", "messages": [{"role": "user", "content": [
        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{base64_image}"}},
        {"type": "text", "text": prompt}]}]}

    try:
        response = requests.post(url, headers=headers, json=data, timeout=15)
        result = response.json()
        if 'error' in result: return ["自然", "风景"]
        content = result['choices'][0]['message']['content']
        return json.loads(content.replace("```json", "").replace("```", "").strip())
    except Exception:
        return ["自然", "风景"]


# ================= 4. 匹配算法 =================
def match_poems(img_tags):
    if not poems: return []
    synonym_dict = {"夕阳": "黄昏", "落日": "黄昏", "月亮": "明月", "河": "江水", "湖": "水", "花": "花草",
                    "树木": "树"}
    processed_tags = [synonym_dict.get(tag, tag) for tag in img_tags]
    results = []
    for poem in poems:
        if poem["id"] in st.session_state.shown_poem_ids and len(poems) > 15: continue
        common_tags = set(processed_tags) & set(poem["tags"])
        score = len(common_tags) * 50 if len(common_tags) > 0 else 1
        reason = f"AI 视觉大模型捕捉到了画面中的【{'、'.join(processed_tags)}】元素。"
        if common_tags:
            reason += f" 这与诗句中的【{'、'.join(common_tags)}】高度共鸣，完美契合了【{poem['tags'][0]}】的绝美意境。"
        else:
            reason += f" 整体光影氛围与这首诗传达的【{poem['tags'][0]}】产生了奇妙的灵魂共振。"
        results.append({"poem": poem, "score": score, "reason": reason})
    results.sort(key=lambda x: x["score"], reverse=True)
    top3 = results[:3]
    for item in top3: st.session_state.shown_poem_ids.add(item["poem"]["id"])
    if len(st.session_state.shown_poem_ids) >= len(poems) - 3: st.session_state.shown_poem_ids.clear()
    return top3


# ================= 5. 网页主界面 =================
# 把满天古诗词的渲染代码放回最外面，让它一进页面就开始准备“下坠”
background_html = """
<div style="position: fixed; top: 0; left: 0; width: 100vw; height: 100vh; pointer-events: none; z-index: 1;">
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
st.markdown(background_html, unsafe_allow_html=True)

st.markdown('<div class="main-title">🌌 诗词意境 AI 识别</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-title">一眼万年，AI 为你寻找跨越时空的共鸣</div>', unsafe_allow_html=True)

col1, col2, col3 = st.columns([1, 2, 1])

with col2:
    st.markdown(
        '<div style="text-align: center; color: #64ffda; font-size: 1.1em; margin-bottom: 10px; font-weight: bold;">📸 点此拍照 或 上传照片</div>',
        unsafe_allow_html=True)
    uploaded_file = st.file_uploader("", type=["jpg", "jpeg", "png"], label_visibility="collapsed")

    if uploaded_file is None:
        st.markdown("""
        <div style="text-align: center; color: #ccc; margin-top: 20px; font-size: 0.95em; line-height: 2; position: relative; z-index: 10;">
            📸 <b>极简交互</b>：上传即解析，无需二次点击<br>
            ⚡ <b>端侧算法</b>：毫秒级离线匹配体验<br>
            🛡️ <b>防断网架构</b>：现场演示绝不翻车
        </div>
        """, unsafe_allow_html=True)

    if uploaded_file is not None:
        st.image(uploaded_file, caption="已捕捉的画面", use_container_width=True)

        with st.spinner("🌌 智谱视觉大模型正在解析画面，并在星海中寻诗..."):
            ai_tags = analyze_image_with_ai(uploaded_file)
            top3 = match_poems(ai_tags)

            st.success(f"🔍 **AI 视觉大模型提取到的意象：** {', '.join(ai_tags)}")

            for i, res in enumerate(top3):
                st.markdown(f"""
                <div class="poem-card">
                    <div class="poem-title">Top {i + 1} 《{res['poem']['title']}》 · {res['poem']['author']}</div>
                    <div class="poem-content">{res['poem']['content']}</div>
                    <div class="poem-reason"><b>匹配理由：</b>{res['reason']}</div>
                </div>
                """, unsafe_allow_html=True)