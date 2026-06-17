import streamlit as st
from pptx import Presentation
import re
from collections import Counter
import io

# ==========================================
# 1. 页面基本配置与赛博霓虹紫 CSS 样式注入
# ==========================================
st.set_page_config(
    page_title="AetherRecall | 幻境记忆看板",
    layout="wide",
    page_icon="🔮",
    initial_sidebar_state="expanded"
)

# 深度定制的赛博朋克极奢暗紫样式表（彻底解决顶部空白、空容器与穿帮方框问题）
st.markdown("""
<style>
    /* 引入高端 Google 宇宙科技感字体 */
    @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@300;400;600;700;800&family=Noto+Sans+SC:wght@300;400;700&display=swap');

    /* 核心保驾护航：彻底隐藏 Streamlit 默认的垃圾顶部空白栏、菜单与页脚 */
    #MainMenu {visibility: hidden;}
    header {visibility: hidden;}
    footer {visibility: hidden;}

    /* 终极绝杀顶部大空白：隐藏 Streamlit 官方自带的 Header 占位容器 */
    [data-testid="stHeader"] {
        display: none !important;
        height: 0px !important;
    }

    /* 强力大绝招：利用 :has 选择器彻底消灭只用于注入 CSS 的空 Markdown 容器空间 */
    .element-container:has(style) {
        display: none !important;
        height: 0px !important;
        margin: 0px !important;
        padding: 0px !important;
    }

    /* 将主区块容器的顶部内边距与外边距彻底清零，完美贴顶 */
    .main .block-container {
        padding-top: 0rem !important;
        margin-top: -50px !important; /* 加大负边距以绝对贴顶，消除大空格 */
        padding-bottom: 2rem !important;
    }

    /* 极致星空背景：整页采用炫酷的深渊星河放射性光晕 */
    .stApp {
        background: radial-gradient(circle at 50% 35%, #180530 0%, #03000a 80%) !important;
        color: #f3f0ff !important;
    }

    html, body {
        font-family: 'Space Grotesk', 'Noto Sans SC', sans-serif;
        background-color: #03000a;
    }

    /* 1. 欢迎页极奢排版 */
    .welcome-container {
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        padding: 40px 20px 10px 20px;
        text-align: center;
        margin: 0 auto;
        max-width: 1100px;
    }

    /* 极致奢华霸气霓虹流光大标题 - AetherRecall 终极至尊版 */
    .neon-title {
        background: linear-gradient(135deg, #f472b6 0%, #bc34fa 50%, #4f46e5 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        font-size: 7.5rem !important; /* 终极暴力放大，极具视觉统治力与震撼感 */
        font-weight: 800;
        letter-spacing: -4px;
        margin-bottom: 5px;
        line-height: 1.05;
        /* 重磅强化流光自发光阴影效果 */
        text-shadow: 0 0 30px rgba(188, 52, 250, 0.6), 0 0 60px rgba(188, 52, 250, 0.3);
        filter: drop-shadow(0 0 35px rgba(188, 52, 250, 0.7));
        animation: pulse 3s infinite alternate;
    }

    .neon-subtitle {
        color: #d8b4fe;
        font-size: 1.45rem;
        font-weight: 300;
        margin-bottom: 60px;
        letter-spacing: 5px;
        text-transform: uppercase;
        text-shadow: 0 0 10px rgba(216, 180, 254, 0.3);
    }

    /* 紫色霓虹发光卡片 (磨砂玻璃质感) */
    .purple-card {
        background: rgba(12, 5, 24, 0.75);
        border: 1px solid rgba(188, 52, 250, 0.25);
        border-radius: 20px;
        padding: 30px;
        box-shadow: 0 8px 32px 0 rgba(188, 52, 250, 0.1), inset 0 0 15px rgba(188, 52, 250, 0.05);
        backdrop-filter: blur(12px);
        margin-bottom: 25px;
        transition: all 0.4s cubic-bezier(0.16, 1, 0.3, 1);
    }
    .purple-card:hover {
        transform: translateY(-4px);
        border-color: rgba(217, 70, 239, 0.5);
        box-shadow: 0 12px 40px 0 rgba(188, 52, 250, 0.3);
    }

    /* 特色功能卡片布局 */
    .feature-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
        gap: 30px;
        width: 100%;
        max-width: 1050px;
        margin-bottom: 20px;
    }

    .feature-item {
        background: rgba(18, 7, 36, 0.5);
        border: 1px solid rgba(188, 52, 250, 0.15);
        border-radius: 18px;
        padding: 28px;
        text-align: left;
        transition: all 0.3s ease;
        backdrop-filter: blur(8px);
    }
    .feature-item:hover {
        border-color: rgba(217, 70, 239, 0.4);
        background: rgba(25, 10, 51, 0.6);
        box-shadow: 0 0 25px rgba(188, 52, 250, 0.2);
    }
    .feature-item h4 {
        color: #f5f3ff;
        margin-top: 0;
        font-size: 1.25rem;
        display: flex;
        align-items: center;
        gap: 10px;
    }
    .feature-item p {
        color: #c084fc;
        font-size: 0.95rem;
        line-height: 1.6;
        margin-bottom: 0;
    }

    /* 顶部数据大盘指标卡 */
    .purple-metric {
        background: linear-gradient(135deg, rgba(88, 28, 135, 0.2) 0%, rgba(35, 10, 80, 0.2) 100%);
        border: 1px solid rgba(188, 52, 250, 0.35);
        border-radius: 16px;
        padding: 20px;
        text-align: center;
        box-shadow: 0 4px 20px rgba(188, 52, 250, 0.1);
        transition: all 0.3s ease;
    }
    .purple-metric:hover {
        border-color: rgba(217, 70, 239, 0.5);
        box-shadow: 0 8px 25px rgba(217, 70, 239, 0.2);
    }

    /* 拟物态 Anki 记忆卡片（极奢暗夜紫） */
    .flashcard-purple {
        background: linear-gradient(145deg, #120726, #070114);
        border-left: 6px solid #bc34fa;
        border-radius: 18px;
        padding: 35px;
        box-shadow: 0 15px 35px rgba(0,0,0,0.5);
        min-height: 220px;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        margin-bottom: 25px;
        border-top: 1px solid rgba(188, 52, 250, 0.2);
        border-right: 1px solid rgba(188, 52, 250, 0.2);
    }

    /* 全局重设 Streamlit 按钮样式为发光紫色 */
    div.stButton > button {
        background: linear-gradient(135deg, #bc34fa 0%, #d946ef 100%) !important;
        color: #ffffff !important;
        border: none !important;
        padding: 14px 35px !important;
        border-radius: 14px !important;
        font-weight: 700 !important;
        font-size: 1.05rem !important;
        letter-spacing: 1px !important;
        transition: all 0.3s cubic-bezier(0.175, 0.885, 0.32, 1.275) !important;
        box-shadow: 0 0 25px rgba(188, 52, 250, 0.45) !important;
    }
    div.stButton > button:hover {
        transform: scale(1.05) translateY(-2px) !important;
        box-shadow: 0 0 35px rgba(217, 70, 239, 0.8) !important;
    }
    div.stButton > button:active {
        transform: scale(0.97) !important;
    }

    /* 侧边栏及上传控件美化 */
    [data-testid="stFileUploader"] {
        background: rgba(12, 5, 24, 0.6) !important;
        border: 2px dashed rgba(188, 52, 250, 0.35) !important;
        border-radius: 16px !important;
        padding: 24px !important;
    }

    /* 输入框紫光呼吸边缘效果 */
    input {
        background-color: #0c041a !important;
        color: #f3f0ff !important;
        border: 1px solid rgba(188, 52, 250, 0.3) !important;
        border-radius: 12px !important;
        transition: all 0.3s !important;
        padding: 10px 14px !important;
    }
    input:focus {
        border-color: #d946ef !important;
        box-shadow: 0 0 15px rgba(217, 70, 239, 0.6) !important;
    }

    @keyframes pulse {
        from { filter: drop-shadow(0 0 15px rgba(188, 52, 250, 0.4)); }
        to { filter: drop-shadow(0 0 30px rgba(217, 70, 239, 0.7)); }
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# 2. 初始化全局状态 (Session State)
# ==========================================
if 'started' not in st.session_state:
    st.session_state.started = False  # 标志是否点击了开始按钮
if 'score' not in st.session_state:
    st.session_state.score = 0
if 'answered_questions' not in st.session_state:
    st.session_state.answered_questions = set()
if 'current_flashcard_index' not in st.session_state:
    st.session_state.current_flashcard_index = 0
if 'show_answer' not in st.session_state:
    st.session_state.show_answer = False


# ==========================================
# 3. PPT解析算法 (Core Parser Logic)
# ==========================================
def parse_ppt(uploaded_file):
    """提取 PPT 课件内容，自动抓取标题与粗体关键考点"""
    prs = Presentation(uploaded_file)
    slides_data = []
    all_text = ""

    for slide_num, slide in enumerate(prs.slides, start=1):
        slide_text = ""
        bold_words = []
        headings = []

        for shape in slide.shapes:
            if hasattr(shape, "text_frame") and shape.text_frame:
                # 识别当前页面大标题
                if shape == slide.shapes[0] and len(shape.text_frame.text.strip()) > 0:
                    headings.append(shape.text_frame.text.strip())

                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        text = run.text.strip()
                        slide_text += run.text
                        # 核心特征探测：抓住粗体文字
                        if run.font.bold and len(text) > 1 and not text.isdigit():
                            bold_words.append(text)

        all_text += slide_text + " "

        if len(slide_text.strip()) > 10:
            slides_data.append({
                "slide_num": slide_num,
                "title": headings[0] if headings else f"Slide {slide_num}",
                "full_text": slide_text.strip(),
                "bold_words": list(set(bold_words))
            })

    # 计算课件超高频中文字
    words = re.findall(r'[\u4e00-\u9fa5]{2,6}', all_text)
    if words:
        common_tags = [item[0] for item in Counter(words).most_common(6)]
    else:
        common_tags = ["概念", "考点", "重点"]

    return slides_data, common_tags


# ==========================================
# 4. 欢迎页与工作台路由渲染 (App Router)
# ==========================================

# --- [A] 极奢星空霓虹紫欢迎页 ---
if not st.session_state.started:
    # 终极合并：将所有欢迎页的内容与卡片，完全封印在单次 markdown 解析中，绝不留任何渲染大方框
    st.markdown("""
    <div class="welcome-container">
        <h1 class="neon-title">AetherRecall</h1>
        <p class="neon-subtitle">Hyper-Visual Active Recall Core</p>
        <div class="feature-grid">
            <div class="feature-item">
                <h4>🔮 智能考点解析</h4>
                <p>基于本地语义静态解析算法，自动提炼课件中被强调、加粗修饰的硬核考点，绝对保证本地隐私安全。</p>
            </div>
            <div class="feature-item">
                <h4>📝 闯关式自测系统</h4>
                <p>将课件知识化作填空题，考前自评，每次正确作答都能为你的账户累积经验积分，激发满分动力。</p>
            </div>
            <div class="feature-item">
                <h4>🎴 拟物记忆卡 (Anki)</h4>
                <p>精心打造的星空夜幕暗紫 Anki 记忆翻牌，通过主动回想机制在脑海中迅速构建起强大的课程框架。</p>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # 欢迎页开启之旅按钮（单独居中布局，完美与上方星空大底色融合）
    col1, col2, col3 = st.columns([1.5, 1, 1.5])
    with col2:
        if st.button("🚀 启动复习引擎", use_container_width=True):
            st.session_state.started = True
            st.rerun()

# --- [B] 复习中心工作台 ---
else:
    # 侧边栏设置
    with st.sidebar:
        st.markdown("<h2 style='color:#c084fc; text-align:center;'>🔮 核心控制台</h2>", unsafe_allow_html=True)
        uploaded_file = st.file_uploader("📥 第一步：上传要复习的 PPT (.pptx)", type=["pptx"])

        st.markdown("---")
        st.markdown("### 🏆 答题狂魔勋章")
        st.metric(label="当前复习经验 (XP)", value=f"{st.session_state.score} Pt")

        if st.button("🔄 重置状态 & 返回主页"):
            st.session_state.score = 0
            st.session_state.answered_questions = set()
            st.session_state.current_flashcard_index = 0
            st.session_state.show_answer = False
            st.session_state.started = False  # 回退到欢迎页
            st.rerun()

        st.markdown("---")
        st.caption("AetherRecall Enterprise Edition. 100% 隐私安全防护。")

    # 主看板展示区
    if not uploaded_file:
        st.markdown("""
        <div class="purple-card" style="text-align: center; padding: 60px 20px; margin-top: 40px;">
            <h3 style="color:#f3f0ff;">📥 请导入你的期末课件</h3>
            <p style="color:#c084fc; max-width: 500px; margin: 15px auto 0 auto; font-size: 1rem; font-weight: 300;">
                请在左侧控制台拖入你要攻克复习的课件。上传完成后，华丽的霓虹数据大屏和三大刷题自测模块将自动呈现在这里。
            </p>
        </div>
        """, unsafe_allow_html=True)
    else:
        # 解析数据
        slides_data, common_tags = parse_ppt(uploaded_file)
        total_slides = len(slides_data)

        # 顶部绚丽紫色数据看板
        st.markdown("<h3 style='color:#f5f3ff;'>📊 课件超维特征大屏</h3>", unsafe_allow_html=True)
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.markdown(
                f'<div class="purple-metric">🗂️ <b>分析页面数</b><br><span style="font-size:2rem;color:#f472b6;font-weight:800;">{total_slides} Page</span></div>',
                unsafe_allow_html=True)
        with col2:
            st.markdown(
                f'<div class="purple-metric">⏱️ <b>黄金背诵时间</b><br><span style="font-size:2rem;color:#c084fc;font-weight:800;">{total_slides * 3} Min</span></div>',
                unsafe_allow_html=True)
        with col3:
            total_concepts = sum(len(s['bold_words']) for s in slides_data)
            st.markdown(
                f'<div class="purple-metric">🏷️ <b>重难点密度</b><br><span style="font-size:2rem;color:#818cf8;font-weight:800;">{total_concepts} Key</span></div>',
                unsafe_allow_html=True)
        with col4:
            st.markdown(
                f'<div class="purple-metric">🔥 <b>全课最高频词</b><br><span style="font-size:1.15rem;color:#38bdf8;font-weight:800;line-height:2.4;">{" | ".join(common_tags[:2])}</span></div>',
                unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # 核心交互页签 (Tabs)
        tab1, tab2, tab3 = st.tabs(["📝 考点填空闯关", "🎴 极客记忆卡 (Anki)", "📋 自测大纲与导出"])

        # --- Tab 1: 填空刷题 ---
        with tab1:
            st.markdown("<h3 style='color:#f5f3ff;'>🎯 核心概念挖空特训</h3>", unsafe_allow_html=True)
            st.write("根据幻灯片的上下文语境还原缺失的核心词汇。每战胜一道关卡，都将斩获 10 点 XP 的荣誉奖章！")

            quiz_count = 0
            for idx, slide in enumerate(slides_data):
                if slide['bold_words'] and len(slide['full_text']) > 35:
                    quiz_count += 1

                    original_text = slide['full_text']
                    target_word = slide['bold_words'][0]  # 使用解析出的第一个重点加粗词做空
                    masked_text = original_text.replace(target_word, " 🟣 [ 🔍 核心考点在此被隐藏 ] 🟣 ")

                    st.markdown(f"""
                    <div class="purple-card">
                        <span style="background-color:rgba(188,52,250,0.15); color:#f3f0ff; padding:5px 12px; border-radius:6px; font-size:0.8rem; font-weight:700; border:1px solid rgba(188,52,250,0.3)">
                            第 {slide['slide_num']} 页 · {slide['title']}
                        </span>
                        <p style="margin-top:18px; font-size:1.15rem; line-height:1.75; color:#f3f0ff; font-weight:300;">{masked_text}</p>
                    </div>
                    """, unsafe_allow_html=True)

                    # 用户交互区域
                    unique_key = f"quiz_{slide['slide_num']}_{idx}"
                    user_ans = st.text_input("✍️ 考点还原：在下方空格内键举你的答案", key=unique_key)

                    ans_col1, ans_col2 = st.columns([1.5, 6])
                    with ans_col1:
                        submit_btn = st.button("提交验证", key=f"btn_{unique_key}")

                    if submit_btn:
                        if unique_key not in st.session_state.answered_questions:
                            if user_ans.strip() == target_word.strip():
                                st.success(f"🎉 盲答正确！核心考点果然是【{target_word}】，恭喜你斩获 10 Pt 经验值！")
                                st.session_state.score += 10
                                st.session_state.answered_questions.add(unique_key)
                                st.rerun()
                            else:
                                st.error(f"❌ 好像有些偏差，再复习一下吧！标准答案是: **{target_word}**")
                        else:
                            st.info("💡 该题你已顺利完成自测，无法重复刷取积分值哦。")
                    st.markdown("<br>", unsafe_allow_html=True)

            if quiz_count == 0:
                st.warning("🧐 警告：该 PPT 课件中不含有任何被加粗重点修饰的短语。请换一份排版较为丰富的课件。")

        # --- Tab 2: 极客 Anki 卡片 ---
        with tab2:
            st.markdown("<h3 style='color:#f5f3ff;'>🎴 暗夜霓虹 Anki 卡组模拟器</h3>", unsafe_allow_html=True)

            flashcard_slides = [s for s in slides_data if s['bold_words']]
            if flashcard_slides:
                total_cards = len(flashcard_slides)
                current_idx = st.session_state.current_flashcard_index % total_cards
                current_slide = flashcard_slides[current_idx]

                # 双面记忆卡片的正面
                st.markdown(f"""
                <div class="flashcard-purple">
                    <div>
                        <span style="color:#d946ef; font-size:0.85rem; font-weight:700; letter-spacing:1.5px;">ACTIVE RECALL · CARD {current_idx + 1}/{total_cards}</span>
                        <h3 style="margin:12px 0; color:#f5f3ff; font-weight:600;">{current_slide['title']}</h3>
                        <p style="font-size:1.15rem; line-height:1.75; color:#c084fc; font-weight:300;">
                            {current_slide['full_text'].replace(current_slide['bold_words'][0], ' ❓ [ 翻开背面查看隐藏核心 ] ❓ ')}
                        </p>
                    </div>
                </div>
                """, unsafe_allow_html=True)

                # 展现答案区
                if st.session_state.show_answer:
                    st.markdown(f"""
                    <div style="background: rgba(217, 70, 239, 0.15); border: 1px solid rgba(217, 70, 239, 0.5); border-radius:12px; padding:20px; margin-bottom:25px; box-shadow: 0 0 25px rgba(217,70,239,0.25);">
                        <span style="color:#f3f0ff; font-weight:700; font-size:1.1rem;">🌟 暗夜隐藏极客考点：</span>
                        <span style="background-color:#d946ef; color:#ffffff; font-size:1.20rem; font-weight:800; padding:3px 14px; border-radius:6px; margin-left:10px;">
                            {", ".join(current_slide['bold_words'])}
                        </span>
                    </div>
                    """, unsafe_allow_html=True)

                # 交互卡片控制按钮栏
                ctrl_col1, ctrl_col2, ctrl_col3 = st.columns([2.5, 2.5, 4])
                with ctrl_col1:
                    if st.button("👁️ 翻转卡片 / 显现答案"):
                        st.session_state.show_answer = not st.session_state.show_answer
                        st.rerun()
                with ctrl_col2:
                    if st.button("➡️ 切换下一张卡牌"):
                        st.session_state.current_flashcard_index = (
                                                                               st.session_state.current_flashcard_index + 1) % total_cards
                        st.session_state.show_answer = False
                        st.rerun()
            else:
                st.warning("⚠️ 该课件无重点加粗修饰，无法转化为 Anki 记忆卡组。")

        # --- Tab 3: 复习大纲与导出 ---
        with tab3:
            st.markdown("<h3 style='color:#f5f3ff;'>📋 智能归纳课程大纲</h3>", unsafe_allow_html=True)
            st.write("系统为你过滤掉幻灯片的无用修饰词，整理出一份极其纯净、高度结构化的必背复习大纲：")

            # Markdown 字符串编译
            markdown_content = f"# 📚 期末通关复习讲义\n\n> 绑定课件: {uploaded_file.name}\n\n"

            for slide in slides_data:
                st.markdown(f"""
                <div class="purple-card">
                    <h4 style="color:#d946ef; margin-bottom:12px;">📌 Slide {slide['slide_num']}: {slide['title']}</h4>
                    <p style="font-size:0.95rem; line-height:1.65; color:#e2e8f0; font-weight:300;">{slide['full_text']}</p>
                    <div style="margin-top:15px; border-top:1px solid rgba(188,52,250,0.15); padding-top:12px;">
                        <span style="font-weight:700; color:#c084fc; font-size:0.9rem;">🎯 本页考点重点：</span>
                        {"、".join([f"<b style='color:#d946ef;'>{w}</b>" for w in slide['bold_words']]) if slide['bold_words'] else "<span style='color:#a855f7;'><i>暂无高维特征考点</i></span>"}
                    </div>
                </div>
                """, unsafe_allow_html=True)

                markdown_content += f"## Slide {slide['slide_num']}: {slide['title']}\n"
                markdown_content += f"- **正文大纲:** {slide['full_text']}\n"
                if slide['bold_words']:
                    markdown_content += f"- **🎯 必背考点:** {', '.join(slide['bold_words'])}\n"
                markdown_content += "\n---\n\n"

            st.markdown("---")
            markdown_bytes = io.BytesIO(markdown_content.encode('utf-8'))
            st.download_button(
                label="💾 导出极奢 Markdown 复习大纲",
                data=markdown_bytes,
                file_name=f"【期末必过】{uploaded_file.name.split('.')[0]}_复习大纲.md",
                mime="text/markdown"
            )