import streamlit as st
import time
import random
import pandas as pd
import json
import requests
from streamlit_lottie import st_lottie
import plotly.graph_objects as go
import datetime

# ==========================================
# 🎨 Configuration & Assets
# ==========================================

st.set_page_config(
    page_title="AI Talent Agent | 职场黑客助手",
    page_icon="🧬",
    layout="wide",
    initial_sidebar_state="expanded"
)

# PWA Configuration (Add to Home Screen)
st.markdown("""
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=0">
""", unsafe_allow_html=True)

# Custom CSS for "Clean/Modern" look with subtle Cyber accents
st.markdown("""
<style>
    /* Global Font */
    @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+SC:wght@400;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Noto Sans SC', sans-serif;
    }

    /* Cards/Containers */
    .stCard {
        background-color: #f0f2f6;
        border-radius: 10px;
        padding: 20px;
        box-shadow: 0 4px 6px rgba(0,0,0,0.1);
    }
    
    /* Metrics */
    div[data-testid="stMetricValue"] {
        font-weight: bold;
    }
    
    /* Headers */
    h1, h2, h3 {
        color: #1E1E1E;
    }
    
    /* Buttons */
    .stButton>button {
        border-radius: 5px;
        font-weight: bold;
    }
    
    /* Custom Container */
    .feature-box {
        border: 1px solid #e0e0e0;
        border-radius: 8px;
        padding: 15px;
        margin-bottom: 10px;
        background: white;
    }
    
    /* Status Bar in Sidebar */
    .status-bar {
        padding: 10px;
        background: #f8f9fa;
        border-radius: 5px;
        margin-bottom: 10px;
        border-left: 5px solid #FF0055;
    }
</style>
""", unsafe_allow_html=True)

# Lottie Loader
def load_lottieurl(url: str):
    try:
        r = requests.get(url)
        if r.status_code != 200: return None
        return r.json()
    except: return None

# Load Assets
lottie_robot = load_lottieurl("https://lottie.host/0a8c2f88-444c-47a3-834c-6f81523450f3/2d22a5c4-7c39-4d3e-9538-40336214050d.json")

# ==========================================
# 🧠 Gamification & State
# ==========================================
if 'xp' not in st.session_state: st.session_state.xp = 0
if 'level' not in st.session_state: st.session_state.level = 1
if 'sanity' not in st.session_state: st.session_state.sanity = 80  # Max 100
if 'gold' not in st.session_state: st.session_state.gold = 100

def change_sanity(amount):
    st.session_state.sanity = max(0, min(100, st.session_state.sanity + amount))
    if amount < 0:
        st.toast(f"📉 SAN值下降 {amount}!", icon="😵")
    else:
        st.toast(f"💊 SAN值恢复 +{amount}", icon="💖")

def get_level_title(level):
    titles = {1: "职场小白", 2: "老油条", 3: "摸鱼王", 4: "反卷斗士", 5: "赛博神仙"}
    return titles.get(level, "未知生物")

# ==========================================
# 🧠 Logic Functions
# ==========================================

def get_toxic_soup():
    soups = [
        "成人的世界没有容易二字，除了容易发胖。",
        "虽然你今天很累，但也没赚到钱啊。",
        "努力不一定成功，但不努力一定很舒服。",
        "比你优秀的人还在努力，那你努力还有什么用？",
        "老板的饼画得再大，也填不饱你加班的胃。",
        "只要你肯吃苦，就有吃不完的苦。"
    ]
    return random.choice(soups)

def analyze_resume_morgue(text):
    """Resume Morgue Logic"""
    causes = [
        "死因：废话过多，HR 阅读时窒息而亡。",
        "死因：关键词缺失，被 ATS 系统当场击毙。",
        "死因：排版混乱，引发面试官密集恐惧症。",
        "死因：技能描述过于虚假，被测谎仪引爆。"
    ]
    score = random.randint(0, 60)
    return score, random.choice(causes)

def analyze_jd_bullshit(text):
    """JD Bullshit Detector"""
    flags = []
    score = 0
    if "抗压能力" in text:
        flags.append("⚠️ **抗压能力强** = 加班到死")
        score += 20
    if "扁平化" in text:
        flags.append("⚠️ **扁平化管理** = 老板直接骂你")
        score += 15
    if "弹性" in text:
        flags.append("⚠️ **弹性工作** = 只有下班弹性")
        score += 15
    if "期权" in text:
        flags.append("⚠️ **期权激励** = 画饼充饥")
        score += 30
    
    return min(100, score), flags

# ==========================================
# 🎨 UI Layout
# ==========================================

# Sidebar
with st.sidebar:
    st.title("AI Talent Agent")
    st.caption("v2.0.1 Enterprise Edition")
    
    # Status Bar
    st.markdown(f"""
    <div class="status-bar">
        <b>👤 {get_level_title(st.session_state.level)} (Lv.{st.session_state.level})</b><br>
        💰 金币: {st.session_state.gold} | 🧠 理智: {st.session_state.sanity}%
    </div>
    """, unsafe_allow_html=True)
    st.progress(st.session_state.sanity / 100)
    
    if st.button("☕ 摸鱼喝咖啡 (+Sanity)", key="btn_coffee"):
        change_sanity(10)
        st.session_state.gold += 5
        st.toast("摸鱼成功！金币+5")
    
    st.divider()
    
    mode = st.radio("功能模块 (Modules)", [
        "🔥 病毒传播 (Viral)",
        "🚀 核心功能 (Core)",
        "🛡️ 反画饼工具箱 (Anti-Pie)",
        "💎 氪金变强 (VIP)"
    ])
    
    st.divider()
    if lottie_robot:
        st_lottie(lottie_robot, height=150, key="sidebar_anim")

# ==========================================
# 🔥 Mode 0: Viral
# ==========================================
if mode == "🔥 病毒传播 (Viral)":
    st.header("🔥 病毒式传播模块")
    tab1, tab2, tab3 = st.tabs(["🎮 职场求生", "🥣 毒鸡汤", "🃏 职场塔罗"])
    
    with tab1:
        st.subheader("文字冒险：你能活过试用期吗？")
        # Survival Game Logic
        if 'game_stage' not in st.session_state:
            st.session_state.game_stage = 0
            
        stages = {
            0: {
                "text": "第一天入职，你的导师扔给你一堆没有任何文档的屎山代码。",
                "opts": [
                    {"txt": "硬着头皮看 (Sanity -20)", "next": 1, "san": -20},
                    {"txt": "假装在看，实则摸鱼 (XP +10)", "next": 1, "san": 0},
                    {"txt": "直接去问导师 (Risk)", "next": 2, "san": -5}
                ]
            },
            1: {
                "text": "老板路过你的工位，问你：'今晚能上线吗？'",
                "opts": [
                    {"txt": "能！(Sanity -50)", "next": 3, "san": -50},
                    {"txt": "还在排查问题...(Skill)", "next": 3, "san": -10},
                ]
            },
            2: {
                "text": "导师很不耐烦：'这些代码很简单啊，你自己琢磨。'",
                "opts": [
                    {"txt": "忍气吞声 (Sanity -30)", "next": 1, "san": -30},
                    {"txt": "心里暗骂 (XP +5)", "next": 1, "san": 0}
                ]
            },
            3: {
                "text": "GAME OVER. 你活过了第一天。明天继续。",
                "opts": [{"txt": "重来", "next": 0, "san": 0}]
            }
        }
        
        current = stages.get(st.session_state.game_stage, stages[0])
        st.info(f"📖 {current['text']}")
        
        c1, c2, c3 = st.columns(3)
        for idx, opt in enumerate(current['opts']):
            if c1.button(opt['txt'], key=f"g_{idx}"):
                change_sanity(opt.get('san', 0))
                st.session_state.game_stage = opt['next']
                st.rerun()

    with tab2:
        st.subheader("每日毒鸡汤")
        st.markdown(f"### 🍵 {get_toxic_soup()}")
        if st.button("再来一碗", key="btn_soup"):
            st.rerun()

    with tab3:
        st.subheader("🔮 职场运势占卜")
        if st.button("抽牌", key="btn_tarot"):
            cards = ["🌟 升职加薪", "👹 小人退散", "💤 摸鱼无罪", "💣 锅从天降"]
            st.success(f"你抽到了：{random.choice(cards)}")

# ==========================================
# 🚀 Mode 1: Core
# ==========================================
elif mode == "🚀 核心功能 (Core)":
    st.header("🚀 核心业务功能")
    tab1, tab2 = st.tabs(["💀 简历停尸房 (Morgue)", "☢️ 离职核按钮 (Nuke)"])
    
    with tab1:
        st.subheader("简历深度诊断报告")
        st.caption("传统简历打分太温和？试试【尸检模式】。")
        resume_text = st.text_area("在此粘贴简历内容...", height=200)
        
        if st.button("🔪 开始尸检", key="btn_morgue"):
            change_sanity(-10)
            with st.spinner("正在解剖..."):
                time.sleep(1.5)
                score, cause = analyze_resume_morgue(resume_text)
            
            c1, c2 = st.columns(2)
            c1.metric("生命体征 (Score)", f"{score}/100")
            c2.error(cause)
            
            if score < 60:
                st.warning("⚠️ 建议：立即火化重练，或购买 VIP 服务进行整容。")

    with tab2:
        st.subheader("离职信生成器 (核弹版)")
        tone = st.select_slider("选择爆炸当量", options=["温和", "阴阳", "发疯", "核爆"])
        
        if st.button("🚀 发射离职申请", key="btn_nuke"):
            change_sanity(20)
            st.toast("正在生成...", icon="💣")
            time.sleep(1)
            
            letter = ""
            if tone == "核爆":
                letter = "致老板：\n\n世界很大，我想去看看。\n你的饼很大，但我吃不下。\n\n再见（再也不见）。\n\n—— 钮祜禄·打工人"
            elif tone == "发疯":
                letter = "老子不干了！\n\n我有精神病证明，你还要我加班？\n赔钱！给钱！走人！"
            else:
                letter = "尊敬的领导：\n\n由于个人职业规划原因（钱少事多离家远），申请离职。"
            
            st.text_area("生成的辞职信", letter, height=150)
            st.balloons()

# ==========================================
# 🛡️ Mode 2: Anti-Pie
# ==========================================
elif mode == "🛡️ 反画饼工具箱 (Anti-Pie)":
    st.header("🛡️ 反画饼与避坑工具")
    tab1, tab2 = st.tabs(["💩 狗屁工作探测器", "💰 薪资脱水机"])
    
    with tab1:
        st.subheader("JD 含饼量检测")
        jd_text = st.text_area("粘贴 JD (职位描述) 内容...", height=150)
        
        if st.button("🔍 启动探测雷达", key="btn_bullshit"):
            bs_score, flags = analyze_jd_bullshit(jd_text)
            st.markdown(f"### ☢️ 辐射浓度: {bs_score}%")
            st.progress(bs_score / 100)
            
            if bs_score > 50:
                st.error("检测到大量职场黑话！")
                for f in flags:
                    st.write(f)
            else:
                st.success("看起来还算正常，但仍需警惕。")

    with tab2:
        st.subheader("薪资脱水机")
        salary_input = st.text_input("HR 说的薪资范围 (例如 15-25k)", "15-25k")
        if st.button("💧 开始脱水", key="btn_salary"):
            st.info("💡 真实薪资通常是范围的下限。")
            st.metric("脱水后薪资", "15k (税前)", delta="-10k 饼")
            st.caption("说明：通常 15-25k 意味着 15k，甚至可能含绩效。")

# ==========================================
# 💎 Mode 3: VIP
# ==========================================
elif mode == "💎 氪金变强 (VIP)":
    st.header("💎 VIP 增值服务")
    st.info("此处展示变现逻辑，所有支付接口均为模拟。")
    
    c1, c2, c3 = st.columns(3)
    with c1:
        with st.container(border=True):
            st.markdown("### 🥉 月卡会员")
            st.write("¥ 9.9 / 月")
            st.write("- 解锁所有毒鸡汤")
            st.write("- 简历无限次尸检")
            st.button("订阅 (Monthly)", key="btn_vip_month")
            
    with c2:
        with st.container(border=True):
            st.markdown("### 🥇 终身会员")
            st.write("¥ 199 / 永久")
            st.write("- 包含月卡所有权益")
            st.write("- 专属求职顾问 AI")
            st.button("订阅 (Lifetime)", key="btn_vip_life")
            
    with c3:
        with st.container(border=True):
            st.markdown("### 💎 黑市道具")
            st.write("- 肾上腺素 (Sanity +50)")
            st.write("- 免死金牌 (抵挡裁员)")
            st.button("进入黑市", key="btn_vip_market")
