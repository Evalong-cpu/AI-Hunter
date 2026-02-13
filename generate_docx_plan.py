
import os
try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except ImportError:
    print("python-docx not found. Please run 'pip install python-docx' first.")
    exit()

def create_plan():
    doc = Document()
    
    # Title
    title = doc.add_heading('AI Talent Agent - 30天全栈上线与病毒式营销作战计划书', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Phase 1
    doc.add_heading('📅 第一阶段：基建与闪电战 (Day 1 - Day 5)', level=1)
    p = doc.add_paragraph('目标：完成“最小可行性产品”(MVP) 的公网部署，确保 00 后种子用户能访问。')
    p.runs[0].bold = True

    doc.add_heading('1.1 一键部署方案 (One-Click Deployment)', level=2)
    doc.add_paragraph('为了快速验证，我们采用 Streamlit Cloud 或 Docker 方案。')
    
    doc.add_heading('方案 A (推荐 - 极速版): Streamlit Community Cloud', level=3)
    doc.add_paragraph('步骤:', style='List Number')
    doc.add_paragraph('将代码推送到 GitHub 仓库。', style='List Bullet')
    doc.add_paragraph('访问 share.streamlit.io，一键连接 GitHub 仓库。', style='List Bullet')
    doc.add_paragraph('点击 "Deploy"。', style='List Bullet')
    
    doc.add_heading('方案 B (进阶 - 稳定版): Docker + 云服务器', level=3)
    doc.add_paragraph('步骤:', style='List Number')
    doc.add_paragraph('购买云服务器 (阿里云/腾讯云)。', style='List Bullet')
    doc.add_paragraph('运行 Docker 容器：docker run -p 80:8501 -d ai-agent', style='List Bullet')

    doc.add_heading('1.2 APP 极速生成 (The "Fake" App Strategy)', level=2)
    doc.add_paragraph('PWA (渐进式 Web 应用): 无需开发原生 APP。Streamlit 支持 PWA 配置，用户添加到主屏幕即可全屏运行。')
    doc.add_paragraph('WebView 套壳: 使用 HBuilderX 打包 URL 为 APK，耗时仅需 10 分钟。')

    # Phase 2
    doc.add_heading('🚀 第二阶段：病毒式传播启动 (Day 6 - Day 15)', level=1)
    doc.add_paragraph('目标：制造话题，利用“情绪价值”引爆社交网络。')

    doc.add_heading('2.1 种子内容铺设 (Content Seeding)', level=2)
    doc.add_paragraph('平台: 小红书 (主战场)、抖音、B站。')
    doc.add_paragraph('核心话题: #00后整顿职场 #辞职信模板 #反画饼')
    
    doc.add_heading('2.2 裂变机制 (Fission Mechanics)', level=2)
    doc.add_paragraph('解锁逻辑: 将“VIP 氪金”页面改为“邀请解锁”。邀请 1 人即可免费使用 VIP 功能。')
    doc.add_paragraph('荣誉证书: 生成“反卷斗士”电子证书，满足虚荣心。')

    # Phase 3
    doc.add_heading('🛠️ 第三阶段：产品迭代与留存 (Day 16 - Day 25)', level=1)
    doc.add_paragraph('目标：根据反馈快速迭代，防止用户“用完即走”。')
    
    doc.add_paragraph('Sentry 监控: 接入报错监控，第一时间修复 Bug。')
    doc.add_paragraph('用户社群: 建立“摸鱼互助群”，沉淀私域流量。')
    doc.add_paragraph('新功能: 上线“周报生成器 2.0”和“带薪拉屎计时器”。')

    # Phase 4
    doc.add_heading('💰 第四阶段：商业化验证 (Day 26 - Day 30)', level=1)
    doc.add_heading('4.1 商业模式测试', level=2)
    doc.add_paragraph('C 端付费: ¥1.99/次 简历精修，¥9.9/月 面试题库。')
    doc.add_paragraph('流量变现: 接入广告联盟 (AdSense)。')
    
    # Risk
    doc.add_heading('⚠️ 风险控制 (Risk Management)', level=1)
    doc.add_paragraph('API 成本: 设置配额上限。')
    doc.add_paragraph('合规性: 内容需加“仅供娱乐”免责声明。')

    # Footer
    section = doc.sections[0]
    footer = section.footer
    p = footer.paragraphs[0]
    p.text = "AI Talent Agent - Internal Strategy Doc"

    doc.save('AI_Talent_Agent_Launch_Plan.docx')
    print("Word document generated successfully: AI_Talent_Agent_Launch_Plan.docx")

if __name__ == "__main__":
    create_plan()
