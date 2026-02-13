
@echo off
chcp 65001 > nul
echo ==================================================
echo 🚀 正在启动 AI Talent Agent 网页版...
echo ==================================================
echo.
echo [INFO] 检测环境依赖 (可能需要几分钟)...
python -m pip install streamlit pandas plotly streamlit-lottie requests > nul 2>&1

echo [INFO] 启动 Streamlit 服务...
echo [TIP] 如果浏览器没有自动打开，请手动复制下方的 Local URL 访问。
echo.

python -m streamlit run "AI_Talent_Agent_Web.py"

echo.
echo [INFO] 服务已停止。
pause
