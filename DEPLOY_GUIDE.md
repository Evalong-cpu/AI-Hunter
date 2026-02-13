# 🚀 AI Talent Agent 部署指南

本指南将教你如何将你的 AI Talent Agent 部署到互联网，让所有人都能访问。

## 🌐 方案 A: Streamlit Community Cloud (推荐 - 免费 & 最快)

这是官方提供的免费托管服务，只需几分钟即可上线。

### 1. 准备代码 (GitHub)
Streamlit Cloud 直接从 GitHub 读取代码。

1.  **注册/登录 GitHub**: [https://github.com/](https://github.com/)
2.  **创建新仓库 (New Repository)**:
    *   Repository name: `ai-talent-agent` (或其他名字)
    *   Public (必须是公开仓库才免费)
    *   点击 "Create repository"
3.  **上传代码**:
    *   在仓库页面点击 "uploading an existing file"。
    *   将文件夹内的以下文件拖进去：
        *   `AI_Talent_Agent_Web.py` (主程序)
        *   `requirements.txt` (依赖列表)
        *   `.streamlit/config.toml` (如果有的话，用于配置主题)
    *   点击 "Commit changes"。

### 2. 部署 (Deploy)
1.  访问 [share.streamlit.io](https://share.streamlit.io) 并用 GitHub 账号登录。
2.  点击右上角的 **"New app"**。
3.  填写信息：
    *   **Repository**: 选择你刚才创建的 `ai-talent-agent`。
    *   **Branch**: `main`。
    *   **Main file path**: `AI_Talent_Agent_Web.py`。
4.  点击 **"Deploy!"**。

☕ 等待约 2-3 分钟，你的网站就上线了！你会获得一个 `https://your-app.streamlit.app` 的网址。

### 📱 3. 设置 PWA (让手机像 APP 一样运行)
我已经为你配置好了 PWA 代码。
1.  在 iPhone Safari 中打开你的部署网址。
2.  点击底部中间的 **"分享"** 按钮。
3.  下滑找到并点击 **"添加到主屏幕" (Add to Home Screen)**。
4.  桌面会出现一个图标，点击即可全屏运行，体验和原生 APP 几乎一样！

---

## 🐳 方案 B: Docker (进阶 - 适合私有化部署)

如果你有自己的云服务器 (阿里云/腾讯云)，可以使用 Docker 部署。

1.  **安装 Docker**: 在服务器上安装 Docker。
2.  **构建镜像**:
    ```bash
    docker build -t ai-talent-agent .
    ```
3.  **运行容器**:
    ```bash
    docker run -p 80:8501 -d ai-talent-agent
    ```
4.  **访问**: 打开浏览器访问 `http://你的服务器IP`。

---

## ❓ 常见问题

**Q: 部署后报错 "ModuleNotFoundError"?**
A: 检查 `requirements.txt` 是否包含了所有用到的库 (如 `streamlit-lottie`, `plotly`)。我已经帮你生成了最新的 `requirements.txt`。

**Q: 手机上打开不是全屏？**
A: 只有通过 "添加到主屏幕" 方式打开才是全屏模式。直接在微信/浏览器里打开会有地址栏。
