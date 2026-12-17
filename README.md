# dakika

> 从任意文档自动生成题目的本地化 Web 应用 — 无登录、无外部 API、纯本地存储。

dakika 是一个开箱即用的"题库生成器"：把 `PDF / Word / Excel / PPT / 图片 / 文本文档`丢进去，自动抽取内容、生成题目、做题、保存题库。整个过程 **零账号、默认零网络依赖**；如需解答计算题/简答题等主观题，可在页面右上角「🤖 AI 设置」中接入任意 OpenAI 兼容的 AI 服务。

## ⬇️ 直接下载 Windows 版（免安装 Python）

不想配置 Python 环境？直接到 [Releases](https://github.com/inter799/dakika/releases/latest) 下载：

| 文件 | 说明 |
| --- | --- |
| `dakika.exe` | Windows 64 位单文件可执行程序，双击运行，自动打开浏览器 |
| `dakika-readme.txt` | 运行方式、数据位置、常见问题 |
| `dakika-fast-download.bat` | GitHub 直连太慢时用：双击运行，16 线程分块下载 `dakika.exe` 并自动校验 SHA-256 |

- 无需安装 Python，所有依赖已内置；无需联网、无需登录。
- 数据保存在 exe 同级的 `data/` 目录；题库与错题本保存在浏览器 localStorage 中。
- 图片 OCR 仍需本机安装 [Tesseract](https://github.com/UB-Mannheim/tesseract/wiki)，其余格式开箱即用。
- **下载太慢？** 浏览器单线程可能只有 10~20 KB/s。下载 [dakika-fast-download.bat](https://github.com/inter799/dakika/releases/latest/download/dakika-fast-download.bat) 双击运行即可多线程下载 `dakika.exe`（16 个并发连接，约 5 分钟下完 42 MB），下完自动合并并校验 SHA-256。

---

## ✨ 功能特性

- 📄 **多格式文档解析**：doc / docx / pdf / xlsx / xls / xlsm / pptx / rtf / txt / md / csv / xml / log / yaml / html / 图片
- 🧹 **乱码清洗**：自动清除 WPS/Word 元数据（`WpsCustomData`、云文档哈希、base64 串）等提取噪声，不再误判题号或伪造「选项A/B/C/D」
- 🧠 **主观题识别**：自动识别「计算题 / 简答题 / 论述题 / 证明题」等大题，保留题型标题与共享条件（如统一规则、背景材料）
- 🤖 **AI 联网解答（可选）**：接入 DeepSeek / 通义千问 / Kimi / 智谱 / OpenAI 或任意 OpenAI 兼容接口，AI 一键解答主观题并给出步骤，或让 AI 重新识别整份文档中的题目
- 📝 **本地规则引擎出题**：支持选择、判断、填空、简答等多种题型（无需大模型 API）
- 🗂️ **题库空间（Space）**：按文档自动分组管理题库
- ❌ **错题本**：自动汇总错题，单独复习
- 📊 **答题卡 / 答题结果分析**
- 🔒 **默认纯本地**：不配置 AI 时不上传任何信息到外部服务器；API Key 仅保存在本机 `data/ai_config.json`
- 🌐 **响应式 Web UI**：浏览器即可使用，无需安装客户端

---

## 🤖 AI 联网功能（可选）

不配置 AI 时，程序仍可完全离线使用（本地规则出题 + 客观题答题）。配置 AI 后解锁：

| 能力 | 入口 | 说明 |
| --- | --- | --- |
| AI 解答主观题 | 答题页顶部「🤖 AI 解答主观题」 | 批量解答当前还没有答案的计算题 / 简答题 / 论述题等，返回参考答案与步骤 |
| AI 解答单题 | 每道主观题下方「🤖 AI 解答本题」 | 单题生成参考答案，写完自己的作答后可对照自评 |
| AI 识别题目 | 题目预览页「🤖 AI 重新识别题目」 | 让 AI 从整份文档文本中重新提取题目（含主观题，自动忽略乱码/页眉页脚） |

### 配置步骤

1. 点击页面右上角「🤖 AI 设置」；
2. 选择服务商预设（自动填入 Base URL 与模型名）或选择「自定义（OpenAI 兼容接口）」；
3. 填入你的 API Key，点击「🔌 测试连接」，提示成功后点击「💾 保存」即可。

内置预设：DeepSeek（默认 `deepseek-chat`）、通义千问（`qwen-plus`）、月之暗面 Kimi（`moonshot-v1-8k`）、智谱 GLM（`glm-4-flash`）、OpenAI（`gpt-4o-mini`）、自定义。

- API Key 仅保存在本机 `data/ai_config.json`（exe 版位于 exe 同级 `data/`），不会写入代码仓库或发送给第三方；
- 使用 AI 功能时，题目文本会发送给你所配置的 AI 服务商，请自行评估内容与隐私；
- 相关接口：`GET/POST /api/ai/config`、`POST /api/ai/test`、`POST /api/ai/solve`、`POST /api/ai/extract`。

---

## 🚀 快速开始（本地运行）

### 方式一：Windows 一键启动（推荐）

双击 `start.bat`：

```bat
:: 自动完成：检测/安装依赖 → 启动服务 → 打开浏览器
start.bat
```

### 方式二：手动启动

```bash
# 1. 安装依赖
pip install -r requirements.txt

# 2. 启动应用
python app.py

# 3. 浏览器访问
open http://127.0.0.1:5000
```

> 需要 Python 3.9+。首次运行时会自动创建 `data/`（题库）和 `data/uploads/`（上传文件）目录。

---

## 🐳 部署到云端

本项目同时支持 **4 种部署方式**，任选其一：

| 平台 | 配置文件 | 一键部署 | 免费额度 |
|------|---------|---------|---------|
| **Render** | `render.yaml` | ✅ | 512 MB / 休眠 |
| **Railway** | `Dockerfile` + `Procfile` | ✅ | $5/月额度 |
| **Vercel** | `vercel.json` | ✅ | Serverless 适配 |
| **Docker** | `Dockerfile` | ✅ | 自托管 |

详细 Railway 部署步骤参见 [`DEPLOY_RAILWAY.md`](./DEPLOY_RAILWAY.md)。

---

## 📁 项目结构

```
dakika/
├── app.py                    # Flask 主程序（所有 API + 文本提取逻辑）
├── supabase_client.py        # （可选）外部数据客户端
├── requirements.txt          # Python 依赖清单
├── runtime.txt               # Python 版本声明
├── Procfile                  # Railway/Heroku 进程定义
├── Dockerfile                # Docker 构建
├── render.yaml               # Render 部署配置
├── vercel.json               # Vercel 部署配置
├── DEPLOY_RAILWAY.md         # Railway 部署指南
├── start.bat                 # Windows 一键启动脚本
├── run_exe.py                # Windows EXE 打包入口（启动服务 + 自动开浏览器）
├── templates/
│   └── index.html            # 主页面（单页 SPA）
└── data/                     # 运行时自动生成（题库、上传文件）
```

---

## 🔧 配置项（环境变量）

应用**开箱即用，无需任何环境变量**。可选变量：

| 变量 | 默认值 | 说明 |
|------|--------|------|
| `DATA_DIR` | `<项目目录>/data` | 数据存储根目录 |
| `PORT` | `5000` | HTTP 端口（云平台自动注入） |
| `RAILWAY_ENVIRONMENT` / `RENDER` | — | 自动检测，自动切到 `/tmp/data` |

---

## 📚 支持的文件格式

| 类别 | 格式 |
|------|------|
| **Word** | `.doc` `.docx` |
| **PDF** | `.pdf` |
| **Excel** | `.xlsx` `.xlsm` `.xls` |
| **PowerPoint** | `.pptx` |
| **文本** | `.txt` `.md` `.json` `.csv` `.xml` `.log` `.yaml` `.yml` `.rtf` `.html` `.htm` |
| **图片** | `.jpg` `.jpeg` `.png` `.bmp` `.gif` |

> `.doc`（旧版 Word）在 Windows 上自动调用 Word/WPS COM 解析；在 Linux 上回退到二进制文本提取。

---

## 🛡️ 已主动移除的"过度设计"

为保证"开箱即用 + 零外部依赖"，本项目刻意剔除了：

- ❌ 登录系统 / Session / 用户隔离目录
- ❌ OpenAI / DeepSeek / Qwen / Claude / Gemini / 自定义大模型 API
- ❌ DuckDuckGo 联网搜题 / 网页抓取
- ❌ Supabase / 任何外部数据库

---

## 📜 License

MIT