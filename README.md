<p align="center">
  <img src="assets/app_icon.png" alt="B2+ 格式转换" width="140">
</p>

<h1 align="center">B2+ 格式转换（b2plus-format-converter）</h1>

<p align="center">一个 Windows 原生桌面小窗，把常见文件格式转换装进一个界面：拖入文件 → 选目标格式 → 开始 → 拿结果。<br>图形界面操作、本地离线优先、联网默认关闭、本地 AI 整理（纯本机、默认可用）、无遥测。</p>

---

## 特性

**v1 基础**
- **单一窗口**：tkinter/ttk 原生界面，支持文件/文件夹添加与拖拽（tkinterdnd2，缺失自动降级为按钮添加）、队列、共同可用目标格式自动生成、进度/计数/日志、取消、打开输出文件夹。
- **Office 文档 / 表格 / 演示**：Word / WPS / ODT / RTF / TXT / HTML 等互转与导出 PDF；XLS/XLSX/ODS/CSV/TSV 与 PDF/XLSX/XLS/ODS/CSV/HTML 互转；PPT/PPTX/ODP → PDF/PPTX/ODP/HTML/PNG/JPG。**MS Office COM 优先，超时/失败自动降级 LibreOffice**。
- **PDF 基础**：PDF → PNG/JPG/TXT/Markdown、PDF 合并、按页拆分、多图合并一个 PDF。
- **图片**：JPG/PNG/WebP/BMP/TIFF/GIF/ICO 互转、图片 → PDF、JPG 压缩。
- **音视频（FFmpeg）**：常见容器/编码互转、视频 → MP3/GIF、音频互转。
- **压缩包（7-Zip）**：zip/7z/tar/gz 等解压到同名子目录、多个文件打包 zip。
- **MarkItDown**：PDF/docx/pptx/xlsx/html/csv/json/xml/zip/epub 等 → Markdown；图片可读 EXIF 元数据（本地 Pillow 兜底，不做 AI 描述）。
- **Pandoc**：Markdown → docx/html/epub/PDF（PDF 走 Pandoc→docx→LibreOffice，不依赖 LaTeX）。
- **数据引擎**：CSV/TSV/JSON/XML/XLSX/HTML 表格互转（编码自动探测，中文不转义）。
- **四项附加**：场景快捷按钮、引擎自检/状态页（一键冒烟）、失败恢复（原子写入、跳过失败、中文错误日志可复制/导出）、隐私默认离线。
- **插件式引擎注册表**：`app/engines/` 放一个适配器文件即可新增格式，界面自动出现。

**v1.1 新增**
- **本地 OCR（RapidOCR）**：图片 → 文本/Markdown；无文本层的扫描 PDF → 逐页 OCR 文本/Markdown。纯本地、不联网；默认识别环境自动探测（见下文）。
- **PDF 完整工具页**：压缩、旋转、加水印（支持中文）、AES-256 加密、解密、页面提取、页面重排。
- **YouTube → Markdown**：**需用户显式开启联网并在对话框中再次确认**；yt-dlp 优先取字幕（人工 > 自动 > 语言偏好），无字幕时下载音频交给**本机离线 ASR**（SenseVoice 首选 / faster-whisper 兜底），**绝不上传音频、不用云端转写**。
- **输出到 Obsidian 库**：Markdown 转换成功后额外复制一份到指定库的指定子目录（纯本地复制，可开关）。
- **队列记忆**：关闭后重新打开，自动恢复上次未完成（未成功）的队列。
- **可选格式**：HEIC / HEIF / AVIF → 常见图片/PDF（依赖 `pillow-heif`）。

**v1.2 新增 · 结构化 Markdown**
- **网页 / GitHub → 结构化 Markdown**（显式联网，文件操作行「网页→MD」）：普通网页抓 HTML 后本地转 Markdown（标题/列表/链接/代码块/表格尽量保留）；**GitHub 仓库**优先走官方 API，生成 `## 仓库信息` 表（Stars/Forks/Watchers/许可证/语言/分支/最近推送等）+ `## README` 原文 + `## 文件列表` 表 + `## 最新发布`；API 限流时自动回退抓取 GitHub 页面并重建这些结构。内置 SSRF 防护（拒绝内网/localhost/file）、5MB/30s 上限、逐跳重定向校验。
- **版面还原（Docling）**（顶部场景「版面还原」/ 目标「版面还原（Markdown）」，本地）：图片或扫描 PDF → 经 Docling 版面分析 + 表格结构识别 + OCR，输出**保留标题层级与表格结构**的 Markdown。独立 venv（`requirements-docling.txt`），模型缓存在用户 HF 缓存；文档页/扫描件效果最好，**网页界面截图不保证还原表格/标题**（那种情况请用「网页→MD」）。

**v1.3 新增 · 本地 AI 整理（Markdown，默认可用、纯本机）**
- **AI 整理（Markdown）**（目标逻辑值 `ai_md`，显示标签「AI 整理（Markdown）」，引擎 `app/engines/ai_md_engine.py`）：图片/截图、扫描 PDF → 结构化 Markdown。固定「**先引擎再核验**」：图片先 RapidOCR 出参考文本；PDF 逐页先 PyMuPDF 取文本层，文本层极少/为空（扫描页）按 ~170 DPI 渲染 PNG 再 RapidOCR；随后把**原图 + 引擎参考文本**发给本机 Ollama 的 `qwen3-vl:4b-instruct` 核验纠错并整理（`/api/chat`，`stream=false`，`temperature=0`，`num_ctx=16384`，`keep_alive=30m`；仅访问 `127.0.0.1:11434`，不联网、不填 key、不做聊天）。
- 多页 PDF 合并为一个 `.md`（`# 文档名` + `## 第 N 页`）；输出走 Runner 正常落盘（重名加序号、Obsidian、日志等原流程不变）。**单页 AI 失败自动回退该页引擎基础文本并在日志写 WARN**（任务仍 success，不丢已出结果）；取消直接向上抛出、不落回退；临时渲染图/压缩图用完即删。
- 需要本机装 Ollama 并拉取模型**一次**：`ollama pull qwen3-vl:4b-instruct`（约 3.3 GB，仅下载时需要联网）。服务没起时引擎会尝试隐藏启动并短轮询 `/api/tags`（总等待 ≤6 秒，不卡 UI）；Ollama 未装/模型未下载会给出可操作中文提示（`ollama serve` / `ollama pull qwen3-vl:4b-instruct`）。Ollama 地址/模型可在「设置 → AI 服务」或 `config.json` 的 `ollama_url` / `ollama_model` 覆盖（留空即默认，**不是必填配置**）。
- **默认可用**：`ai_enabled` 仍为 `false`（仅表示云端 AI 服务不启用）；本地 AI 整理独立于它，不需要先到设置里手动开启。目标下拉按字母序生成，`ai_md` 排第一 → 图片/PDF 入队且未手动选过目标时，默认选中「AI 整理（Markdown）」（纯 OCR 文本可在下拉改选 `TXT`/`MD`，版面解析可选「版面还原（Markdown）」）。
- **图片真正进 Markdown（v1.3.1）**：AI 整理不再只输出文字。图片源把归一化后的源图另存为 JPEG 资产 `ai_src_<sha256前8位>.jpg`，在 Markdown 末尾加 `## 原图` + `![原图](ai_src_xxxx.jpg)`；PDF 每页另存约 140 DPI JPEG 页面图 `ai_page_<页号>_<sha256前8位>.jpg`（文本页也输出），在该页 Markdown 末尾加 `![第 N 页](ai_page_N_xxxx.jpg)`。引擎输出 `[md, 图片1, 图片2, ...]`（**md 永远排第一**，UI 双击/打开文件夹/历史摘要不变），Runner 正常逐个落盘。资产名由内容 hash 决定：同内容重复转换时若 Runner 给资产加 ` (1)`，md 链接仍指向原基础名的同内容旧文件（正常显示）；不同内容恰好同名（8 位 hash 碰撞或用户文件同名）的概率极低，属已知局限。Obsidian 复制 md 时会把同任务图片资产一并复制到库（` (1)` 名还原为基础名，库内链接仍有效）；移动/复制结果请把 md 与图片资产一起带走。
- **去噪/去空占位（v1.3.1）**：删除 AI 输出里的空图片占位（`![图示](#)`、`![]()` 等）；只在文档**首尾连续区域**清除日期行、孤立页码、≤8 字且以「大学/学院」结尾的短校名行、手机状态栏（时间/5G/电量等）；对 AI 偶发写进正文句子的页脚/状态栏描述（含日期+页码/字样/状态栏等线索）按句删除；压掉连续重复行/重复块（表格行不参与去重，避免误删合法同值行）；删除没有正文的尾部二级及以下空标题（如只剩空占位的 `## 图例`）。正文段落与表格中间内容不改。prompt 也已要求模型“不要输出无法引用的图片占位/空链接，图由系统附加、正文用文字概括图示要点即可”。

**明确不做**：云端 AI / 聊天 / 翻译 / 摘要卡片 / AI 抠图 / 对话式操作；遥测、账号、自动更新、exe 打包分发；云端 OCR/转写/翻译。`app/postprocess/` 仅留接口占位、`ai_enabled=false`（云端 AI 服务未启用）；本地 AI 整理是纯本机 Ollama 推理（见上节）。

## 环境要求

- Windows 10/11 x64（界面与 Office COM 仅 Windows）。
- Python 3.13（3.10–3.14 理论可用，本项目在 3.13.17 实测）。
- Python 依赖见 `requirements.txt`（含 tkinterdnd2、Pillow、img2pdf、pillow-heif、PyMuPDF、pypdf、openpyxl、markitdown、pywin32、psutil、rapidocr_onnxruntime 等）。
- 外部工具（按需，缺了对应引擎会在「自检」页显示原因并可继续用其它引擎）：
  | 工具 | 用途 | 探测方式 |
  |---|---|---|
  | LibreOffice（`soffice.com`） | Office 互转 / 降级 / Markdown→PDF | PATH 或常见路径，或设置里指定 |
  | MS Office（Word/Excel/PowerPoint） | → PDF 优先引擎（COM） | ProgID 注册探测 |
  | Pandoc | Markdown ↔ docx/html/epub/PDF | PATH 或设置 |
  | FFmpeg / ffprobe | 音视频 | PATH 或设置 |
  | 7-Zip（`7z.exe`） | 压缩/解压 | PATH 或设置 |
  | PDF24 Creator（可选） | 窗口「打开 PDF24」兜底工具按钮 | 设置或常见安装路径 |
  | Umi-OCR（可选） | 窗口「打开 Umi-OCR」兜底按钮 | 设置或项目 `tools/Umi-OCR` |
  | yt-dlp（YouTube 功能） | 取字幕/下载音频 | PATH / 设置 / `engine_paths.yt_dlp` |
  | 本机 ASR（YouTube 无字幕时） | 离线转写，SenseVoice / faster-whisper | `engine_paths.asr_python` + `engine_paths.asr_script` |
  | Docling（v1.2 版面还原，可选） | 图片/扫描 PDF → 保留标题/表格的 Markdown | 安装到独立 venv（`requirements-docling.txt`）并在设置里指定 Docling Python。**首次运行会从 Hugging Face 下载版面/表格/OCR 模型到用户缓存**，之后离线可用 |
  | Ollama + `qwen3-vl:4b-instruct`（v1.3 本地 AI 整理，默认目标） | 图片/截图、扫描 PDF → 结构化 Markdown（先引擎后 AI 核验；含 OCR 纠错整理） | 默认 `http://127.0.0.1:11434`、模型 `qwen3-vl:4b-instruct`；`ollama pull qwen3-vl:4b-instruct` 一次（约 3.3 GB）；可在设置或 `ollama_url`/`ollama_model` 覆盖。未装/未下时该目标不可用并提示 `ollama pull` |

  RapidOCR 的模型随 `rapidocr_onnxruntime` 包安装；OCR 引擎优先用 `engine_paths.ocr_python`（如自备的 OCR venv），否则若存在同机 OCR 环境则用之，最后回退到运行本程序的 Python（此时需 `pip install rapidocr_onnxruntime`）。

## 快速开始

```powershell
git clone https://github.com/yangzhihan304/b2plus-format-converter.git
cd b2plus-format-converter

py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt

# 启动（无控制台窗口）
.\.venv\Scripts\pythonw.exe app\main.py
```

可选：启用「版面还原（Docling）」需另建环境并安装：
```powershell
py -3.13 -m venv .venv-docling
.\.venv-docling\Scripts\python.exe -m pip install -r requirements-docling.txt
# 启动后在 设置 → 引擎路径 → Docling Python 填 .venv-docling\Scripts\python.exe
```

也可以在桌面建快捷方式：目标 `<venv>\Scripts\pythonw.exe`，参数 `"<项目目录>\app\main.py"`，起始位置 `<项目目录>\app`，图标用 `assets\app.ico`。

> 小提示：如果你的项目目录带 Windows **Low 完整性标签**（常见于某些沙箱/自动化工作区），建在里面的 `.venv` 会继承 Low 标签，导致 LibreOffice 等子进程失败（报 `source file could not be loaded`）。此时请把 venv 建到普通用户目录（如 `%LOCALAPPDATA%\Programs\FormatConverter\.venv`），再用它的 pythonw 启动；详见 `docs/使用说明.md`。

## 使用要点

- 加文件/文件夹或拖入 → 选目标格式（只列当前队列共同可用目标；混合类型无共同目标会置灰提示）→ 输出目录留空=源文件夹 → 开始 → 打开输出文件夹或双击结果行。
- 顶部场景按钮：Word→PDF、图片→一个 PDF、视频→MP3、PDF→PNG、合并 PDF、打包 ZIP、OCR 识别、**版面还原**。
- 文件操作行右侧：**PDF 工具**（压缩/旋转/水印/加密/解密/页面提取/重排）、**YouTube→MD**、**网页→MD**。
- **联网默认关闭**：需要先到「设置 → 隐私」勾选「允许联网（仅 YouTube→Markdown 与 网页/GitHub→Markdown 使用）」，再在 YouTube/网页 对话框里勾选本次确认才能开始；每次完成/失败后确认框自动复位。
- **网页→MD**：粘贴 `https://github.com/owner/repo` 或普通网页链接 → 勾选确认 → 输出保留仓库信息表/README/文件表的 Markdown（GitHub API 被限流时自动回退网页抓取重建结构）。
- **版面还原**：选图片或扫描 PDF → 目标「版面还原（Markdown）」→ 本地 Docling 输出带标题与管道表格的 Markdown（CPU 约 8–15 秒/页）。
- **AI 整理（Markdown）**：加图片/截图或 PDF → 目标「AI 整理（Markdown）」（默认第一位；需本机 Ollama 已拉取 `qwen3-vl:4b-instruct`，服务未起会自动尝试启动）→ 纯本机输出带标题层级/表格/正确阅读顺序的 Markdown，并同时输出原图/页面图资产（md 用相对链接真实引用，详见 [`使用说明.md`](使用说明.md) §四点五.6）；单页 AI 失败自动回退该页 RapidOCR/PyMuPDF 基础文本并标 WARN。本机 RTX 5060 Laptop 8 GB 实测：整屏 GitHub 截图约 15 秒/张（冷加载另加 ~24 秒）、1 页表格 PDF 约 1–5 秒，显存约 5.5 GB、100% GPU；详见 [`使用说明.md`](使用说明.md)。
- **Obsidian**：设置里填库根目录、选择是否启用及库内子目录（默认「格式转换」）；仅复制成功的 `.md`，不覆盖同名（自动加 `(1)`）。
- **队列记忆**：未完成（或失败/取消）的任务在下次启动时自动恢复为等待中；全部成功或清空则删除状态文件。
- 输出命名：`<源文件名>.<目标扩展名>`；已存在自动改成 ` (1)`、` (2)`…，绝不覆盖；失败/取消清理临时文件不留半截。
- 完整说明见 [`docs/使用说明.md`](docs/使用说明.md)，各格式目标矩阵见 [`docs/支持矩阵.md`](docs/支持矩阵.md)。

## 隐私与联网

- 全部转换与本地 AI 整理都在本机完成（本地 AI 整理只访问本机 `127.0.0.1:11434` 的 Ollama，不上传文件、不填 key）；需要联网的功能只有 **YouTube → Markdown** 与 **网页/GitHub → Markdown**，且必须由用户显式开启并逐次确认；日志记录联网动作。
- 不收集任何遥测、不上传文件、不用云端 OCR/转写/翻译；没有账号体系、没有 API key。
- MarkItDown 只对本地文件调用（`convert_local` / 本地文件流），不会把用户输入当网址抓取。
- `postprocess/` 仍为空接口、`ai_enabled=false`（云端 AI 服务未启用，设置页对应复选框仍置灰）；本地 AI 整理走独立引擎 `app/engines/ai_md_engine.py`，默认可用，设置页 AI 区说明本地整理已启用并可填 Ollama 地址/模型（留空用默认）。

## 目录结构

```
app/
  main.py                入口（pythonw 启动）
  core/                  registry / job / runner / config / logging_setup / selftest
                         pdf_tools.py（v1.1 PDF 工具逻辑）、youtube.py（v1.1 YouTube 逻辑）、
                         webmd.py（v1.2 网页/GitHub→结构化 Markdown）
  engines/               12 个适配器：office_com / libreoffice / pandoc_engine / markitdown_engine /
                         pymupdf_engine / image_engine / ffmpeg_engine / sevenzip_engine /
                         data_engine / rapidocr_engine / docling_engine（v1.2 版面还原）/
                         ai_md_engine（v1.3 本地 AI 整理，先引擎后核验）（+ 各自 worker）；
                         flyingmouse_adapter.py（预留，不注册不启用）
  ui/                    main_window / queue_model / settings_dialog / health_dialog /
                         pdf_tools_dialog（v1.1）/ youtube_dialog（v1.1）/ _v11_helpers（队列记忆）/
                         webmd_dialog（v1.2）
  postprocess/           预留后处理接口（v1.1 无实现）
  tests/                 make_samples.py / run_tests.py（v1 49 用例）/ run_tests_v11.py（v1.1 29 用例）
assets/                  app.ico / app_icon.png
docs/                    使用说明.md / 支持矩阵.md
requirements.txt
requirements-docling.txt 可选：Docling 版面解析环境（独立 venv）
config.json              运行后自动生成/保存（不提交；不含密钥）
queue_state.json         队列记忆（运行后生成；不提交）
logs/                    轮转日志（app.log，约 1MB × 3）
```

## 测试

```powershell
# v1 全量（生成 samples\basic，约 29 个样本、49 个用例）
.\.venv\Scripts\python.exe app\tests\run_tests.py

# v1.1 全量（OCR / PDF 工具 / YouTube 本地转写与闸门 / Obsidian / 队列记忆 / HEIC / UI 冒烟，29 个用例）
.\.venv\Scripts\python.exe app\tests\run_tests_v11.py
```

实测记录（本机 Windows 11、Python 3.13.17）：v1 **48 PASS / 0 FAIL / 1 SKIP**（Outlook `.msg` 无样本）；v1.1 **28 PASS / 0 FAIL / 1 SKIP**（真实 YouTube 下载因本机 IP 触发 “Sign in to confirm you're not a bot” 风控而未实测成功；字幕解析与本地 ASR 用本地夹具 + 真实 SenseVoice 验证）。测试产物写在 `samples/`、`tmp/`，不会写你的个人目录。

v1.2 实测：Docling 版面还原在合成中文文档页（标题+表格）上输出 `## 标题` 与管道表格，经 Runner 端到端成功；网页→MD 的联网闸门、普通网页结构化转换（本地 HTTP 夹具）通过，真实 GitHub 仓库在 API 配额用尽时自动回退网页抓取，输出含「仓库信息」表、README 原文与「文件列表」表；v1（48/0/1）与 v1.1（28/0/1）全量回归保持通过。

## 已知限制

- **YouTube 真实下载**依赖网络环境与 yt-dlp 版本；部分 IP 会被风控要求登录/人机校验，本工具不绕过（不加 cookies 也不禁用证书校验），会给出中文错误并停止。无字幕路径需要自行提供兼容的 `asr.py`（本机离线，SenseVoice/faster-whisper）。
- **网页/GitHub→MD** 需显式联网；GitHub API 未认证限流（60 次/时/IP）时会自动回退抓网页并尽力重建结构（内嵌 JSON 非官方契约，页面改版可能退化为纯 HTML→MD）；不登录、不绕过风控。
- **Docling 版面还原**：针对文档页/扫描件；**网页界面截图不保证标题/表格结构**（网页请用「网页→MD」）；OCR 偶有错字；CPU 约 8–15 秒/页；首次需下载模型到 `~\.cache\huggingface`；其依赖 torch/transformers 体积较大（独立 venv）。docling 2.159.2 + torch 2.16 的 RapidOCR 权重加载兼容补丁已内置在 `_docling_worker.py`。
- **MS Office COM**：若 Office 弹激活/登录/安全确认框，单个 COM 任务 90 秒硬超时后终止本次启动的 Office 进程并自动改用 LibreOffice（只清理本次新启动的 PID）。请勿在转换时手动关闭你自己的文档。
- **OCR**：只输出 TXT/Markdown，不做可搜索 PDF；PDF 以 200 DPI 逐页渲染（`ocr_pdf_dpi` 可调）；不做版面还原、置信度过滤、EXIF 旋转；多帧 TIFF 只识别首帧。
- **PDF→Word 版式级高保真**不在范围；复杂 Excel 宏/VBA、PDF→PPT 不承诺；扫描件 PDF→文本 没有文本层时会自动尝试本地 OCR（需 OCR 环境可用）。
- **Outlook `.msg` → Markdown** 支持取决于 MarkItDown 的 outlook extra，作者环境无 Outlook，未实测。
- **PDF 工具页旋转**作用于全部页面；加密界面只填写打开密码（owner 密码默认相同）。
- 设置窗口在 150% 缩放下约 1000×1330 物理像素，极低分辨率屏幕可能显示不全（无滚动容器）。
- 仅 Windows；PyMuPDF 为 AGPL-3.0（见下）。

## 许可证与致谢

**本仓库当前未附带开源许可证**（默认版权保留；All rights reserved）。它依赖多个第三方开源组件，其中 **PyMuPDF（AGPL-3.0）** 具有强 copyleft 约束：若你打算分发本工具或其修改版，请先确认并遵守 AGPL-3.0 及各自许可证，或替换相应依赖。仓库不包含 PDF24 Creator、Umi-OCR 等第三方程序的二进制，请从各自官方渠道安装并遵守其许可。

感谢这些优秀的开源项目：LibreOffice、Pandoc、FFmpeg、7-Zip、Microsoft MarkItDown、PyMuPDF、Pillow、img2pdf、pillow-heif、pypdf、openpyxl、yt-dlp、RapidOCR、Docling（MIT）、tkinterdnd2、pywin32 等。
