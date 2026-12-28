# app\tests —— 测试样本生成与端到端验收

本目录只有三件东西（均为本目录新建，不依赖第三方测试框架）：

| 文件 | 作用 |
|---|---|
| `make_samples.py` | 生成 `samples\basic\` 全部测试样本（每次运行覆盖重建） |
| `run_tests.py` | 端到端验收：走真实 `ConversionRunner` 流程，逐项校验并生成报告 |
| `README.md` | 本说明 |

运行后还会自动生成（每次覆盖）：

- `app\tests\验收记录.md`：人读报告（时间、版本、逐项表格、统计、边界结果、失败详情）
- `app\tests\验收记录.json`：同内容的结构化数据（便于后续统计/比对）
- `samples\out\<case_id>\`：各用例的干净输出目录

---

## 1. 环境与运行方式

### 1.1 推荐运行环境（重要）

- Python：项目专用 venv 的 `python.exe`（3.13）。
- **完整性级别注意（本机 2026-12-28 实测）**：`<工作区>` 带 Low Mandatory Level，工作区内的 `.venv\Scripts\python.exe` 继承 Low 标签；由它启动的 Python 与其子进程（LibreOffice 等）都是 Low 完整性，`soffice.com` 会报
  `Error: source file could not be loaded` / `Please verify input parameters`（rc=1），**这是环境问题，不是引擎代码问题**。
  对照实测：系统 Python（`<系统 Python 3.13 路径>`）与 uv Python 3.12 启动 LibreOffice 均 rc=0 正常出 PDF。
  因此**在本机跑本套验收请使用 C 盘的 Medium 完整性 venv**：
  `<venv>\Scripts\python.exe`
  （与项目 `.venv` 同一组依赖；只换命令行，不改脚本逻辑）。
- 第三方库：`pymupdf`、`pillow`、`openpyxl`、`python-docx`、`python-pptx`、`markitdown`、`img2pdf`、`pywin32`、`psutil`（Office COM 超时清理用）。
- 外部程序：`ffmpeg` / `ffprobe` 在 PATH；`E:\7-Zip\7z.exe`；`E:\Pandoc\pandoc.exe`；LibreOffice（`C:\Program Files\LibreOffice\program\soffice.com`）。Office COM 走 pywin32（无 exiftool 时图片 EXIF→md 由 MarkItDown 引擎内的 Pillow 兜底）。

### 1.2 命令

```powershell
# 只生成样本（独立可运行）
<venv>\Scripts\python.exe app\tests\make_samples.py

# 完整验收（先自动重建 samples\basic，再跑全部 49 个用例，写 MD/JSON 报告）
<venv>\Scripts\python.exe app\tests\run_tests.py

# 跳过重型用例（Office COM / LibreOffice / FFmpeg 转码 / B3 / B7 等）
<venv>\Scripts\python.exe app\tests\run_tests.py --fast

# 只列用例（不生成样本、不运行）
<venv>\Scripts\python.exe app\tests\run_tests.py --list

# 只跑指定用例（逗号分隔；报告会标注“部分运行”，不代表完整验收）
<venv>\Scripts\python.exe app\tests\run_tests.py --only C01,C04a,B3
```

**退出码**：有任何 `FAIL` → `1`；否则 `0`（`SKIP`、`--fast` 跳过都不算失败；未知 `--only` id 或报告写失败 → 非 0）。

控制台逐项打印 `[PASS]/[FAIL]/[SKIP] <id> <名称> 引擎=… 用时=…`，最后打印统计与报告路径。

> 本机 `%TEMP%` 在该会话不可写；脚本所有中间产物都在项目内（`samples\`、`tmp\`、`app\lo_profile`），不写用户目录、不联网、不装软件。

---

## 2. make_samples.py

- 每次调用 `build_all()` 都会**删除并重建 `samples\basic\`**（仅此目录；不动 `samples\out\`，不写用户目录）。返回 `{key: 绝对路径}` 字典；`LAST_RUN` 记录 `notes` / `skipped`。作为脚本直接运行时打印全部样本路径。
- 单个样本生成失败不会中断：记录到 `LAST_RUN["skipped"]`，对应验收用例若缺样本则 `SKIP`。`epub`（pandoc）、`样本.7z`（7z）、`照片.jpg`（Pillow EXIF 回读校验）生成失败时即跳过并记录。

样本清单（键名 → 文件）：

| 类别 | 键名 → 文件 | 说明 |
|---|---|---|
| 文档 | `docx` → `测试 文档.docx` | python-docx：标题「测试标题一」，正文含「格式转换测试 2026」及中文/数字 |
| | `xlsx` → `表格.xlsx` | openpyxl：表头 姓名/数值，张三/12、李四/34 |
| | `pptx` → `演示.pptx` | python-pptx：2 张幻灯片，标题 幻灯片一/二，正文 演示内容 |
| | `pdf` → `报告.pdf` | PyMuPDF：2 页，第 1 页可提取文字「Hello PDF 测试」（内置简体字体 `china-s`；不可用时退回 `helv` + ASCII），第 2 页「Second page」；生成后回读确认 |
| | `pdf2` → `报告2.pdf` | `报告.pdf` 的副本（PDF 合并用例用） |
| | `md` → `说明.md` | 含标题「说明」、中文/数字/英文与列表 |
| | `html` → `网页.html` | 含 `<h1>网页标题</h1>`、中文段落、列表 |
| | `csv` → `数据.csv` | utf-8-sig；表头 姓名/数值/城市，张三/12/北京、李四/34/上海 |
| | `json` → `数据.json` | `ensure_ascii=False` 的 list[dict]，与 CSV 同值（字符串） |
| | `xml` → `数据.xml` | `<rows><row><name>张三</name><age>12</age></row>…`（字段 name/age） |
| | `tsv` → `数据.tsv` | utf-8-sig，制表符分隔，同 CSV |
| | `epub` → `小册子.epub` | `pandoc 说明.md -o 小册子.epub --metadata title=说明小册子`；pandoc 缺失/失败则跳过 |
| 图片 | `png1` → `图1.png` | PIL 240x160 彩色矩形+文字（横向） |
| | `jpg2` → `图2.jpg` | PIL RGB 200x300（**竖图**，quality=90；与图1方向不同便于校验多图→PDF 页序） |
| | `webp3` → `图3.webp` | 220x140，WEBP |
| | `bmp4` → `图4.bmp` | 200x120，BMP |
| | `gif5` → `图5.gif` | 180x120，GIF |
| | `tif` → `图集.tif` | 可选，2 帧 TIFF（160x100） |
| | `transparent_png` → `透明.png` | RGBA 200x200，角点全透明，含半透明矩形（回读确认 RGBA 与角点 alpha=0） |
| | `photo_jpg` → `照片.jpg` | PIL 写 EXIF（Make=TestCamera、Model=B2+ Sample Camera、DateTime=2026:12:28 12:00:00、ImageDescription=B2+ acceptance sample），回读校验 Make 一致 |
| 音视频 | `wav` → `声音.wav` | 标准库 wave：1 秒 440Hz 正弦，16bit/44.1kHz 单声道 |
| | `mp4` → `视频.mp4` | ffmpeg lavfi：`testsrc=size=320x240:rate=15` + `sine=frequency=440`，`-t 1.5`，libx264 yuv420p + aac，`-shortest` |
| | `long_mp4` → `长视频.mp4` | 额外样本：6 秒 640x480@30（testsrc2，失败改 testsrc），B7 取消测试用 |
| 压缩包 | `zip` → `样本.zip` | zipfile 含两个中文名文本（内容见 `ARCHIVE_FILES`） |
| | `7z` → `样本.7z` | `E:\7-Zip\7z.exe a -t7z …` 打同样两个中文名文本；7z 缺失/失败则跳过 |
| | `pack_src` → `打包源.txt` | 打包用例的单文件源 |
| 边界 | `cn_space_txt` → `中文 空格 名称.txt` | 中文文件名含空格 |
| | `empty_txt` → `0字节.txt` | 0 字节 |
| | `broken_docx` → `损坏.docx` | `PK\x03\x04` + 确定性随机字节（损坏的 OOXML 包，Word/LibreOffice 均无法解析） |

样本缓冲目录 `samples\basic\_stage_zip` / `_stage_7z` 在使用后即删除。`ARCHIVE_FILES` 与 `EXIF_*` 常量同时被 `run_tests.py` 引用来做内容断言。

---

## 3. run_tests.py —— 验收流程

每个用例：

1. 运行前**只删除并重建** `samples\out\<case_id>\`（安全校验：必须是 `samples\out` 的直接子目录且名字等于用例 id）；
2. 走 `core.runner.ConversionRunner`（与 GUI 相同的 `start(jobs, target, merge)` → 后台串行线程 → 自动降级 → `_install_output` 原子落盘），等待 `join(timeout)`；**唯一例外 C02**：按用例要求绕过注册表链，直接取 `id='libreoffice'` 的实例、构造 `JobContext` 调 `convert`，并用 `ConversionRunner._install_output` 同步落盘；
3. 用真实库重新打开产物校验（不是只看文件存在）：
   - PDF：`pymupdf`（`fitz`）打开、页数、文本/页面尺寸；
   - 图片：Pillow 完整 `load()`、`format`、`mode`、`size`，透明→JPG 额外检查白底角像素；
   - xlsx：`openpyxl`（read_only/data_only）；csv：标准库 `csv` + `utf-8-sig`；json：`json` + 原文中文/`\u` 检查；xml：`ElementTree`；
   - docx：`python-docx`；zip：`zipfile`；音视频：`ffprobe -show_entries format=duration,format_name:stream=codec_type,codec_name,duration -of json`；
4. 记录：用例 id/名称、期望引擎（`registry.engines_for(src,target)` 第一个的 `name`；C02 记为 LibreOffice）、实际 `job.engine`、`job.status`、`job.message`、每个 Job 的 src/target/outputs/extras、输出文件路径与字节大小（目录则列出递归文件）、校验细节、备注、耗时、Runner 快照（finished/running/is_busy/cancelled/total/index/overall）、日志末尾 25 行（JSON）；
5. 任何异常都被 `try/except` 捕获：该用例记 `FAIL`（含错误与校验细节），套件继续；整例外层再兜底一次。

### 3.1 超时与防卡死

- 普通用例 Runner `join` 上限 **120s**（`DEFAULT_TIMEOUT`）；C01/C03/C05（Office COM 首选）**150s**；C06/C15（LibreOffice 出图/出 PDF）**180s**；B3（队列里两个 docx→pdf，每个都可能先等 Office COM 超时）**330s**。
- 产品侧 `office_com.convert` 已在独立线程中执行 COM，默认 `ctx.config['com_timeout_seconds']=90`；超时会杀掉**本次新启动**的 WINWORD/EXCEL/POWERPNT 并抛中文 `ConversionError`，Runner 随即降级到 LibreOffice。**判定**：C01/C03/C05 以最终产物为准，实际引擎如实记录——Office COM 正常时记 `MS Office (COM)`（2026-12-28 用 C 盘 Medium venv 实测 C01/C03/C05 均 4–6 秒内由 MS Office (COM) 成功，未触发降级）；若 COM 超时/失败则由 LibreOffice 完成，记 `LibreOffice` 并备注“首选 MS Office (COM) 未完成，由备用引擎完成”，**不算 FAIL**。
- C02 直调 LibreOffice 时给 `JobContext.config['timeout_seconds']=120`，`soffice.com` 子进程最多 120s。
- B7 取消：`start` 后 300ms `cancel()`，`join(60)`；要求结束后无 `.~fmtconv_*.part`、无本任务 `tmp/<jobid>_*` scratch；`job.status` 接受 `cancelled`（已取消）或 `success`（300ms 内已完成，如实记录）。
- 若 Runner 超时仍未结束：`ctx.run` 会 `cancel()` + `join(10)`，然后抛 `AssertionError` → 该用例 FAIL，继续下一个（Runner 线程为 daemon；产品侧 COM 已无全局锁阻塞后续任务）。若 Runner 卡死且线程未退出，进程退出时 daemon 线程不会阻止退出；**脚本不会主动杀 Office/LibreOffice 进程**（避免误伤用户窗口；产品引擎只清理自己新启动的 Office PID）。

### 3.2 用例覆盖：26 项矩阵 → 40 个引擎用例 + 9 个边界（49）

| 矩阵 # | 用例 id | 转换 | 期望引擎（按 registry 实际取） | 校验要点 |
|---|---|---|---|---|
| 1 | C01 | docx→pdf | MS Office (COM)（可回退 LibreOffice） | fitz 页数 ≥1；文本含「测试」或「格式转换」；回退时备注、不算 FAIL |
| 2 | C02 | docx→pdf 仅 LibreOffice | 直调 `id=libreoffice` | fitz 页数 ≥1、文本含关键词；记录方法 `direct_engine` |
| 3 | C03 | xlsx→pdf | MS Office (COM) → LibreOffice | fitz 页数 ≥1；文本含「张三」或「12」 |
| 4 | C04a / C04b | xlsx→csv / csv→xlsx | 数据引擎（可 LibreOffice） | csv / openpyxl 读回：张三、李四、12、34 齐全；xlsx 另查表头/行数 |
| 5 | C05 | pptx→pdf | MS Office (COM) → LibreOffice | fitz 页数 ≥2、文本含「幻灯片」；≠2 时备注 |
| 6 | C06 | pptx→png | LibreOffice | PNG 数量 ==2；PIL 打开、format=PNG、size>0 |
| 7 | C07 | pdf→png | PyMuPDF | 数量 ==2；PIL 打开、PNG、size>0 |
| 8 | C08a / C08b | pdf→txt / pdf→md | PyMuPDF / MarkItDown（md 可回退 PyMuPDF） | 非空；含「Hello PDF」或「测试」 |
| 9 | C09 | 多图→PDF（`merge=True`，队列 [图1.png, 图2.jpg]） | Pillow / img2pdf | 两个成员同一产物；1 个 PDF；fitz 页数 ==2；**第 1 页横向、第 2 页竖向**（200x300 竖图），证明页序=队列序；输出同一路径断言 |
| 10 | C10 | PDF 合并（`merge=True`，[报告.pdf, 报告2.pdf]） | PyMuPDF | 1 个 PDF；页数 ==4；四页文本顺序 Hello PDF / Second page / Hello PDF / Second page |
| 11 | C11 | PDF 拆分（`pdf_split`） | PyMuPDF | 2 个 PDF；每个 1 页；先后含 Hello PDF / Second page |
| 12 | C12a / C12b / C12c | docx→md / html→md / pdf→md | MarkItDown | 非空+可读关键词；**强制断言实际引擎 == "MarkItDown"**（回退到别的引擎则 FAIL，便于暴露 MarkItDown 失效） |
| 13 | C13 | epub→md | MarkItDown（可回退 Pandoc） | 非空；epub 样本缺失则 SKIP |
| 14 | C14a / C14b | md→docx / md→html | Pandoc | docx 用 python-docx 读段落；html 文本含「说明/格式转换/测试」；断言实际引擎 == Pandoc |
| 15 | C15 | md→pdf | Pandoc（内部 Pandoc→docx→LibreOffice） | fitz 页数 ≥1、中文关键词；断言实际引擎 == Pandoc |
| 16 | C16a–C16e | csv→json / json→xlsx / xlsx→json / csv→xml / xml→csv | 数据引擎 | 各库读回与源比对值一致；json 原文含「张三」且**无 `\u` 转义序列**；xml 用 ElementTree 解析（兼容 `<field name>` 或直接子元素） |
| 17 | C17a / C17b / C17c / C17d | jpg→png / png→webp / bmp→jpg / 透明 png→jpg | Pillow / img2pdf | PIL 打开、format 正确、与源图尺寸一致；透明→JPG 额外要求 RGB 且透明角点合成后接近白 (≥245) |
| 18 | C18 | jpg→compress | Pillow / img2pdf | 输出 JPEG、尺寸不变、可打开；记录体积变化（含百分比）；若未变小仅备注、不 FAIL |
| 19 | C19 | mp4→mp3 | FFmpeg | ffprobe 可读、有音频流且无视频流、时长 1.0–2.5s |
| 20 | C20a / C20b | wav→mp3 / mp3→flac（用 C20a 产物） | FFmpeg | ffprobe 可读、音频流、时长合理；C20b 以 `samples\out\C20a\声音.mp3` 为源，缺失（C20a 失败或 --fast）则 SKIP |
| 21 | C21 | mp4→gif | FFmpeg | 非空；PIL 打开 GIF、帧数 ≥1、尺寸>0 |
| 22 | C22 | mp4→mkv | FFmpeg | ffprobe 可读、有视频流；记录编码/时长 |
| 23 | C23a / C23b | zip 解压 / 7z 解压（`extract`） | 7-Zip | `job.outputs[0]` 为目录；递归含两个中文名文本且**内容与 make_samples.ARCHIVE_FILES 一致** |
| 24 | C24 | 打包 zip（`打包源.txt`→`zip`） | 7-Zip | zipfile 打开；内含 打包源.txt 且字节与源文件一致 |
| 25 | C25 | 图片 EXIF→md | MarkItDown | 照片.jpg 不存在则 SKIP；存在则运行并要求成功且 md 命中 EXIF 标记（Make/Model/DateTime/Description，或字段名 Make/Model/DateTime）；MarkItDown 0.1.10 原始版本无 exiftool 时图片返回空文本，现由引擎内 Pillow 本地 EXIF 兜底（无 AI/联网） |
| 26 | C26 | msg→md | MarkItDown | 恒 SKIP：无法生成 .msg 样本（不伪造） |

边界（`B1`–`B9`，同样记录/校验；B3/B7 属重型，`--fast` 跳过）：

| id | 内容 | 判定 |
|---|---|---|
| B1 | 把 `中文 空格 名称.txt` 复制到 `samples\out\B1\边界 中文 目录\`，txt→md 输出到该中文+空格目录 | success；输出位于该目录；md 非空含「中文/空格」 |
| B2 | 干净目录预置 `图1.jpg`（占位字节 + sha256），再跑 图1.png→jpg | success；原文件字节/哈希不变；`job.outputs[0]` 指向新文件且名字为 `图1 (1).jpg`（或含 `(1)`）；新文件 PIL 可开 |
| B3 | 队列 `[损坏.docx→pdf, 测试 文档.docx→pdf]`，一次 Runner 跑完 | 第 1 个 `failed`、message 非空且含中文；第 2 个 `success` 且 PDF 页数 ≥1；无 `.~fmtconv_*.part` 残留 |
| B4 | `0字节.txt`→md | `failed`；message 含「空」；无产物（Runner 在进入引擎前即拒绝 0 字节） |
| B5 | 输出目录生成 8 个不同内容 txt（批量一…八），一次 Runner 串行 txt→md | `runner.finished=True`、`is_busy=False`、`total=8`、8 个全 `success`、8 个各自不同的 md 且内容含编号、`overall=1.0` |
| B6 | 混合类型共同目标 | **断言 `registry.common_targets(['mp3','png']) == []`**（PASS 条件）。同时记录说明项：`common_targets(['png','csv'])` 实测为 `['md','pdf']`（png→md/pdf、csv→md/pdf 均为名实相符的可用引擎），属真实共同目标、**不计 FAIL**。zip 已不进普通目标下拉（`extra_targets` 已移除）。 |
| B7 | 长视频.mp4→webm：start 后 300ms `cancel()`，`join(60)` | 60s 内结束（`finished=True`、`is_busy=False`）；`job.status ∈ {cancelled, success}`；无 `.~fmtconv_*.part`、无本任务 `tmp/<job.id>_*` scratch；cancelled 时 outputs 为空；过快的 success 如实备注 |
| B8 | `samples\out\B8\第1层中文目录\…\第8层中文目录\图1.png` 跑 png→jpg | 成功且 PIL 校验尺寸；若失败但 message 为清晰的路径长度类中文错误，按验收清单「正常或清晰报错」记 PASS 并备注，否则 FAIL |
| B9 | ① 输出目录 `新 建输出 目录\更深 一层`（不存在）→ Runner 应自动创建；② `output_dir=""` → 应输出到源文件所在目录 | ① success、目录被创建、产物在其内且 PIL 校验；② success、输出父目录 == 源文件目录（在 `samples\out\B9\源目录 测试\` 内，不写回 `samples\basic`） |

> 关于 B6 的说明：`png` 与 `csv` 在注册表里确实有共同目标 `md`（MarkItDown 两者都支持）与 `pdf`（图片引擎 png→pdf、Office/LibreOffice csv→pdf），所以「混合类型必无共同目标」这一假设对 png+csv 不成立；这不是设计缺陷。真正无交集的组合用 `mp3 + png` 验证（mp3 只有音频目标，png 无音频目标；zip 已不在普通下拉）。

### 3.3 FAIL / SKIP 判定约定

- `SKIP`：缺少必需样本（样本生成跳过或文件被删）、用例前置依赖缺失（如 C20b 依赖的 C20a 产物不存在）、或 `--fast` 跳过重型用例、C26 固定 SKIP。`SKIP` 不计失败，但会在报告「跳过项」中逐条列原因。
- `FAIL`：产物校验不满足、引擎链无可用引擎、Job 失败/超时、实际引擎不符合用例明确要求（仅 C12a/b/c 要求必须 MarkItDown、C14a/b 与 C15 要求必须 Pandoc）、B6 断言不成立等。报告「失败详情」会给出错误、期望/实际引擎、校验细节、备注、各 Job 状态/消息、异常堆栈（截断）与 Runner 日志末尾。
- 引擎回退（C01/C03/C05 由 LibreOffice 完成）**不算 FAIL**：记录实际引擎并在备注里说明首选未完成。
- 任何 FAIL → 退出码 1；否则 0。

---

## 4. 报告字段

`验收记录.json` 顶层（节选）：

```text
title, generated_at, root, samples_basic, samples_out,
mode ("full"/"fast"), fast, only, partial, duration_s, exit_code,
stats: { all: {total,PASS,FAIL,SKIP}, engine: {...}, boundary: {...} },
versions: { python, python_implementation, platform, executable,
            engines: [{id,name,priority,available,version,reason,caps_count}],
            libraries: {pymupdf, pillow, openpyxl, python-docx, python-pptx, markitdown,
                        img2pdf, pywin32, pypdf, beautifulsoup4, lxml} },
sample_generation: { count, notes, skipped },
cases: [ { id, name, section, heavy, result, target, expected_engine, actual_engine,
           method ("runner"/"direct_engine"/"registry_check"/"runner_cancel"),
           case_dir, source, jobs: [{id,src,src_name,target,status,engine,message,outputs,extras}],
           outputs: [{path,is_dir,size,files:[{path,rel,size}]}],
           details, notes, skip_reason, error, error_traceback, duration_s,
           runner: [{tag,target,merge,timeout_s,elapsed_s,finished,running,is_busy,cancelled,
                     total,index,overall, ...}],
           logs_tail, extra } ],
failures: [...], skips: [...]
```

`验收记录.md` 包含：标题、生成时间/模式/耗时、统计表（引擎矩阵 / 边界 / 合计，PASS/FAIL/SKIP）、退出码说明、环境与工具版本（引擎版本表 + Python 库版本）、样本生成情况、引擎矩阵逐项表（用例/结果/引擎/产物/说明）、边界逐项表、跳过项、失败详情（无则写“无”）。

---

## 5. 维护

- 修改样本内容/名称：改 `make_samples.py` 的常量与生成函数，并同步调整 `run_tests.py` 中对应关键词断言；`ARCHIVE_FILES`、`EXIF_*` 是跨文件共享常量。
- 新增用例：在 `run_tests.py` 写 `def cXX(ctx): ...`（用 `ctx.sample/ctx.expect/ctx.run/ctx.succeed/ctx.one_output/ctx.require/ctx.detail/ctx.note/ctx.skip`），再在 `CASES` 或 `BOUNDARY` 追加 `Case(id, 名称, 分类, 函数, heavy=...)`；`--list` 会自动列出。`run()` 返回 `(jobs, runner)`，超时/异常由上下文统一处理。
- 报告中的引擎数据来自 `core.registry.engines_info(refresh=True)`，是测试结束时的快照；测试过程中引擎文件若被其他窗口改动，以每项 `runner` 日志与 `job.engine` 为准。
- 安全边界：`make_samples.py` 仅删除重建 `samples\basic`；`run_tests.py` 仅删除 `samples\out` 下本脚本自己的用例 id 目录。不要把它们改成清理整个 `samples\out` 或项目根，以免误删其他窗口/用户产物。

---

## 6. v1.1 验收（`run_tests_v11.py`，2026-12-28 追加）

v1.1 新增：本地 OCR（RapidOCR，引擎 `id='rapidocr'`）、PDF 工具（`core/pdf_tools.py` + `ui/pdf_tools_dialog.py`）、
YouTube→Markdown（`core/youtube.py` + `ui/youtube_dialog.py`）、队列记忆（`ui/_v11_helpers.py` + `queue_state.json`）、
Obsidian 库输出（`ConversionRunner._post_obsidian`，成功产出的 `.md` 额外复制到库）、可选 HEIC/HEIF/AVIF（`pillow-heif`）。

### 6.1 运行方式（重要：必须用 C 盘 Medium 完整性 venv）

项目内 `.venv` 已删除；`<工作区>` 目录为 **Low Mandatory Level**，工作区内的解释器/子进程会是 Low 完整性，
LibreOffice（以及其它需要读写普通文件的子进程）会失败。**v1 与 v1.1 验收都用**：

```powershell
$py = '<venv>\Scripts\python.exe'
& $py '<项目目录>\app\tests\run_tests_v11.py'            # 全量（A–H，含 v1 回归 R1）
& $py '...\app\tests\run_tests_v11.py' --list                                   # 只列用例（不运行）
& $py '...\app\tests\run_tests_v11.py' --only O1,P3,Y4                          # 只跑指定用例（报告标记“部分运行”）
& $py '...\app\tests\run_tests.py'                                              # v1 回归可单独跑（全量 49 项）
```

- venv 依赖：`pymupdf`、`pillow`、`pillow-heif`、`openpyxl`、`python-docx`、`python-pptx`、`markitdown`、`img2pdf`、
  `pywin32`、`pypdf`、`psutil`、`beautifulsoup4`、`lxml`、`tkinterdnd2`；OCR 另用 `<工作区>\视频分析\.venv-ocr`
  （`rapidocr_onnxruntime`，由 `engines/rapidocr_engine.py` 通过 `_rapidocr_worker.py` 子进程调用，不联网）；
  本机 ASR 用 `<工作区>\工具\asr\.venv\Scripts\python.exe` + `工具\asr\asr.py`（SenseVoice 首选、faster-whisper 本地兜底）。
- 退出码：**有任何 FAIL，或 `config.json` 未能恢复为测试前原值 → 1；否则 0**（SKIP 不算失败）。
- 每个用例 `try/except`，单个失败/异常不会中断整套；控制台逐项 `[PASS]/[FAIL]/[SKIP]`，最后按 A–H 分段统计。

### 6.2 产物与安全边界

- 报告（每次覆盖）：`app\tests\验收记录_v11.md`、`app\tests\验收记录_v11.json`。
- 用例输出：`samples\out_v11\<case_id>\`（运行前只清空本脚本自己的用例 id 目录；不动 `samples\out\`、`samples\basic\`）。
- 临时夹具/日志：`<工作区>\tmp\b2p_v11_tests\<case_id>\` 与共享 `_fixtures\`（每次运行前清空，结束后清理 `_fixtures`）。
- **不修改任何 core/engines/ui 代码**；不碰 `日报\日报`、`code\`、`.git`。
- `config.json`：D1–D3 用 `core.config.update` 临时写入 `obsidian_enabled/obsidian_vault_dir/obsidian_subdir`，
  `finally` 中**按测试前原始字节写回**并 `config.reload()`，随后回读逐字节/逐项校验；主流程结束再兜底校验一次
  （`Config restored` 写入报告；失败会使退出码为 1）。测试期间不修改 `network_allowed/ai_enabled`。
- 唯一联网：R1 调用的 v1 回归（其用例不联网）与 **Y5**（按用例显式 `network_allowed=True` 对真实 YouTube 做一次 25s 超时验证，
  只记录本机风控/网络限制，预期 SKIP）。Y4 的 yt-dlp 三阶段全部由本地夹具响应（无网络），只有本机 ASR 子进程是真实调用（本地、无云端）。

### 6.3 用例清单（29 项 = A–G 28 项 + R1 v1 回归）

| 组 | 用例 | 内容 / 断言要点 |
|---|---|---|
| A OCR | O1 / O2 / O3 / O4 | ① Pillow+`msyh.ttc` 白底黑字「格式转换测试 2026 本地 OCR」→ Runner `png→txt`（O1）/`png→md`（O2）：`job.engine` 含 `RapidOCR`，文本命中「格式/测试/OCR」中 ≥2 个；O2 中 MarkItDown 对无 EXIF 图片失败后回退 RapidOCR（日志可见）。② 扫描件 PDF（fitz `insert_image` 放中文图、`insert_text` 不用；**先断言 `get_text` 全空**）→ Runner `pdf→txt`：注册表链 `[PyMuPDF, RapidOCR…]`，日志显示 PyMuPDF 因无文本层失败后由 RapidOCR 完成，文本含中文关键词。③ 纯白 600×200 图 → `txt`：`failed`、`message` 非空含中文且含「未识别」、无产物/半截文件。 |
| B PDF 工具 | P1–P8 | 直接调用 `core.pdf_tools`（夹具：fitz `china-s` 生成 3 页中文 PDF，每页含「第1页/第2页/第3页」）：**P1 压缩** fitz 打开页数=3、三页文字仍在、记录原/新大小与 ratio（不强制变小）；**P2 旋转 90°** 每页 `page.rotation==90`、文字仍在；**P3 中文水印**「内部资料保密」每页 `get_text`/`search_for` 可检出（若全不可提取则按用例允许条件只要求可打开/页数/原文仍在并如实记录），空与纯空白水印抛中文 `PdfToolError` 且不建目标文件；**P4 AES-256 加密**（测试密码 `TestPass!2026`）pypdf `is_encrypted=True`、`/Encrypt` 为 `/V=5 /R=6 /AESV3`、错密码 `decrypt` 返回 0/失败、正确密码可解密且读回 3 页与「第1页」文字（并 fitz `needs_pass`/`authenticate`）；**P5 解密** 用 P4 产物 → pypdf 非加密、3 页、文字一致（若 P4 产物不存在则 SKIP 依赖）；**P6 提取 "1,3"** 返回 `[0,2]`、2 页文字=第1/第3页；**P7 重排 "3,1,2"** 返回 `[2,0,1]`、3 页顺序=第3/第1/第2页；**P8 错误路径**：不存在输入、越界页（提取 1,5 / 重排 4,1,2）、源=目标（源 sha256/大小不变）、错误密码、空水印 → 均中文 `PdfToolError`、不应存在的输出未创建、无 `*.tmp.pdf` 残留。 |
| B UI | P9 | 隐藏 Tk root 下 `open_pdf_tools_dialog` 实例化 `PdfToolsDialog`：标题含「PDF 工具」、`_OPS` 含 compression/rotate/watermark/encrypt/decrypt/extract/reorder 七项；只实例化不点击，随后 destroy。 |
| C YouTube | Y1–Y3 | **Y1** `parse_video_id` 正例：watch / youtu.be / shorts / live / music / embed / 带参数 / 纯 11 位 ID / 前后空白 / 无协议域名；反例：空、外域、缺 ID、10 位/短 ID、ftp 协议、非链接、非文本 → 中文 `ValueError`。**Y2 联网闸门**：monkeypatch `core.youtube._run`/`resolve_exe` 为“被调用即失败”；`network_allowed=False`/未传/None/`"yes"`/`1` 五种入参都必须在任何子进程前抛 `YouTubeError` 且消息含「联网功能已关闭」；调用计数 0、输出目录未创建；并检查 `config.json` 原始与 `config.load()` 的 `network_allowed=false`、`ai_enabled=false`。**Y3 字幕解析**：SRT（BOM/CRLF、`<c>/<i>`、`&amp;`、滚动重复）与 VTT（WEBVTT/NOTE/STYLE、行内时间戳、align 设置、重复行）→ 期望清洗去重后的纯中文段落；空/无时间轴→`""`；无标签/实体/时间轴残留。 |
| C YouTube | Y4 | 本地 ASR 链路：`yt-dlp` 三阶段用夹具（metadata JSON、字幕命令空、音频命令把 `tmp\b2p_yt_test\asr_real\short_speech.wav` 复制为 `<id>.wav`），ASR 分支调用**真实** `_run`（超时上限 240s 由测试夹具收紧）；断言返回 `method=="本地 ASR"`、`engine=="SenseVoice"`、Markdown 含「获取方式：本地 ASR（SenseVoice）」「## 正文」与中文正文（命中 天气/公园/散步/今天/一起 之一）、`transcript_chars>=2`、ASR 命令为本机 `yt.ASR_PYTHON + asr.py` 且 rc=0、日志含「未使用任何云端转写」。若本机 ASR 工具/夹具缺失则 SKIP。 |
| C YouTube | Y5 | 真实 YouTube（`jNQXAC9IVRw`）：`network_allowed=True, timeout=25` 只跑一次；若成功则校验 Markdown 非空记录 PASS；若失败（本机预期为 “Sign in to confirm you're not a bot” 风控/网络限制）：断言异常为 `YouTubeError`、消息含中文且含风控/网络/超时/视频不可用等清晰说明、输出目录无半截文件、`tmp` 无 `youtube_<id>_*` 残留 → 记 **SKIP（环境限制）** 并在 `extra.error` 保存错误/`stderr` 摘要；若提示不清晰或留下半截文件则 FAIL。 |
| C UI | Y6 | `ui.youtube_dialog.open_youtube_dialog/YouTubeDialog` 可 import；隐藏 root 实例化（**已拦截 messagebox，不真的弹窗**）；`network_allowed=False` 时 `_network_enabled=False`、`btn_start` 为 disabled、初始化提示含「联网功能已关闭」；不点击任何按钮、不联网、随后关闭销毁。 |
| D Obsidian | D1 / D2 / D3 | 临时改 config（`obsidian_enabled=True, obsidian_vault_dir=<tmp vault>, obsidian_subdir='格式转换'`）。**D1** Runner `docx→md`：`job.outputs[0]` 为正常 md 输出，`job.obsidian_copies` 恰 1 个，位于 `vault\格式转换\<同名>.md`，内容与输出**逐字节一致**、Markdown 可读、job.message 或日志含 Obsidian 复制记录。**D2** 启用时 `png→jpg` 成功但 `obsidian_copies==[]` 且 vault 子目录保持为空；`obsidian_enabled=False` 时 `docx→md` 成功但也 `obsidian_copies==[]`。**D3** vault 目录不存在：任务仍 `success`、不复制、不自动创建 vault、Runner 日志含 `[Obsidian] 库目录不存在，跳过复制` 警告。每个用例退出 with 时按原始字节恢复 config 并回读校验。 |
| E 队列记忆 | Q1–Q4 | **Q1** `build_state_items`：剔除 `success` 与空 `src`，保留 queued/failed/running/cancelled 的顺序与 `target/output_dir/status`，空 target 用 `default_target` 兜底。**Q2** `save_queue_state`/`load_queue_state`：自动建父目录、返回条数、UTF-8 中文不转义（`ensure_ascii=False`）、JSON 与 items 完全一致、无 `queue_state.json.*.tmp` 残留、往返一致；混合损坏条目（非 dict/空 src/非字符串 src）跳过，非字符串 target/output_dir 归空、status 小写、缺失 status→queued、src 去空白。**Q3** 全 success → `build_state_items==[]`；`save_queue_state([])` 返回 0 并删除已有 state；`delete_queue_state` 对不存在文件连续调用不报错。**Q4** `load_queue_state` 对损坏 JSON/顶层非列表/空文件返回 `(True,[],True)`、不存在返回 `(False,[],False)`；并用替身对象执行**真实** `MainWindow._restore_queue_state`：success、missing 源文件、重复路径（`QueueModel.add_job` 去重）、空 src/非 dict 均跳过，只恢复 1 个 queued 任务且保留 target/output_dir，状态栏「已恢复上次未完成的 1 个任务」；损坏 state 被忽略并删除且记日志；源文件全缺失时清理 state 并记「源文件均已不存在」。 |
| F HEIC | F1 | `pillow_heif.register_heif_opener()` 后 Pillow 保存 160×120 HEIC → `registry.targets('heic')` 含 `jpg`、`image` 引擎版本串含 `pillow-heif`；Runner `heic→jpg` 成功，产物 PIL 打开为 JPEG、尺寸恰为 160×120。 |
| G UI 集成 | G1 | `ui.main_window` import + 隐藏 root 下 `MainWindow()` 实例化（随后 `destroy()`，不调用 `_on_close`、不保存 geometry/queue state）：`_SCENES` 含「OCR 识别」且场景按钮列表含该按钮；存在 `_btn_pdf_tools`（文案「PDF 工具」）与 `_btn_youtube`（文案「YouTube→MD」）；`open_pdf_tools_dialog`/`open_youtube_dialog` 可 import；`_runner.is_busy()` 为 False。测试前后保存/恢复项目根 `queue_state.json`（若原本不存在则测试后删除）；不点击会联网的按钮。若 Tk 不可用则 SKIP。 |
| H v1 回归 | R1 | 用当前 venv 的 `sys.executable` 以子进程跑 `app\tests\run_tests.py` **全量（无 --only/--fast）**，600s 超时；断言退出码 0、v1 报告 `partial=false`、`FAIL=0`、统计与基线 `{total:49, PASS:48, FAIL:0, SKIP:1}` 一致（如不一致但退出码 0 且无 FAIL，则 PASS + R1 备注如实记录；有 FAIL 或退出码非 0 则 R1 FAIL）；v1 子进程 stdout/stderr 存 `tmp\b2p_v11_tests\R1\`。**注意：v1 回归会由 `run_tests.py` 自身重建 `samples\basic\`、`samples\out\` 并覆盖 `app\tests\验收记录.md/.json`**。 |

### 6.4 已知环境限制 / 预期 SKIP

- **Y5 真实 YouTube**：本机实测被 YouTube “Sign in to confirm you're not a bot” 风控拦截（yt-dlp 可能同时报 HTTP 403/超时），按环境限制记 **SKIP**（不是 FAIL、不是 PASS）；错误/`stderr` 摘要写入 v1.1 报告的跳过项 `extra` 与 JSON。
- **C26 msg→md**（v1 旧用例，随 R1 回归一起统计）：无法生成 .msg 样本 → v1 侧 SKIP（不阻塞）。
- 其余用例在依赖就绪时应为 PASS；缺少 ASR 夹具/工具、P4 产物、Tk 不可用、pandoc/7z/LibreOffice 缺失等会导致对应 SKIP 或 FAIL（报告会写明原因）。
- P5 依赖 P4 的加密产物 `samples\out_v11\P4\三页中文_加密_AES256.pdf`；用 `--only P5` 单独跑会 SKIP。
- Q4 不创建 Tk：直接以最小替身对象调用 `MainWindow._restore_queue_state`，仍覆盖了真实恢复逻辑（success/缺失/重复条目跳过由替身 `queue_model.add_job` 与真实方法共同完成）。

### 6.5 报告字段（`验收记录_v11.json`）

顶层：`title, generated_at, root, out_dir, tmp_dir, mode("full"/"partial"), only, partial, duration_s, exit_code, stats{all, sections}, versions{python, executable, platform, engines[], libraries{}}, config{network_allowed, ai_enabled, obsidian_enabled, restored_to_original, note}, v1_regression{ran, result, exit_code, stats, failures, skips, skip_reasons, elapsed_s, generated_at, mode, partial, executable, report_md, report_json, baseline, baseline_match, error}, cases[], failures[], skips[]`。
每个 case：`id, name, section, section_title, result, method, target, expected_engine, actual_engine, case_dir, tmp_dir, source, jobs[{id,src,src_name,target,status,engine,message,outputs,extras,obsidian_copies}], outputs[{path,is_dir,size,files}], details[], notes[], skip_reason, error, error_traceback, duration_s, runner[], logs_tail[], extra{}`。
`验收记录_v11.md` 包含：生成时间/模式/退出码、A–H 统计表、**v1 回归结果（退出码/统计/与基线对比/失败与跳过项/报告路径）**、配置与隐私（config 恢复逐字节校验、联网范围）、环境与工具版本（引擎版本表 + Python 库版本）、A–H 逐项表（用例/结果/方式与引擎/产物/说明）、跳过项、失败详情（错误/校验/任务/堆栈/extra/日志末尾）。
