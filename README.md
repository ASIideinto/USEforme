# USEforme — 审阅文本汇总工作台

从多份被不同人审阅过的文件中，把**标红文字**、**审阅批注/备注**抽取出来，汇总成一个 Excel，并支持从 Excel 点击跳转回工作台预览中对应的原文位置。

当前版本支持 **EdrawMax `.eddx`**（按图例分类 + 标红文字 + 备注信息）、**Word `.docx`**（批注 + 修订模式 + 标红文字）和 **PDF `.pdf`**（批注/高亮 + 红色文字）。

## 功能全景

| 能力 | 说明 |
| --- | --- |
| 多格式抽取 | `.eddx` / `.docx` / `.pdf` 三类文件的标红、批注/备注、修订（Word）自动抽取 |
| 批注去重与聚类 | 批注重复文案归组 + 近似表述相似聚类（严格/标准/宽松三档阈值） |
| 定位跳转 | 明细 ↔ 预览双向高亮定位；Excel 跳转链接一键打开并定位原文 |
| Word 修订 | 修订模式（`w:ins`/`w:del`）抽取 + 标记/原稿/终稿三视图 |
| 批注线程 | 解析 `commentsExtended.xml` 的批注回复关系，明细按「主批注 + 回复」展示，合并 docx 时保留线程层级 |
| 新增批注 | Word 预览中选中文字 → 填写批注人/内容 → 写回为规范 Word 批注并另存副本（原文件不变） |
| 审阅流转 | 批注处理状态（待处理 / 已处理 / 需复核）可按状态筛选、本地持久化，并显示处理进度条 |
| 多人对比 | 多份 Word 段落对齐对比，快速找出「多人共同关注」段落 |
| 导出 | Excel 汇总 / 离线单文件 HTML 工作台 / 审阅简报，均支持脱敏 |
| 工程化 | `start.bat` 一键启动 + `scripts/sync_bundle.py` 离线包同步 + `scripts/build_exe.py` 免 Python 绿色版 exe 打包 + `scripts/smoke_exe.py` 干净环境冒烟 + 223 项 `unittest` 回归测试 |

**当前状态**：功能已完整落地，223 项回归测试全绿，代码托管于 GitHub（`ASIideinto/USEforme`）。详见下文各小节。

## 功能

- 多文件上传 / 选择（`.eddx`、`.docx`、`.pdf`）
- `.eddx`：ZIP + XML 解析，提取页、形状、文本、字体颜色、填充/边框色、坐标
- 自动识别文件内的**图例**（图例色块 + 文字），按填充色给每个形状分类：
  前提条件确认 / 自动动作 / 启动过程中小阶段名称 / 手动操作 / 待确定状态或参数 / 备注信息 / 主要阶段名称
  （识别不到时回退内置默认色表）
- **分类置信度标记**：每个形状/记录带 `categorySource`（`legend` 精确命中图例 / `near` 近似颜色匹配 / `default` 内置默认色表 / `shared` 共用其他文件图例 / `shared-near` 共用图例的近似匹配 / `manual` 手动或模板指定 / `none` 未分类）。`near` / `default` / `shared-near` 为**低置信度**：预览里对应图形显示**黄色虚线描边**、明细徽章显示虚线边框加 `?`，鼠标悬停提示原因，方便人工复核；手动改分类或套用模板后转为高置信度
- **批量 EDDX 共用图例**：上传多份 EDDX 时，若某份没识别到自己的图例（会回退内置色表），会自动借用同目录其他 EDDX 的图例（仅当其他文件的图例唯一一致时生效，图例冲突时不猜测，避免误分类）
- **手动分类**（点击预览中的图形弹出分类浮层，可输入新分类或清除恢复自动识别；结果存 `classifications.json`，按文件保存，重启不丢）
- **分类模板**（页面右上角「分类模板」）：
  - 把当前 EDDX 的分类规则保存为模板：记录「填充颜色 → 分类」的规则（图例为准、同色冲突自动忽略；手动改过分类的图形只作形状规则，不冲掉颜色规则）与手动分类（按图形 ID）
  - 勾选「新上传的 EDDX 自动套用」后，新上传的 EDDX 自动套用该模板（上传提示条会显示套用了多少图形）；模板存 `category_templates.json`，可删除
  - 模板可一键「套用到当前文件」或「套用到所选 EDDX」；已有手动分类优先，不被模板覆盖
- **复制分类到其他文件**：把当前 EDDX 已确定的分类（自动 + 手动）按图形 ID 与填充颜色复制到所选或其他全部 EDDX
- `.docx`：解析 `word/document.xml` 与 `word/comments.xml`
  - **批注**：批注内容、批注人、批注时间、锚定原文（commentRangeStart/End 范围内的文字）及所在段落
  - **批注线程（回复）**：解析 `word/commentsExtended.xml` 的 `w15:commentEx`（`w14:paraId` / `w15:paraIdParent` / `w15:done`），把回复与主批注关联起来；记录新增 `threadRoot` / `threadParent` / `threadDepth` / `threadReplies` / `threadDone`，明细中回复卡片缩进并显示「↳ 回复」「批注线程×N」「线程已解决」徽章，预览中主批注悬停提示会注明回复条数
  - **新增批注并写回 docx**（`POST /api/docx/comment`）：在预览（「修订标记」视图）中用鼠标选中一段文字，浮出「＋ 新增批注（N 字）」按钮 → 弹窗填写批注人（自动记住上次输入）与批注内容（Ctrl+Enter 保存）→ 在 `uploads/` 另存为 `{名称}_批注.docx`（重名自动追加 `_2`、`_3`；在批注副本上继续加批注仍沿用原名称，不会叠成 `_批注_批注`），原文件保持不变，保存后自动切换到新文件并高亮新批注
    - 写入规范 `w:commentRangeStart` / `w:commentRangeEnd` / `w:commentReference` 与 `word/comments.xml`；底稿原本没有批注时自动创建 `comments` 部件、关系条目与 `[Content_Types].xml` 声明；已有 `commentsExtended.xml` 时同步追加 `w15:commentEx`（新 `w14:paraId`），新批注与原有批注、回复线程并存
    - 选区以段落纯文本字符偏移定位（与预览块一致）：自动跳过修订删除的文字（`w:del` 不计入偏移）、裁掉首尾空白，跨多个 run 的选区自动拆分锚定且保留原 run 格式
    - 批注时间写入本地时间并带时区偏移（如 `2026-12-19T19:22:50+08:00`），工作台显示与当前时钟一致，Word/WPS 读取同一时刻；纯空白选区、超长内容（>2000 字）、越界偏移与损坏的批注部件会在接口返回 400 并说明原因，失败时不会留下半成品副本
  - **修订模式**（tracked changes）：抽取 `w:ins` / `w:moveTo`（修订-插入）与 `w:del` / `w:moveFrom`（修订-删除），记录修订人、时间、修订内容及修订后段落全文；被删除的文字不计入正文、标红和批注锚点
  - **标红文字**：红色系字体颜色（如 `#ff0000`），同一段落内相邻红字合并为一条
  - **批注重复文案汇总**：跨文件/同文件内相同批注文案（忽略空白）归为同一重复组；图形/文档正文/修订不做重复筛查
  - **相似批注聚类**：在重复组之上把表述略有差异的近似意见归为一组（如「运行太差」/「运行不好」：短句同上下文或长句高相似度；「同意」/「不同意」这类否定翻转不会合并），给出相似组编号、出现次数与全部表述
  - **相似阈值三档**：严格 / 标准 / 宽松（`strict` / `standard` / `loose`），在「抽取明细」面板底部切换；严格合并更少、宽松合并更多（接口加 `&similar=strict|standard|loose`），切换后立即重新聚类
- `.pdf`：PyMuPDF 解析，逐页提取
  - **批注**：高亮 / 下划线 / 波浪线 / 删除线 / 便签 / 自由文本 / 形状等注解的内容、批注人、批注时间、锚定原文与所在行上下文、高亮/批注矩形
  - **标红文字**：红色字体颜色（如 `#ff0000`），同一行相邻红字合并为一条，保留所在行上下文
  - 与 Word 批注一起参与**批注重复文案汇总**与**相似批注聚类**（同文案/近似表述跨格式也会归组）
- 左侧文件列表、中间预览（eddx 自绘页面 / docx 文档版式渲染 / pdf 按页图片 + 批注/标红浮层，支持缩放）、右侧抽取明细
- 筛选：全部 / 含标红 / 批注 / 相似批注 / 修订 / 备注信息 / 批注线程 / 待处理 / 已处理 / 需复核 + 关键词搜索（文本、批注、修订、批注人、ID）
- **批注处理状态（审阅流转）**：每条批注卡片可设置处理状态（待处理 / 已处理 / 需复核）与处理说明；状态保存在浏览器 `localStorage`，刷新或重新打开不丢失；明细面板顶部显示当前文件的批注处理进度条（已处理 / 需复核 / 待处理），可点击「待处理 / 已处理 / 需复核」筛选 chip 只看对应状态的批注；导出答复表时状态与说明随表输出
- 点击明细卡片或预览中的形状/批注锚点/修订文本/标红文本/PDF 浮层 → 双向定位并高亮（修订插入为蓝色下划线、删除为红色删除线）
- **Word 修订视图切换**：预览顶部提供 修订标记 / 原稿 / 终稿 三档
  - 原稿 = 拒绝全部修订（隐藏插入内容，删除内容按原文显示）；终稿 = 接受全部修订（隐藏删除内容，插入内容按正文显示）
  - 支持 URL 参数 `?file=...&rev=original|final`（离线快照同样有效）；在 原稿/终稿 下点击修订记录会自动切回「修订标记」再定位
- **对比审阅**（选中至少两份 `.docx` 后点击右上角「对比审阅」，或直接打开 `/?compare=1`）：
  - 按段落内容对齐多份 Word 文档（`difflib` 序列匹配 + 相似度动态规划配对），并排列出每份文档的段落文本
  - 每段下方列出该文档中的批注 / 标红 / 修订标记，点击标记关闭对比并跳回工作台预览定位原文
  - 「多人关注」= 同一段落至少两份文档都有标注（适合快速找出多位审阅人共同关心的问题）；「文本不同」= 对齐段落之间存在正文差异
  - 可按 全部段落 / 有标注 / 多人关注 / 文本不同 筛选；离线 HTML 快照同样内嵌对比数据
  - 当前对比仅针对 `.docx`；其他格式不参与
- **导出 Excel**：
  - `明细` 表（22 列）：序号、文件名、页、定位ID、类型、分类、原文全文、标红片段、标红颜色、批注内容、批注/修订人、批注/修订时间、锚定原文、修订内容、重复批注、相似批注、X/Y/宽/高、跳转链接、本地文件路径
  - `统计` 表：按文件 × 分类的数量汇总、含标红统计、**批注重复汇总**（重复组 / 批注内容 / 出现次数 / 批注人 / 涉及文件）、**批注相似聚类**（按出现次数排序：相似组 / 代表文案 / 出现次数 / 批注人 / 全部表述 / 涉及文件）、**Word 修订汇总**（按修订人统计插入/删除条数）
  - 「跳转链接」为工作台 URL（`/view?file=...&page=...&shape=...`，shape 即定位ID），在 Excel 中点击即可打开浏览器定位并高亮；「本地文件路径」为本地文件超链接备用
  - **导出脱敏**：勾选右上角「导出脱敏」（接口加 `&redact=1`）后，「本地文件路径」列留空且不带超链接，跳转链接保持不变
- **导出离线 HTML 工作台**（`/api/export_html` 或页面右上角按钮）：
  - 把当前勾选文件的抽取记录、预览数据（eddx 页面结构 / docx 段落块 / PDF 页面图）、内嵌的 Excel 汇总打包成**单个自包含 `.html`**（样式与脚本全部内联，无外部请求），双击即可离线打开
  - 离线快照中同样支持筛选、搜索、点击定位高亮；PDF 页面图以 JPEG 内嵌（2x 渲染），页面体积约为 PNG 的 1/4
  - 支持带参数定位：`审阅工作台_xxx.html?file=<文件名>&shape=<定位ID>`（与 `/view` 参数一致），可直接作为跳转链接分发；`&rev=original|final` 可指定修订视图
  - 脱敏导出（`/api/export_html?...&redact=1` 或勾选「导出脱敏」）时，快照内嵌的 Excel 同样隐藏本地绝对路径；内嵌数据本身不包含本地路径（PDF 页面图仍正常内嵌）
  - 局限：快照是静态副本，不能上传新文件；批注重复分组按导出时勾选的文件集合计算，离线取消勾选仅做显示过滤；「导出 Excel」按钮会下载内嵌的整份汇总表
- **导出审阅简报**（`/api/brief_html` 或页面右上角「导出简报」按钮；`/api/brief` 返回结构化 JSON）：
  - 一键生成单页 HTML 简报，把汇总提炼成可直接给负责人看的结论：顶部关键指标卡片（标注条目 / 含标红 / 批注 / 修订 / 审阅人）、文件概览、分类分布、按审阅人汇总、**高频相似批注 TopN**、重复批注、Word 修订汇总、**多人共同关注段落**（需至少两份 `.docx`）
  - 简报内容经过 HTML 转义，可安全离线打开 / 打印 / 转发
- **合并多人批注与修订到同一份 docx**（`/api/merge_docx` 或页面右上角「合并批注·修订」按钮）：
  - 场景：三个人各自审阅同一份 Word 文档、各存一份带自己批注/修订的 `.docx`，需要把所有批注与修订汇总回同一份文档
  - 至少勾选两份 `.docx`（非 docx 忽略）；**以列表第一份勾选的 docx 为底稿**（也可用 `?base=文件名` 指定），底稿的版式、图片、原有批注与其修订保持不动
  - 其余文件的每条批注按「段落文本精确匹配 → 相似度模糊匹配（≥0.75）→ 用批注锚定文字反查段落」重新定位到底稿：在对应文字处拆分 run 并插入 `w:commentRangeStart` / `w:commentRangeEnd` / `w:commentReference`，分配新的批注 ID，保留原作者、时间与批注内容（含多段批注）
  - **修订（插入/删除）一并并入**：以源文档「修订前文本」对齐底稿段落，段内插入写成 `w:ins`、删除写成 `w:del`（run 内 `w:t` 转 `w:delText`），保留原作者/时间并分配新的修订 ID（不与底稿已有 ID 冲突）；纯插入的新段落自动追加到相邻段落之后；整段删除（含段落标记 `w:pPr/w:rPr/w:del`）也会保留段落标记删除
  - 锚定文字按「精确查找 → 忽略空白查找 → 退回整段（标记为近似定位）」三级降级；底稿中完全找不到段落的批注/修订会被跳过并在返回摘要中计数
  - **页眉 / 页脚 / 脚注 / 尾注批注**也会并入：按「部件类型一致」找到底稿对应的页眉/页脚/脚注部件及匹配段落，再插入批注锚点；底稿没有对应部件或段落时跳过并说明原因，不会误锚定到正文
  - **合并前冲突提示**（`/api/merge_preview`）：点击「合并批注·修订」先做一次 dry-run 分析，若发现两位审阅人删除重叠文字（`overlap-delete`）、在他人删除范围内插入（`insert-in-delete`）或同位置插入不同内容（`competing-insert`），以及近似定位/预计跳过项，会弹出确认框列出冲突段落、涉及文件与修改内容；确认后才真正合并，无冲突/无提示时直接合并
  - **批注线程层级保留**：源文件的回复（`commentsExtended.xml` 中的 `paraIdParent`）在合并时按「先主批注、后回复」顺序处理，新回复的 `w15:paraIdParent` 指向合并后主批注的新 `paraId`，`w15:done` 状态一并保留；底稿原本没有 `commentsExtended.xml` 而源文件有线程时，自动创建该部件并补齐关系与内容类型；主批注被跳过时回复降级为独立批注（不会指向错误对象）
  - 底稿原本没有批注时自动创建 `word/comments.xml` 并补齐关系条目与 `[Content_Types].xml` 声明；底稿带 `word/commentsExtended.xml`（Word 2013+/WPS）时同步生成 `w14:paraId` 与 `w15:commentEx` 条目
  - 返回合并后的 `.docx` 下载，响应头 `X-Merge-Summary` 携带 Base64(JSON) 摘要（批注并入条数 / 底稿原有条数 / 近似定位数 / 跳过数 / 各文件条数 / 新加入的审阅人 / 修订并入数、插入数、删除数、修订跳过数 / 修订冲突数与冲突摘要 / 线程关联数 `threadLinked`）
  - 局限：不合并格式修订（`rPrChange`）、移动（`moveFrom` 按删除处理）与表格级修订，不合并其他文件里的正文改动；页眉/页脚/脚注只合并批注不合并其中的修订
- 统一记录模型与 `extract_file()` 分发器覆盖 `.eddx` / `.docx` / `.pdf` 三种格式

## 运行

```bash
pip install -r requirements.txt
python app.py                # 默认 http://127.0.0.1:8000
python app.py --port 8080    # 自定义端口
python app.py --open         # 启动后自动用默认浏览器打开
```

Windows 下可直接双击 `start.bat`：自动检查 Python 与依赖（缺失时按 `requirements.txt` 安装）、启动服务并打开浏览器；若工作台已在 8000 端口运行，则直接打开浏览器而不会重复启动。

同步离线包与内网 ZIP（每次改动后运行）：

```bash
python scripts/sync_bundle.py --check   # 只检查工作区与离线包是否一致，有差异时退出码 1
python scripts/sync_bundle.py           # 同步 app.py / README.md / reviewhub/*.py / static/* 并重建 ZIP
```

构建免 Python 绿色版 exe（给内网没装 Python 的电脑直接双击运行）：

```bash
python scripts/build_exe.py                # PyInstaller 打包 + 生成 ZIP
python scripts/build_exe.py --no-zip       # 只构建 exe 目录，不压缩
python scripts/build_exe.py --no-samples   # 不内置示例文件
python scripts/build_exe.py --zip-only     # 跳过构建，仅重新压缩已有产物
```

- 产物：`output/exe_dist/USEforme审阅工作台/USEforme审阅工作台.exe`（onedir，约 75MB）与 `output/USEforme审阅工作台_免Python绿色版_win64.zip`（约 39MB）
- 双击 exe 自动启动服务并打开默认浏览器（无参数运行时自动 `--open`）；关闭命令行窗口即停止服务；支持 `--port` / `--host` / `--open`
- 冻结态路径：`static` / `samples` 打进 `_internal/`（`sys._MEIPASS`），`uploads` / `output` / `classifications.json` / `category_templates.json` 写到 exe 同目录，升级替换 exe 不丢数据
- `使用说明.txt` 随构建生成（UTF-8 BOM，记事本直接可读），共九节：启动与退出、命令行参数、目录说明、升级·备份·迁移·卸载、支持的格式、快速上手、导出与协作、常见问题、隐私说明
- 控制台中文编码：真实 Windows 控制台走 Unicode API（`_WindowsConsoleIO`）；重定向 / 管道输出（`exe > log.txt`、Git Bash、VS Code 终端）由 `app._configure_stdio()` 强制 UTF-8（`errors="replace"`），避免 GBK 在 UTF-8 终端显示乱码，也避免非中文系统 locale 打印中文时 `UnicodeEncodeError`；启动提示 `flush=True` 即时落盘
- 打包耗时约 1 分钟（PyInstaller 6 + Python 3.13，内置 `fitz`/`openpyxl`/`uvicorn` 等依赖）

干净环境冒烟测试（解压 ZIP 到含空格与中文的全新临时目录、剥离开发环境变量、启动 exe 后走真实 HTTP 接口）：

```bash
python scripts/smoke_exe.py                  # 完整冒烟测试（默认端口 8017）
python scripts/smoke_exe.py --port 8021 --keep   # 保留临时目录与日志便于排查
```

- 校验 ZIP 结构（顶层目录、主程序、`_internal/static`、使用说明编码与章节、无 `__pycache__`/`.pyc`）
- 启动 exe 后用内置真实示例走通：文件列表 / 抽取（docx 批注与修订、eddx）/ 预览 / Excel 导出 / 离线 HTML 导出 / 简报导出 / 分类模板列表 / 上传（写入 exe 同目录 `uploads/` 并抽取）/ 新增批注并写回 docx 副本（`/api/docx/comment`，副本写入 `uploads/` 且能读出新批注）/ 合并预览与合并 docx（`X-Merge-Summary`）
- 同端口再次启动应提示「已在运行」并以 0 退出（不重复起服务、不弹浏览器），且输出字节为 UTF-8（无 GBK 乱码）；结束时确认端口已释放、临时目录已清理

生成真实文档端到端联审演示（基于真实样本 `专业综合创新实验指导书.docx` 的底稿 + WPS 真实批注副本 + 两位审阅人的修订/线程副本，覆盖批注线程、合并与三类修订冲突）：

```bash
python scripts/demo_real_merge.py --verify   # 生成 uploads/联审0*.docx 并打印预检统计与冲突
```

浏览器打开 http://127.0.0.1:8000 。

- 把待处理的文件放进 `samples/real/`，或直接在页面右上角「上传文件」
- 勾选多个文件 → 右侧汇总明细 → 「导出 Excel」/「导出离线 HTML」/「导出简报」；需要对外分发时勾选右上角「导出脱敏」
- 勾选至少两份 Word 文档 → 右上角「对比审阅」（或 URL 加 `?compare=1` 自动打开对比）
- 勾选同一文档的多份带批注/修订 Word 版本 → 右上角「合并批注·修订」→ 下载合并后的 `.docx`（底稿 = 列表第一份勾选的 docx）；有修订冲突/近似定位/跳过项时会先弹出确认框展示明细，确认后合并
- 在 Word 预览中选中想批注的文字 → 点击浮出的「＋ 新增批注」→ 填写批注人与内容 → 「保存并写回 docx」；新副本 `{名称}_批注.docx` 会出现在左侧文件列表并自动打开（原文件不变）；仅「修订标记」视图下可用（原稿/终稿视图会隐藏部分修订 run，偏移不可靠），离线 HTML 快照只读不提供该按钮
- 导出由前端 `fetch` 拉取完整文件后再以 blob 下载（空响应或网络中断自动重试一次）；服务端每次导出生成唯一文件名（同一秒内重复导出追加 `_2`、`_3`… 后缀），并发导出不会互相覆盖
- Excel 里的跳转链接需要工作台处于运行状态；离线 HTML 快照内的定位不依赖服务

## 测试

最小回归测试使用标准库 `unittest`，不需要额外安装测试框架（路由级测试另需 `httpx`，见 `requirements.txt`）：

```bash
python -m unittest discover -s tests -v
```

- `tests/test_extractors.py`：用内存构造的最小 eddx / docx / pdf 样本验证抽取器、图例回退、批注与标红字段、Word 修订（w:ins / w:del）、PDF 页面渲染
- `tests/test_duplicate_comments.py`：批注重复分组（仅批注参与、忽略空白与大小写、跨文件、非批注不参与）
- `tests/test_similar_comments.py`：相似批注聚类（同上下文短句、高相似长句、否定不合并、按频次编号、非批注忽略、字段重置、真实样本对、Excel 相似列与统计块、严格/标准/宽松三档阈值、非法档位回退标准）
- `tests/test_excel_export.py`：明细表头与行数、修订内容列、跳转超链接、本地路径链接、重复批注列、统计表重复汇总与修订汇总、脱敏导出隐藏本地路径
- `tests/test_html_export.py`：离线快照内联数据完整性（记录 / 预览 / PDF 页面图 / 内嵌 Excel / 内嵌对比）、无外部静态引用、payload 不逃逸 `script` 标签、输出文件名唯一、脱敏快照不含本地路径
- `tests/test_compare.py`：段落对齐（相同 / 替换 / 插入 / 仅单侧有段落）、相似度配对、批注/标红/修订挂载、多人关注与文本差异统计、需至少两份 docx
- `tests/test_brief.py`：审阅简报（totals / 文件行 / 审阅人汇总 / 相似与重复聚类 / 多人关注段落 / HTML 区块与转义 / JSON 序列化）
- `tests/test_api.py`：FastAPI 路由回归（health / files / extract / preview / compare / export / export_html / brief / brief_html / upload / 脱敏 / 错误响应），用 `fastapi.testclient.TestClient` 与合成夹具，不依赖真实样本（需 `httpx`）
- `tests/test_docx_merge.py`：合并批注与修订 docx（多审阅人合并、底稿无批注时补建 comments 部件/关系/内容类型、保留底稿批注与 commentsExtended、跨多 run 拆分锚定、模糊匹配与整段回退、跳过找不到段落的批注、修订插入内的批注、段内插入/删除、同段多处修订、纯插入新段落、整段删除含段落标记、修订 ID 去重、找不到段落的修订跳过、重叠删除/删除范围内插入/同位置插入冲突检测、独立修改不误报、dry-run 分析、页眉/脚注批注并入与缺部件跳过、接口摘要含冲突数与 400 校验）
- `tests/test_comment_threads.py`：批注线程（`commentsExtended.xml` 回复关系抽取、线程字段与预览元数据、无线程部件时的默认值、`done` 从主批注传播到回复、合并时保留线程层级并新建 `commentsExtended.xml` 部件/关系/内容类型、底稿已有线程条目保留、主批注被跳过时回复降级为独立批注、答复表 JSON/HTML 带线程信息）
- `tests/test_docx_annotate.py`：工作台新增批注并写回 docx（无批注文档补建 comments 部件/关系/内容类型并校验 XML、跨 run 选区与首尾空白裁剪、多行批注与默认批注人、批注人截断、同一副本连续追加批注 ID 递增、修订删除文字不计入偏移、表格单元格内段落、已有 `commentsExtended.xml` 保留并追加 `w14:paraId`/`w15:commentEx`、幂等关系与内容类型、仅正文标记占用的 ID 去重、空批注/超长/越界/空白选区/非整数/损坏包等错误与不留半成品、副本命名去重 `_批注_2` 规则、接口 JSON 校验与样本副本写入 uploads）
- `tests/test_sync_bundle.py`：离线包同步脚本（源文件筛选排除 `__pycache__`/`.pyc`、`--check` 只读检测、复制并保留离线包专有文件、ZIP 重建与校验、`--no-zip`、CLI 退出码）
- `tests/test_eddx_classify.py`：EDDX 分类增强（图例/近似色/内置回退的置信度来源、共用图例对形状与记录的更新、自有图例不被覆盖、兄弟图例冲突时禁用共享、模板保存/覆盖/校验/删除、按颜色与形状 ID 套用模板、已有手动分类优先、低置信度图形被模板升级、上传时自动套用与非自动模板不生效、复制分类到所选/全部/同 ID 文件、接口校验）
- `tests/test_build_exe.py`：exe 打包脚本与冻结态路径（PyInstaller 参数与 hidden imports、`--no-samples`、ZIP 顶层目录与排除 `__pycache__`/`.pyc`、`使用说明.txt` 完整九节与无占位/无反斜杠转义、`--zip-only` / `--no-zip` / 缺产物退出码、`app._resolve_dirs` 在源码运行与 frozen 下的资源目录/数据目录分流、`app._configure_stdio` 重定向输出强制 UTF-8 / 真实控制台保持不动 / reconfigure 缺失或异常时静默处理）
- `tests/test_smoke_exe.py`：干净环境冒烟脚本（ZIP 结构校验通过/缺 exe 或缺使用说明/含缓存文件拒绝、解压目录校验通过/缺静态资源/说明缺 BOM/缺章节拒绝、环境变量剥离、输出编码回退）；冒烟运行时额外断言重复启动输出为合法 UTF-8（`consoleUtf8`）
- `tests/test_real_samples.py`：`samples/real/` 五份真实样本的基准值；样本不存在时自动跳过（`samples/` 已被 gitignore）

## 目录结构

```
app.py                      FastAPI 服务 / API / 静态页面托管
start.bat                   Windows 一键启动（检查依赖 → 启动服务 → 打开浏览器）
reviewhub/
  extractors.py             统一记录模型 + .eddx 解析器 + 图例识别 + 标红判定 + 批注重复/相似聚类
  docx_extract.py           .docx 批注 / 修订 / 标红 / 预览块解析器
  pdf_extract.py            .pdf 批注 / 标红 / 页面渲染解析器
  excel_export.py           Excel 导出（明细 + 统计、超链接、批注重复汇总与相似聚类）
  html_export.py            离线单文件 HTML 工作台快照（内联记录 / 预览 / PDF 页面图 / Excel / 对比）
  compare.py                多人审阅对比（docx 段落对齐 + 逐段标注挂载）
  brief.py                  审阅简报（结构化汇总 + 单页 HTML 渲染）
  docx_merge.py             合并多份 docx 的批注与修订到同一份 docx（重锚定 + 部件写入 + 冲突分析）
  docx_annotate.py          新增批注并写回 docx（按段落/字符偏移插入锚点与 comments 部件，另存副本）
scripts/
  sync_bundle.py            同步工作区源码到离线包并重建/校验内网离线版 ZIP（支持 --check）
  build_exe.py              PyInstaller 打包免 Python 绿色版 exe 并生成 ZIP（支持 --zip-only / --no-samples），同时生成完整版 使用说明.txt
  smoke_exe.py              免 Python 绿色版干净环境冒烟测试（全新临时目录解压 ZIP + 真实 HTTP 接口全流程）
  demo_real_merge.py        用真实 Word 样本（专业综合创新实验指导书）生成四份联审演示文件并可选做合并预检（--verify）
static/
  index.html, style.css, app.js   工作台前端（原生 JS）
tests/
  _fixtures.py              合成最小样本与通用测试工具
  test_*.py                 抽取器 / 批注重复与相似聚类 / Excel 导出 / 离线 HTML / 文档对比 / 审阅简报 / 真实样本回归
samples/                   本地样本目录（已 gitignore）
uploads/                   页面「上传文件」保存目录（已 gitignore）
classifications.json       手动分类覆盖（首次修改分类后生成，已 gitignore）
category_templates.json    EDDX 分类模板（首次保存模板后生成，已 gitignore）
output/                    导出的 Excel、离线包与 exe 构建产物（已 gitignore）
```

## 数据格式要点

### `.eddx`
- `.eddx` 是 ZIP：`document.xml`、`pages/pageN.xml`、`rels/`、`theme.xml` 等
- 页面内容在 `pages/pageN.xml`，形状为顶层 `<Shape>`，文本在 `<Texts><Text><TextBlock><Text><pp><tp>`，`tp` 的 `CX` 指向 `<Character IX="...">` 取字体颜色 / 字号
- 颜色两种写法：形状填充/线条为 8 位 `#AARRGGBB`；字体颜色通常为 6 位 `#RRGGBB`
- 坐标为页面像素：形状中心 `GPinX/GPinY`，宽高 `Width/Height`，左上角 = 中心 − `LocPinX/LocPinY`
- 真实样本中「标红」= 字体颜色 `#ff0000`；「备注」= 图例中橙色椭圆（填充 `#fe9d17`）

### `.docx`
- 正文在 `word/document.xml`，批注在 `word/comments.xml`（`w:comment` 的 `author/date` 属性 + 正文）
- 批注锚定范围由 `w:commentRangeStart` / `w:commentRangeEnd` 的 `w:id` 界定，`w:commentReference` 定位所在段落
- 文字颜色在 `w:rPr/w:color/@w:val`；字号 `w:sz` 为半磅值
- 修订：`w:ins` / `w:moveTo` 内的文字为插入，`w:del` / `w:moveFrom` 内的 `w:delText` 为删除；`w:author` / `w:date` 提供修订人与时间
- 定位ID：批注 `comment-{id}`，标红 `red-{段落下标}-{序号}`，修订 `rev-{段落下标}-{序号}`

### `.pdf`
- 用 PyMuPDF 读取 `page.annots()`：高亮类批注取 `QuadPoints` 顶点转矩形，其余取 `Rect`；`info` 提供 content/title/date
- 锚定原文：取矩形内中心落入的单词（必要时回退 `get_textbox`），并取相交文本行作为上下文
- 标红文字：扫描 `page.get_text("dict")` 的 span 颜色（RGB），同一行相邻红字合并
- 定位ID：批注 `annot-{xref}`，标红 `red-{页}-{序号}`
- 预览：`/api/pdf_page?file=...&page=...&scale=...` 按需渲染页面 PNG（带缓存），前端以百分比定位叠加批注/标红矩形

## 后续接入约定

- `reviewhub/extractors.py::extract_file(path)` 按扩展名分发（`.eddx` / `.docx` / `.pdf`）
- 统一记录模型字段：`locator/locatorType/shapeType/category/text/marked/markedText/note/author/commentDate/anchorText/revisionText/revisionType/commentGroup/commentCount/similarGroup/similarCount/similarFiles/similarTexts`，PDF 额外带 `rects` 浮层矩形
- 修订记录：`locatorType="revision"`、`revisionType` 为 `insert` / `delete`、`revisionText` 为修订片段、`author` / `commentDate` 复用为修订人 / 修订时间
- 重复文案汇总**只针对批注**，由 `group_duplicate_comments(records)` 在合并多文件记录后统一计算，随后 `cluster_similar_comments(records)` 做近似表述聚类；eddx 图形文本、文档正文与修订不做重复筛查
- 预览与跳转：eddx 用自绘 HTML/SVG 预览按形状 ID 高亮定位；docx 用段落版式预览按定位ID 高亮锚点/修订/标红；pdf 用页面渲染图 + 坐标浮层定位；Excel 跳转链接格式统一不变
