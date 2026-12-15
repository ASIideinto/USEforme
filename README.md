# USEforme — 审阅文本汇总工作台

从多份被不同人审阅过的文件中，把**标红文字**、**审阅批注/备注**抽取出来，汇总成一个 Excel，并支持从 Excel 点击跳转回工作台预览中对应的原文位置。

当前版本先支持 **EdrawMax `.eddx`**（按图例分类 + 标红文字 + 备注信息）；**Word / PDF 批注**抽取接口已预留，后续接入。

## 功能

- 多文件上传 / 选择（`.eddx`、`.docx`、`.pdf`，后两者解析待接入）
- `.eddx`：ZIP + XML 解析，提取页、形状、文本、字体颜色、填充/边框色、坐标
- 自动识别文件内的**图例**（图例色块 + 文字），按填充色给每个形状分类：
  前提条件确认 / 自动动作 / 启动过程中小阶段名称 / 手动操作 / 待确定状态或参数 / 备注信息 / 主要阶段名称
  （识别不到时回退内置默认色表）
- **标红片段**抽取（红色系字体颜色，如 `#ff0000`），保留在原文中的上下文和所在形状
- 左侧文件列表、中间页面预览（形状/文字/颜色/连线，缩放）、右侧抽取明细，支持「含标红」「备注信息」筛选与搜索
- 点击明细卡片或预览中的形状 → 双向定位并高亮
- **导出 Excel**：
  - `明细` 表：序号、文件名、页、形状ID、形状类型、分类、原文全文、标红片段、标红颜色、批注内容(预留)、批注人(预留)、X/Y/宽/高、跳转链接、本地文件路径
  - `统计` 表：按文件 × 分类的数量汇总、含标红统计
  - 「跳转链接」为工作台 URL（`/view?file=...&page=...&shape=...`），在 Excel 中点击即可打开浏览器定位并高亮该形状；「本地文件路径」为本地文件超链接备用
- 预留统一记录模型与 `extract_file()` 分发器，新增 Word/PDF 只需增加对应 extractor

## 运行

```bash
pip install -r requirements.txt
python app.py                # 默认 http://127.0.0.1:8000
python app.py --port 8080    # 自定义端口
```

浏览器打开 http://127.0.0.1:8000 。

- 把待处理的文件放进 `samples/real/`，或直接在页面右上角「上传文件」
- 勾选多个文件 → 右侧汇总明细 → 「导出 Excel」
- Excel 里的跳转链接需要工作台处于运行状态

## 目录结构

```
app.py                      FastAPI 服务 / API / 静态页面托管
reviewhub/
  extractors.py             统一记录模型 + .eddx 解析器 + 图例识别 + 标红判定
  excel_export.py           Excel 导出（明细 + 统计、超链接）
static/
  index.html, style.css, app.js   工作台前端（原生 JS）
samples/                   本地样本目录（已 gitignore）
uploads/                   页面「上传文件」保存目录（已 gitignore）
output/                    导出的 Excel（已 gitignore）
```

## 数据格式要点（.eddx）

- `.eddx` 是 ZIP：`document.xml`、`pages/pageN.xml`、`rels/`、`theme.xml` 等
- 页面内容在 `pages/pageN.xml`，形状为顶层 `<Shape>`，文本在 `<Texts><Text><TextBlock><Text><pp><tp>`，`tp` 的 `CX` 指向 `<Character IX="...">` 取字体颜色 / 字号
- 颜色两种写法：形状填充/线条为 8 位 `#AARRGGBB`；字体颜色通常为 6 位 `#RRGGBB`
- 坐标为页面像素：形状中心 `GPinX/GPinY`，宽高 `Width/Height`，左上角 = 中心 − `LocPinX/LocPinY`
- 本仓库使用的真实样本中，「标红」= 字体颜色 `#ff0000`；「备注」= 图例中橙色椭圆（填充 `#fe9d17`）；文件本身没有类似 Word 的批注结构

## 后续接入约定

- `reviewhub/extractors.py::extract_file(path)` 按扩展名分发；`.docx` / `.pdf` 目前返回占位结果
- 统一记录字段中 `note`（批注内容）、`author`（批注人）已预留，当前为空
- 重复文案汇总**只针对批注**（Word/PDF 的批注内容），在后续批注 extractor 中实现；eddx 的图形文本不做重复筛查
- 预览与跳转：eddx 用自绘 HTML/SVG 预览按形状 ID 高亮定位；docx / pdf 后续接入各自的预览解析器与定位器，Excel 跳转链接格式不变
