# Zan Office 开发计划

- 版本：v1.0（2026-11-14 订立）
- 产品代号：Zan Office
- 状态：M1~M3 表格/文字/演示/多维表/报表/工作流/AI 主干已交付，11 个纯 headless 引擎包已上移至独立包生态；当前处于 **M4 商用打磨与保真度收敛期**
- 任务台账：见 [TASKS.md](TASKS.md)

## 1. 产品定位

一套**可商用、跨平台、无广告**的 Office 办公套件，包含表格、文字、演示和报表。Report 负责字段选择、分组计算、模板和分页，复用表格的数据模型、文字和演示的版式及文件格式。第一阶段从工作表选区生成独立的可编辑报表。

- **平台**：Windows 首发，macOS / Linux 跟进（Zan.Gui 原生驱动已覆盖 win/linux/macos 的 x64 与 arm64），Android 后置远期。
- **格式承诺**：OOXML（xlsx / docx / pptx）完整读写 + PDF 导出 + CSV 导入导出。遗留二进制格式（.doc/.xls/.ppt）与 ODF 首版不做，列入远期。
- **商业模式**：授权/订阅，**无广告、无捆绑、无弹窗**。
- **分发形态**：引擎与格式层发布为独立 Zan 包，全部 headless（零 GUI 依赖）——CLI 脚本、服务端批处理、第三方 Zan 工具都能直接读写处理 Office 文件，**不必安装或加载 Office UI**；UI 只是引擎之上的一层皮（对标 Apache POI / Univer headless 的定位）。
- **体验承诺**：快捷键、交互行为、默认值全面对齐 WPS / MS Office 惯例，用户零学习成本迁移。
- **终极目标**（尽可能做到）：常见商务文档高保真打开编辑保存，保真度沿 T1→T4 持续收敛；操作体验达到"像 WPS/Office"。

### 文字、演示和报表的商业兼容验收目标

| 场景 | 验收要求 |
| --- | --- |
| Word | DOCX 的段落样式、字体替代、分节、环绕和表格尺寸可编辑。与桌面 Word 逐页对照正文、图注、页眉页脚、重复表头和跨页位置。 |
| PowerPoint | PPTX 的母版、主题、对象位置、图表、表格和备注可编辑。用桌面 PowerPoint 复查字形、溢出、图表序列、嵌入工作簿和放映效果。 |
| Report | 用 Excel 独立计算可见记录和金额，与源表、汇总、明细及图表逐项核对。检查导出权限、隐藏数据、空值、错误值、精度、跨页合计及打印范围。标明生成时快照或可刷新的数据绑定。 |
| 双向保存 | 从真实业务样本与新建文档两端出发，分别在 Microsoft Office 和 Zan Office 编辑、另存、互开。检查是否需要修复，已修改内容和未修改部件能否保留。PDF 对照可提取文字、数据、页码和视觉差异。 |

按文件场景和 Office 版本记录实测结果。桌面样例验证覆盖的用例见 [验收说明](tests/gates/README.md)，其余能力持续按 [任务台账](TASKS.md) 追踪。

## 2. 不可协商红线

1. **许可证清洁**：实现蓝本只允许 Apache/MIT/BSD 项目与公开规范——
   - 蓝本：Univer（Apache-2.0）、Apache POI（Apache-2.0）、openpyxl / python-docx（MIT）、libxlsxwriter（BSD）、ECMA-376 / ISO 29500 规范原文。
   - GPL/AGPL 项目（LibreOffice、Gnumeric、AbiWord、ONLYOFFICE）**只做黑盒行为对照**（拿它验证同一文件的打开/保存/打印行为），**不读源码、不照抄实现**。
2. **美术与品牌全部自绘自命名**：图标、皮肤素材、产品名不使用 WPS/Office 的任何资产与商标。界面布局（Ribbon 分区）与交互逻辑可合法对齐。
3. **每个里程碑出口即可商用交付**：不做"内部能用但对外拿不出手"的中间态。
4. 所有依赖包需为 MIT 类宽松许可（Zan 生态现有包均为 MIT，已核）。

## 3. 保真度策略（质量核心）

保真度分级：

| 等级 | 含义 | 目标时点 |
|---|---|---|
| T1 数据层 | 打得开、不崩、不丢内容不丢字 | M1 起 |
| T2 常见文档版式 | 一般商务文档（文字/表格/图片/常规样式）版式一致 | M1/M2 主攻 |
| T3 复杂文档 | 文字环绕、嵌套表格、SmartArt、艺术字、主题变体 | M2 后持续 |
| T4 打印/分页 | 打印预览、分页符位置一致 | M2 收口 |

**质量机制**（M0 建立，永续运行）：

- **保真度基准库**：收集数百份真实世界文档（Office 保存、WPS 保存、复杂排版、表格图片混排），按应用分语料目录。
- **渲染 diff 工具链**：同一文档由本产品与 WPS/Office 渲染，逐页图像对比 + 布局度量对比，输出分数化报告。
- **度量纪律**：保真度是基准库通过率的收敛过程，不承诺一次性"完美"；分数周报看趋势，回归必查。

## 4. 技术架构

```
ZanOffice/
  packages/
    Zan.Office.UI/     表格/文字/演示三大编辑器控件与共享壳层（依赖 Zan.Gui 与 headless 引擎包）
    Zan.Bitable.UI/    多维表格 UI 视图与自动化预览
    Zan.Workflow.UI/   AI 工作流画布与运行历史 UI
  app/                 桌面应用外壳（ZanOffice：开始页、多标签页、报表设计、AI 面板、协同、自动更新）
  tools/               跨平台构建脚本、门禁 runner、headless CLI（office2pdf/xlsx2csv/collab_server 等）
  tests/               保真度基准语料、12 项自动化门禁（tests/gates/）与桌面对照脚本

# 11 个纯 headless 引擎包已上移至 SDK / 独立包仓（../zan-lang/packages/ 或 ../zan-packages-split/）：
#   Zan.Office.Core / Zan.Office.Format / Zan.Office.Pdf / Zan.Office.Collab / Zan.Office.Collab.Net / Zan.Office.Workflow
#   Zan.Xlsx / Zan.Docx / Zan.Pptx / Zan.TextLayout / Zan.Bitable.Core
```

依赖方向单向：`app → Zan.Office.UI → Zan.Xlsx/Docx/Pptx/TextLayout → Zan.Office.Core → 基础包`，禁止反向与跨层。

**Headless 纪律**（包级强制，不靠自觉）：

1. `Zan.Office.Core`、`Zan.Xlsx`、`Zan.Docx`、`Zan.Pptx`、`Zan.TextLayout` 的依赖清单里**不含 Zan.Gui**——引擎包物理上引不到 GUI。
2. **渲染与计算分离**：引擎产出布局事实（换行点/位置/尺寸），UI 负责画；排版引擎的字体度量通过接口注入（实机跑 Gui 度量，无头跑字体文件度量），同一套计算两条数据源。
3. **命令层统一入口**：UI 交互、CLI 脚本、AI 自动化走同一条命令管线，undo 语义天然一致——这也是未来 JSA 宏与协同的地基。
4. 每个引擎包配一个 CLI 消费者（tools/），CI 里无 GUI 跑通——headless 不是口号，是每周被工具验证的事实。

现有依赖包（均为 MIT，已盘点）：

| 层 | 包 | 用途 |
|---|---|---|
| core | Zan.IO | Zip/Deflate/GZip/Tar/Crc32（OOXML 容器） |
| core | Zan.Xml | XML DOM 解析/生成（OOXML 内容） |
| core | Zan.Pdf | PDF 1.4 写入（需扩展中文字体嵌入） |
| ui | Zan.Gui | 控件树、CSS 皮肤、文字 shaping、多平台后端 |
| ui | Zan.Gui.Charts | 报表设计器静态图表，文档与工作表共用分类、数值比例尺和直角坐标投影 |
| ui | Zan.Gui.DataTable | 数据网格/排序筛选/事务（表格编辑器底座） |
| ui | Zan.Gui.Charts | Line/Bar/Pie/Scatter/Radar/Polar |
| ui | Zan.Gui.Designer | WYSIWYG 画布 + 属性面板 + undo（演示底座） |
| ui | Zan.Gui.Workplace | 多面板停靠外壳 |
| app | Zan.AppUpdate | 自动更新打包/校验 |

**待验证缺口**（M0 spike 覆盖）：剪贴板能力、IME 合成事件、TrueType 解析与字体嵌入（Zan.Pdf 目前仅标准 14 字体）。

## 5. 里程碑

### M0 骨架与可行性（约 2~4 周）

- git init、目录骨架、依赖包安装。
- **xlsx 闭环**：读真实 xlsx → 模型 → Gui 渲染 → 改值 → 保存回写，字节可再打开。
- **三个 spike**：Gui 文字测量精度；IME 合成输入在自绘网格中可用；剪贴板读写（文本+HTML 格式）。
- **基准库工具链 v1**：语料目录约定、渲染 diff、分数报告。
- **出口准则**：闭环演示通过；三项 spike 全部有结论；基准链路端到端出分。

### M1 表格编辑器（数月~1 年，第一个商用产品）

工作流分解：xlsx 完整读写（样式/合并/冻结/条件格式子集）→ 公式引擎（≥100 常用函数、依赖图重算、循环引用检测）→ 编辑器 UI（网格/选区/编辑态/填充柄/公式栏）→ 撤销重做 → CSV → 排序筛选 → 打印与 PDF 导出 → xlsx 基准语料收口。

- 出口准则：T1 达成、T2 基准库通过率 ≥ 目标线；`Zan.Office.Core` 与 `Zan.Xlsx` 以 headless 包发布，tools/ 下的 xlsx↔csv 命令行转换器（零 Gui 依赖）可用作验收证据；日常表格场景可替代 WPS 表格。

### M2 文字编辑器（约 1 年量级）

流式排版引擎（行断→段落→分页，先做最小行断原型验证）、docx 完整读写、图文混排、表格、样式体系、打印/PDF。

### M3 演示编辑器（数月）

画布复用 Zan.Gui.Designer、母版/占位符、复用 M2 排版引擎做文本框、放映模式、pptx 读写。

### M4 商用打磨（持续）

中文字体嵌入 PDF、自动更新接入、macOS/Linux 实机验证与适配、崩溃上报、性能预算（打开大文件秒级、输入零卡顿）。

### 远期（按需启动）

JSA 宏引擎（JS 宏，对象模型对齐 VBA，走 WPS 路线）、协同编辑（OT/CRDT，参考 Univer 架构）、Android、ODF 与遗留格式、**引擎包生态运营**（报表生成、数据管道、文档转换服务、AI 文档处理工具——引擎包是独立于套件销售的平台资产）。

## 6. 体验兼容清单（活文档，随实现逐条勾稽）

- **快捷键**：Ctrl+B/I/U/Z/Y、F2、F4、Ctrl+方向键、Alt+Enter、Ctrl+Shift+方向键、双击行为，全量对齐微软惯例。
- **交互**：双击列界自适应列宽、填充柄拖拽、公式输入函数提示、状态栏求和/均值/计数、选区批量填充。
- **默认值**：默认字体映射（等线/Calibri/宋体）、默认行距列宽、新建文档版式、保存兼容性提示。
- **渲染纪律**：打开文档严格按文档自带主题/样式渲染，不强加本产品默认。

## 7. 风险与对策

| 风险 | 对策 |
|---|---|
| 保真度长尾无边 | 基准库自动化 + 分数化收敛，禁止"感觉差不多"式验收 |
| IME/剪贴板平台差异 | M0 spike 一票否决制：不过关则先补 Gui 能力再动工 |
| 排版引擎复杂度 | M2 前置最小行断原型；AbiWord 架构作概念参考（不读源码，读公开论文/文档） |
| 单线带宽 | 小步提交、每周可编译可演示、AI 辅助开发闭环（编译→诊断→修复） |
| 依赖包能力缺口 | 缺口进 TASKS.md，优先补包而不是绕过 |

## 8. 工作节奏

- 遵循 zan-dev-standards：查 API → 编辑 → 编译 → 运行验证的小步闭环；不猜测 API。
- 提交信息按 zan-workflow：`<scope>: <一句话结果>`；验证过即提交；TASKS.md 台账挂账有据、清账移单。
- 探针与临时产物放 `_scratch/<主题>/`，不进源码树。
- 里程碑出口评审：对照出口准则逐条核销，基准库分数达标才进入下一里程碑。

## 9. 开发组织：波次并行（智能体分工）

引擎五包按依赖波次开发，不搞"五路同时从零开工"——Core 的模型 API 是所有人脚下的地基，地基未冻结就并行，下游会反复断裂。

- **波次 0（串行）**：M0 全部任务——骨架、包引用机制验证、xlsx 闭环、三个 spike、基准链路。
- **波次 1（串行，设计最重）**：`Zan.Office.Core` 完成并 **API 冻结**。这是并行的闸门：文档模型、命令层、共享类型从此稳定，改动需过"冻结变更评审"（改 Core = 所有下游重编译回归）。
- **波次 2（4 路智能体并行）**，Core 冻结后同时开工：
  - `Zan.Xlsx`：读写 + 公式引擎 + CLI（不依赖排版，最快出商用件）；
  - `Zan.TextLayout`：行断/分页引擎 + golden 测试（纯计算，度量接口注入）；
  - `Zan.Docx`：先做格式解析/写回（不需要排版），排版接入等 TextLayout 落地；
  - `Zan.Pptx`：同 Docx 策略。
- **波次 3**：Docx/Pptx 接入排版 → M2/M3 UI。
- **并行纪律**：每个智能体只写自己包目录及 tools/tests 中对应切片；智能体产码并自验编译，**提交由编排会话按包路径限定串行落账**，规避并发 git 竞态（zan-workflow 共享工作树纪律）；跨包 API 需求走 Core，不在包之间私拉依赖。
