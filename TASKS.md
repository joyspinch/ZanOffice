# TASKS.md — 任务台账

> 只记当前欠账：未开工的结构性任务与未修缺陷。结单即整条移出（摘要进提交正文），
> 编号不复用，作废留 `[-]` 并注原因。不做工作日记。

## M0 骨架与可行性（进行中里程碑）

> M0-1/3/4 已结单（xlsx 双闭环，见提交 b0f8bd0）；M0-5 已结单：Gui 静态度量
> 无头可用、逐码点可加性差 0px、线性 200%、ascent 1.06em（CJK 正常），
> IFontMetrics 适配器契约已实证（摘要见提交正文）。
> M0-6/7 已结单：IME 提交汉字经 WM_CHAR 直通完整到达控件（实机『你好』6 字节
> UTF-8 零乱码）；剪贴板文本写读字节级一致；HTML 格式缺口登记为 M0-10。
> 附带成果：D1 编译器缺陷根因闭环 + 体积审计（40MB=反射串 21.1MB/.text 10.6MB/
> 符号 7.6MB，--publish 32.3MB），证据包在 _scratch/m0/。
> M0-8/9 已结单：fp/diff 工具链端到端；语料 36 份（30 Office COM + 1 冒烟 + 5 XML）
> golden 全量冻结；首轮写侧保真分 **80.6%（29/36）**，7 例差异归因 D2/D3——
> 基准库首航即抓出两个真缺陷。**D2/D3 已修复闭单：strtod 解析核心 + 精确
> 十进制展开（17 位四舍五入）+ 默认字体继承保真，roundtrip 36/36 = 100%**，
> W2a conformance 回归全绿（摘要见提交正文）。

（M0-2 已结单 2026-11-15：Zan.Pdf 已装（Document.Pdf，纯 Zan PDF 1.4 写器，
导出链路候用）；Zan.IO / Zan.Xml 已装。初版计划假设的 Zan.Gui 系余包
（DataTable/Charts/Workplace）官方目录查无此包，假设作废——控件自研路线
已在走（GridControl/ShellWidgets 均自绘），不欠账。）
- [ ] M0-10 剪贴板 HTML 格式缺口：Gui.Backend.Clipboard 仅纯文本（实测），Excel 式富文本粘贴需平台驱动扩展（M1 编辑器时启动）

## 保真架构缺口（未开工，优先级高）

- [x] 未建模部件 pass-through（xlsx 已结单 2026-11-16，提交 fffe3ec）：读侧
  XlsxReader 产 `XlsxPackage` 透传上下文（部件路径/关系表/sheetParts），写侧
  XlsxWriter 置 package 走"透传+剪贴"路径——建模部件重生成、工作表未建模元素按
  ECMA-376 序剪贴、未建模 ZIP 条目原样字节回写（含 bin/图片）、[Content_Types]
  去重合并、关系补齐；冲突规则：建模优先/悬空关系丢并记 warning/chartsheet 等
  按部件透传。语料 `tests/baseline/xlsx/com_passthrough_v1`（Excel COM 生成，含图表/
  绘图/图片/批注/VML/打印设置/表/主题/calcChain 共 10 类未建模部件 + provenance）。
  闸门：fp --roundtrip 全量 **38/38 PASS**（事实级）；COM 重开矩阵报 37/37 且无
  修复提示，但执行证据目录已被工作区清理，**当前不可复跑**，需在有 Excel 的机器上
  重跑补记
- [x] 未建模部件 pass-through（docx 已结单 2026-11-19，提交 7f328be；pptx 已结单
  2026-11-19，提交见本波次）：读侧产 `DocxPackage`/`PptxPackage` 透传上下文（原包
  字节 + 部件路径表 + 关系 id 映射 + 根命名空间属性），写侧置 package 走
  "透传+剪贴"——建模部件在**原路径**重生成（关系 id 沿用原号）、未建模部件字节
  原样回写、[Content_Types]/rels 增补合并（保原 id、丢悬空）；pptx 另有原文留存
  通道（bodyPr/autofit/spLocks/几何调整/项目符号/域/段落尾格式等按 ECMA-376
  schema 位插回）与根级未建模子元素分段（PptRawBuckets）。语料：docx
  `tests/baseline/docx/com_synth_v1`、pptx `tests/baseline/pptx/ppt_synth_v1`
  （`tools/mkcorpus` 合成，无外部程序）。闸门：`tests/gates/{docx,pptx}_gate.zan`
  ——**判据不依赖 Office**（部件字节保真/内容不丢/关系闭合/内容类型覆盖/逐局部名
  元素计数不减/模型往返/编辑流删页加页）。PPT 侧另修两处真缺陷：删页后原关系成
  孤儿（建模型关系按模型引用表清理）、重建部件丢 bodyPr autofit 与 cNvSpPr
  （补原文留存通道）
- [x] xlsx 语义降级项（结单 2026-11-19）：共享公式从属格偏移**已翻译**（按 si 表 +
  主格位移，`FormulaShift` 保留 `$` 绝对标志，主格须先出现，否则留空 + warning；
  **si 按工作表作用域**，ECMA-376 §18.3.1.40——语料第二张表另起 si=0 组即为此设
  的回归点）；theme 色**已解析成 RGB**（`xl/theme/theme1.xml` 的 `a:clrScheme`，
  主题索引序 0=lt1/1=dk1/2=lt2/3=dk2/4..9=accent1..6/10=hlink/11=folHlink——与 XML
  元素序不同；tint 按 HSL 只调亮度、色相/饱和度不变，对照 Excel 公开色值：accent1
  4472C4 + (-0.25)=#2F5597 / +(0.4)=#8FAADC / +(-0.5)=#203864）；图案填充降级为
  **bgColor**（ISO/IEC 29500-1 §18.8.20：带图案的填充，单元格填充色由 bgColor
  决定，bg 缺失退 fg）、渐变填充降级为停靠点均色，均记 warning（按 xf 记一次，
  不按单元格刷屏）。语料 `tests/baseline/xlsx/xlsx_semantic_v1`（`tools/mkcorpus
  xlsx` 合成，无 Office 依赖，期望值独立推导记在 provenance）；闸门
  `tests/gates/xlsx_gate.zan` **39 用例 / 78 项全 PASS**（含该语料读侧 + 透传写侧
  两轮），负控已验（改语料 tint 或从属格 si → 闸门 FAIL）。写回时 theme 色以 rgb
  落色、共享公式逐格展开
- [ ] 精确图案/渐变填充渲染：Core `CellStyle` 只有一个单色 `fillColor` 槽，图案
  几何无处安放——需 Core M2 扩展位（字段尾部 + `StyleTable.KeyOf` 同步，走冻结
  评审）+ UI 绘制，未做

## 验证基线欠账

- [ ] **闸门判据不得依赖 Office**（2026-11-19 决定）：跨平台/无 Office 机器必须能
  复跑判据，故判据只断言**包级事实**（部件字节/关系闭合/内容类型/元素计数/模型
  往返），语料用 Office-free 合成生成器（`tools/mkcorpus`）造并入库；COM/Office
  只作**可选加分证据**，不进门禁。已落地 `tests/gates/README.md` 硬规矩三条。
  `tools/gen_corpus_docx.ps1`（Word COM 语料生成）因挂模态对话框、留僵尸 WINWORD
  进程而删除，语料已入库不再需要它
- [ ] **构建环境阻塞（SDK 在途破损）**：`--auto-stdlib` 会把 SDK 的 `Zan.Industrial`
  包一起拉进来，该包当前编译破损 → 本仓任何构建都被连累。可行口径：`--no-packages`
  + 显式枚举 `.zan-packages/`（Zan.IO/Zan.Xml/Zan.Gui/Zan.Pdf）与 SDK 包
  （Json/Net/Barcode/Security/Drawing/Globalization/Formats/Text/Diagnostics）；
  源文件多时用 `@responsefile` 绕开 Windows 命令行长度限制（例：`build/*.rsp`）。
  SDK 修好后可回归自动发现
- [ ] **已装 Gui 包与新编译器 ABI 不一致（2026-11-19 实证）**：zanc 于 2026-11-19
  03:05 重建后，内嵌资源 ABI 由 `zan_embed_list`（返回 string）改为
  `zan_embed_list_alloc`（返回 nint）；而 `.zan-packages/Zan.Gui`（11-14 安装版）
  仍自带旧 extern → **凡链接 Gui 的可执行文件都报 undefined symbol
  `zan_embed_list`**（纯库目标 `--emit-lib` 不受影响，故 UI 编译检查看不出）。
  临时处置：按上游 11-18 版把已装包两处改为 `File.zan_embed_list(...)`
  （`Gui/Media/IconSvgData.zan`、`Gui/Styling/Skin.zan`——已装目录不入库）。
  正式处置：`zan pkg_install` 刷新到含新 ABI 的 Gui 版本；上游包树当前在途
  （缺 SelectBox/Upload/EventKind 等文件），不能直接整树覆盖
- [ ] 回归探针基线丢失（2026-11-16 00:00 事故）：`_scratch/` 与 `build/` 被整体
  清空（两者均不入库、不可恢复；agent 会话记录只存最终结论不含探针源码）。历史闸门
  探针（W3 109 / W5b 131 / W6b 228 / W7 154 / Dialog 46 / w7docs 288+65 / W2a 117+62 /
  W4b 363+370 / W5a 58+77 / W6a 286 / W6c 147+47+41 / W6d / Format 3564）源码与
  二进制同时丢失，**当前不可复跑**。已恢复的部分：fp/bdiff 工具与 38 份语料（仓内，
  可重编复跑）、W8 headless 89/89 + W8 Gui 57/57 新探针（现于 `_scratch/w8/`）、
  W12 headless 模型 71/71 + W12 Gui 接线 65/65 新探针（现于 `_scratch/w12/`）。
  待办：① 调功能阶段按功能面重建各闸门探针；② 或经负责人确认后把探针基线入库
  （如 `tests/probes/`），避免再次被工作区清理带走（现 AGENTS 规定探针不入库，
  与"闸门须可复跑"存在张力，需决策）

## 缺陷

- [ ] 编译器嵌套三元类型缺陷（W5b 实证）：嵌套三元表达式对结构体/枚举类型
  （Argb/HAlign）触发 LLVM 校验失败 `E3090 PHI node operands are not the same
  type as the result`（FormatPanel_BuildSpec 现场规避为 if/else 语句赋值，
  注释在 Dialogs.zan）。与 D1 同属上游 zan-lang 缺陷，随 D1 一起择机修
- [ ] 既有 ROUND 半值浮点毛边（W4b 记录）：`ROUND(1.005,2)` Excel=1.01、本实现=1.00
  （既有 ROUND 未做 15 位有效数字校正）；新舍入族已带 Sig15 不受影响。修则触冻结
  变更评审
- [ ] D1 编译器 binder 双层缺陷（已根因定位，IR 实证）：**① 扩展方法可见性泄漏**——编译单元合并 using（§一.8 同族残留）使未 import Linq 的文件看到 Enumerable 系扩展；**② void 接收者漏闸**——扩展候选的接收者兼容检查对"类型判不出"放行。合成效应：Gui 导入 + 链式 `StringBuilder.Append`（内建签名 `void Append(object)`，builtin_api.c:52）→ 第二环被 `Enumerable.Append<T>(this List<T>,T)`（Zan.Linq Enumerable.Modern.zan:257）接住，StringBuilder 当 this 传入 → 运行期段错误。IR 铁证：Main 内 `Enumerable_Append$$string(%sb,…)`（g6.ll:2199878 附近）。污染面：生态扩展方法 243 个。修复：扩展可见性按文件 using 快照过滤 + void 接收者在扩展候选前直接拒绝；conformance 用 g11（必须 E3068）/g9 形态（必须通过）。复现矩阵 `_scratch/m0/g1~g12`；上游 zan-lang 闭包在途（call/binder 大波改动未落库，2026-11-15 复查仍 663 脏文件），补丁草案已备、待落库合入

## 引擎波次（波次 2 全部结单）

> W1 已结单：Core 冻结，conformance 119 PASS / 压力对拍 5 PASS / `--check-leaks`
> 零报告，编排会话独立复编复跑一致（摘要见对应提交正文）。
> W2b 已结单：TextLayout 12 文件，golden 75 PASS / 零泄漏，编排会话独立复跑一致。
> W2c 已结单：Docx 24 文件，round-trip 73 + 前缀容错 11 + 边界 14 全 PASS / 零泄漏，
> 编排会话独立复跑一致。
> W2a 已结单：Xlsx 读写+公式引擎（45 函数+依赖图+环检测）+CLI，conformance 117
> PASS / 零泄漏 / CLI 9 组实跑留证，编排会话独立复跑一致。
> W2d 已结单：Pptx 19 文件，round-trip 97 + 边缘容错 34（含模型往返 43）全 PASS /
> 零泄漏，编排会话独立复跑一致。

（波次 4 已结单：W4a 数字格式代码引擎新包 `Zan.Office.Format`，COM 差分 3564 断言
全过/54 SKIP 记录在案；W4b 函数库 45→113，纯增量例外授权履行完毕——既有 conformance
117+probe4 62 全绿、roundtrip 36/36、COM 差分 370/8 SKIP，摘要见提交正文。）

（W5a-fix 已结单 2026-11-15：W5a 差分证伪的条件节负号两缺陷修复，均在
`Zan.Office.Format` PickSection——① 负号抑制收窄为恰好 `<0`（condOp < 且阈值 0；
`[<=0]"neg";0.00` + -1234.5 → "-neg"，`[<=10]` 命中照旧前置）；② 两节格式回落段
autoMinus 关闭按负节语义（`[>0]"pos";0.00` + -1234.5 → "1234.50"），三节及以上
回落段行为不变。三重闸门全绿：W5a diffprobe 77 PASS/0 FAIL/2 SKIP（两条条件节行
转断言，General 关键字两行保持口径 SKIP）；W4a conformance 3564/0/54 ALL PASS
不回退（--check-leaks 同结果零报告）；fp roundtrip 36/36。API.md 实测口径/已知
边界节同步改写；diffprobe.zan 边界清单移出两行并补记修复，com_expect.facts 证据
未动。）

## 波次 6（进行中）

> 路线：表格继续做深（用户"继续"，默认方向）。引擎引用体系三层（读取/求值/平移）
> 全部双射正确；填充柄已接 FormulaShift。剩 W6 收账与 W7 布局波次（见 M1 区）。

- [ ] W6b 接线收尾：**已验收提交**——EmitFillCopy 接 FormulaShift（逐目标格
  位移、null 回落、一个撤销单元），探针 162→228、W3 109、W5b 131 不回退、
  fp 37/37、零泄漏；OfficeSmoke 重建。摘要见提交正文（ui: W6 收尾）。

## M1 表格编辑器（进行中里程碑）

> W3 已结单：`Zan.Office.UI` v1（GridMetrics/EditorDoc/GridModel headless 三件 +
> GridControl/EditorShell Gui 层）+ `app/OfficeSmoke` 冒烟窗体。headless conformance
> 109 PASS / 零泄漏（编排会话独立复编复跑一致），roundtrip 基准 36/36 不回退，
> 冻结五包零改动，实机冒烟待用户验收（步骤见提交正文/交付报告）。

- [ ] 剪贴板 HTML 富文本（依赖 M0-10 平台扩展；纯文本 TSV 已由 W5b 交付）
- [ ] 多 sheet 成组选择、公式栏实时预览与函数提示、填充样式复制
  （列宽/行高拖拽改宽已由 W8 结单：列头右缘/行头下缘 ±3px 热区拖拽 → 预览线 →
  释放提交一个撤销单元，双击列界自适应保持）
- [ ] W7 功能布局：**已验收提交**（d4efa17 + b89989b）——OfficeShell 统一框架 +
  三窗体骨架齐（表格 39 命令映射/文字 DocShell/演示 PresShell），851 新断言、
  六重回归不回退；Gui 依赖收敛 ShellWidgets 一处。摘要见提交正文。
  调功能阶段账目在 docs/API.md W7a/W7b 边界节与能力映射表
- [x] 文件选择器浮层（已结单 2026-11-16，W8）：headless `FilePickerModel`
  （目录状态机/过滤/路径解析/确认取消）+ Gui 皮 `FilePickerPanel`（470×380 居中
  浮层：目录行+过滤类型+[上级]+列表（单击选中/双击进入/双击文件确认/滚轮）+底部
  文件名输入(Enter=确认)+错误行+页脚[打开|保存][取消]）；三窗体统一接线
  （表格 xlsx / 文字 docx / 演示 pptx），命令中心 overlay=4/5 触发，宿主经 weak
  relay 回调（FilePickerRelay/DocPickerRelay/PresPickerRelay，不成环）；开档失败
  留开浮层给错误行。探针：headless 89/89 + Gui 57/57，零泄漏
- [x] 文字编辑模型与文字窗体可写（结单 2026-11-16，W12）：headless `DocEditModel`
  （光标/选区/插入/退格/并段/剪贴/格式/对齐/快照撤销域）+ UI 层 `DocCaretMap`
  （TextLayout 无命中测试 API，命中与光标 x 映射自建，逐码点度量同排版口径）；
  `DocShell` 接线：WM_CHAR 键入、键位（方向/Home/End/退格/Delete/回车/Tab）、
  Ctrl 族（Z/Y/C/X/V/B/I/U/A/S）、点选定位光标 + Shift 扩选、选区高亮与光标绘制、
  IME 组合窗跟随、编辑后重排与字数刷新；菜单编辑族由灰显改为已接。模型码点 ↔
  布局码点两套空间经 `LayoutCpOf`/`ModelCpOf` 精确换算（段内软换行占位不丢）。
  探针：headless 模型 71/71 + Gui 接线 65/65；W8 两闸门 89/89、57/57 不回退
- [ ] 演示窗体剩余项：图片/表格/图表插入、主题/页面设置、切换效果/声音、
  查找替换、母版编辑、文本框自动排版（**放映（含设置放映方式）/缩放/真缩略图
  已结单 2026-11-19，见下**）
- [x] 演示窗体放映/缩放/真缩略图（结单 2026-11-19，W13b）：headless
  `PresViewModel`（缩放档位 10..400%/适应窗口、滚动钳制、放映状态机、放映
  方式）+ `PresCommander` 接线（pres.show.begin/current/setup、pres.view.normal/
  zoomin/zoomout/zoomfit）+ `PresShell` 渲染（放映态整窗黑底+等比白页、Esc/方向/
  空格/Home/End 换页、单击换片可关、末页结束画面、F5/Shift+F5、定时换片用
  动画帧当定时器——Zan.Gui 无 Timer）+ `PresShowSetupPanel` 浮层（范围/循环/
  单击换片/定时间隔）+ 真缩略图（每页形状清单缩放绘制，文档变更失效重算）。
  探针 `_scratch/w13b/pres_view.zan` 72/72 + `pres_view_gui.zan` 69/69；
  W12b 演示 118/79、W12 文字 71/65、W8 89/57 全不回退；泄漏零报告；UI 包
  1082 文件编译通过；`OfficeSmoke` 应用可编可跑（实窗放映/缩放手感待用户验收）
- [x] 表格缩放与行高列宽对话框（结单 2026-11-24，W12c）：`GridModel` 缩放状态（50..400%、
  档位 50/75/100/125/150/200/300/400、`ColWAt`/`RowHAt`/`FontPx`/`ScreenPxToModel`）+
  选区批量行高/列宽（`SetRowHeightSelection`/`SetColWidthSelection` 走 Core 一次撤销、
  越界拒绝）；`GridControl` 全量像素换算随缩放（拖拽写回还原 100% 口径、Ctrl+滚轮、
  Ctrl+=/-/0）；`ShellMenu`/`ShellCommands` 接通「视图 → 放大/缩小/100%/缩放...」与
  「格式 → 行高.../列宽...」；`Dialogs` 新增 `ZoomPanel`/`SizePanel`（`FormatCode.General`
  预填防 `8.4299999999999997` 浮点毛边），`EditorShell` 互斥浮层与直命中输入框，
  `ShellStatusBar` 右侧显示当前缩放百分比。探针 `_scratch/w12c/sheet_view.zan`
  63/63 + `sheet_view_gui.zan` 57/57（`--check-leaks` 零泄漏）；W8 57/57、W13b 69/69、
  三包门禁（xlsx 78/78、docx 2/2、pptx 2/2）全绿；`OfficeSmoke` 1086 文件编译通过
- [x] 表格排序与自动筛选（结单 2026-11-24，W12d/W12e）：`FindReplace.zan` 新增
  `SheetDataOps.DetectRegion`（8 邻域 BFS 连续数据区探测）、`SheetSort`（数值感知 /
  大小写不敏感 / Number<Text<Bool<Error 序 / 空白恒置底 / 稳定排序 / 值与 `styleId`
  随行迁移 / `CompositeCommand("排序")` 一次撤销 + 全量重算 / 含公式区域拒绝）与
  视图级 `SheetFilterState`（不改 Core、不污染撤销栈，多列交集 / 关键字包含 / 唯一值勾选）；
  `GridModel` 挂接 `filter`（`IsRowHidden` 统筹筛选行与 Core `Row.hidden`，`RowHAt`
  隐藏行返 0 使滚动/行高/键盘非跳转上下移自动跳过）、`GridControl` 表头行筛选小按钮
  绘制/点击与行缘跳过隐藏行、`ShellMenu`/`ShellCommands` 接通「数据 → 排序.../筛选.../
  清除筛选」、`Dialogs` 新增 `SortPanel`/`FilterPanel`（含关键字输入框与可滚动勾选区）、
  `EditorShell` 浮层互斥与命中接线。探针 `_scratch/w12d/sort_filter.zan` 67/67 +
  `sort_filter_gui.zan` 36/36（`--check-leaks` 零泄漏 + 优化编译全绿）
- [x] 文字窗体多页渲染、翻页/缩放、查找替换与页面设置（结单 2026-11-24，W12f）：
  `DocEdit.zan` 新增 `InsertPageBreak`（`pageBreakBefore=On`）、`ApplyPageSetup`/
  `ToggleOrientation`（带边距合法性校验与快照撤销）、`FindNext`/`ReplaceOne`
  （保留 run 格式）/`ReplaceAll`（UTF-8 安全 ASCII 大小写折叠，一次撤销）及
  `DocViewModel`（页码/滚动/50..400% 缩放/适应页宽）；`DocCaretMap` 新增
  `LineAtYOnPage`/`FirstLineOfPage`/`HitTestOnPage` 修复多页点选落页问题；
  `ShellMenu` 启用查找替换/页面设置/翻页/缩放项；`DocShell` 完成多页堆叠渲染与
  纵向滚动条、状态栏翻页与缩放按钮、`DocFindPanel` / `DocPageSetupPanel` 互斥
  浮层、Ctrl+F/H/Enter/+/-/0 与 PageUp/PageDown 与 Ctrl+滚轮缩放接线。探针
  `_scratch/w12f/doc_view_ops.zan` 100/100 + `doc_view_ops_gui.zan` 56/56
  （`--check-leaks` 零泄漏 + 优化编译全绿），W12 原探针 71/71、65/65 不回退
- [x] 三端 PDF 导出引擎与 UI 接线（结单 2026-11-24）：新增纯 headless 包
  `packages/Zan.Office.Pdf`（复用 `.zan-packages/Zan.Pdf` 的 `PdfBuffer`/`PdfColor`/
  `PdfPageSize`，零 `Zan.Gui` 依赖）：`PdfCanvas`（Type1 Helvetica 标准字体 +
  Type0 `STSong-Light` + `UniGB-UCS2-H` + `FontDescriptor` 双字体 PDF 1.4 写器，
  支持中英文混排、加粗/斜体/下划线/删除线/高亮/虚线/圆角矩形/椭圆/裁剪栈）、
  `PdfFontMetrics`（`IFontMetrics` 适配器，Helvetica AFM 宽度 + 1.0em CJK）、
  `XlsxPdfExporter`（横版 A4 网格分片分页、合并单元格统一底色、边框与网格线、
  `FormatCode`/`NumText` 展示格式与自动换行）、`DocxPdfExporter`（`DocPageSetup`
  页面与 3 级样式继承、`TextLayoutEngine` 分页、混合 run 样式与两端对齐、
  `DocTable` 跨格/跨页表格）及 `PptxPdfExporter`（每页一页按 `slideW`/`slideH`
  等比映射、`PptInherit` 继承链、形状与垂直锚定多行文本）；UI 三窗体
  `EditorShell`/`DocShell`/`PresShell` 接入「文件 → 导出 PDF...」（`ShellCmd.FileExportPdf`
  → `overlay = 13` → `FilePickerModel.mode = 2` 补 `.pdf` 并导出）。探针：headless
  `_scratch/pdf/pdf_export_probe.zan` 19/19 + UI `_scratch/pdf/pdf_ui_probe.zan` 19/19
  （`--check-leaks` 零泄漏 + 优化编译全绿），Python `pymupdf`/`pypdf` 解析与渲染图
  目检全绿；`OfficeSmoke` 1092 文件编译通过
- [x] `app/ZanOffice` 产品外壳（结单 2026-11-24）：新增产品应用外壳
  `app/ZanOffice/`（`OfficeSettings.zan`、`OfficeTabModel.zan`、`OfficeAppShell.zan`、
  `ZanOffice.zan`）并在 `EditorShell`/`DocShell`/`PresShell` 补齐最小嵌入宿主支撑
  （`hostTop` / `embeddedHost` / `pendingExit`）。能力：开始页（新建表格/文字/演示
  卡片、统一文件选择器打开 `.xlsx`/`.docx`/`.pptx`、3 个内置示例快捷入口、最近文档
  MRU 最多 12 条倒序去重与单条清除）；多文档标签页（固定「开始」页、路径去重激活、
  脏标记 `*`、`Ctrl+Tab`/`Ctrl+Shift+Tab`/`Ctrl+W`/`Ctrl+O`/`Esc`、邻近回落、切换
  自动清理输入子树）；设置浮层（浅色/深色主题即时切换 `app.SetDark`、新建表格默认
  网格线、新建文字默认字号 8..36pt、自动保存间隔 关/30s/60s/5min 单调钟轮询、清空
  MRU、恢复默认），UTF-8 行式配置落盘 `.zan-office/settings.ini`。探针：headless
  `_scratch/app/app_headless_probe.zan` 38/38 + Gui `_scratch/app/app_gui_probe.zan`
  25/25（`--check-leaks` 零泄漏 + 优化编译全绿）；`build/ZanOffice.exe`（1095 文件）
  与 `build/OfficeSmoke.exe`（1092 文件）双双编译通过
- [ ] 表格功能剩余项：CSV 双向、多 sheet 成组/公式提示/填充样式复制
- [ ] 文字窗体剩余编辑项：图片/表格/页码插入、样式应用、引用（目录/脚注）、拼写检查
- [ ] 结构命令（插删行列）公式引用翻译——Core 未做，属冻结变更，需评审后才动
- [ ] 重算结果进撤销域的步数语义（"撤销一次输入"需两步）——根治需 Core 跨格事务语义，同上需评审
