# Zan.Office.UI — 公开 API 清单（W7 / W7b）

- 版本：W7b（2026-11-15，W7a OfficeShell 壳层 + W7b 文字/演示窗体骨架）
- 状态：草案——随里程碑迭代演进；Core/Xlsx/Format 对接口径以各自 docs/API.md 为准。
- 命名空间：`Office.UI`（唯一）。
- 依赖方向：`Zan.Gui` + `Zan.Office.Core` + `Zan.Xlsx`（NumText）+
  `Zan.Office.Format`（FormatCode，W5b 展示接线）+ **W7b 起 `Zan.Docx` +
  `Zan.Pptx` + `Zan.TextLayout`** + **`Zan.Office.Pdf`（三端 PDF 导出）**
  （单向，无反向——引擎包零 Gui/零 UI 依赖不变）。
- **headless 分层**：`GridMetrics` / `EditorDoc` / `GridModel` / `ClipboardOps` /
  `FindReplace` / `SelectionStats`（+ EditorDoc.zan 内的 `StyleApplySpec`）、
  **W7 壳层模型** `ShellMenu`（MenuBarModel/MenuItem/MenuSpec/ShellCmd/DocCmd/
  PresCmd/MenuSpec/ShellMenus/DocMenus/PresMenus/ToolItemSpec）+
  `ShellCommands`（ShellCommandCenter/CmdResult）、**W7b 窗体 headless 面**
  `DocShell.zan` 内的 `DocDocState`/`DocCommander`/`DocPipeline` 与
  `PresShell.zan` 内的 `PresDocState`/`PresCommander`/`PresShapeView`/
  `PresLayout`（全部零 Gui 依赖，可独立编译进 CLI/服务端/AI 自动化）；
  `GridControl` / `EditorShell` / `ShellWidgets`（ShellMenuBar/ShellToolBar/
  ShellStatusBar/ShellDialog + ShellCmdSink）/ `Dialogs`（FindPanel/FormatPanel，
  ShellDialog 消费者）/ **W7b `DocShell`/`PresShell`（含 DocCanvasMetrics 度量
  适配器）** 是 Gui 层皮。headless conformance（`_scratch/w3-ui/conformance.zan`，
  109 PASS / 零泄漏）只枚举 W3 三件；W5b 探针（`_scratch/w5b-ui/w5b.zan`，
  131 PASS / 零泄漏）枚举 headless 五件；W6b 探针（`_scratch/w6b-ui/w6b.zan`，
  228 PASS / 零泄漏）枚举 headless 六件；W7 探针（`_scratch/w7-shell/w7.zan`）
  枚举全件（含 Gui 层件的无窗构造回归）；**W7b 探针（`_scratch/w7-docs/w7docs.zan`，
  288 PASS / 零泄漏）枚举全件但不实例化 Gui 对象（泄漏闸门），无窗构造回归在
  `w7docs_gui.zan`（65 PASS，行为闸门）——与 w7/w7_dialog 分工同形**。
- **W7 壳层策略（用户口径：布局先完成、功能最后调）**：三件套共用的壳层框架
  一次做在 OfficeShell，Gui 依赖收敛到这一处；深度交互行为后置，等 Gui 上游
  清理落定再调（适配点清单见交付报告）。
- 坐标/单位口径：全部沿用 Core 冻结口径（0 基行列；列宽=字符单位；行高=磅）。

## 选型备忘（W3 落点）

1. **渲染与计算分离**：视图模型产出"画什么"（选区/滚动/编辑缓冲），控件负责
   "怎么画"（Canvas 图元）。同一套 GridModel 逻辑无头可测，也可接其他前端。
2. **命令层统一入口**：一切交互编辑（网格键鼠、公式栏、Delete、样式自适应宽、
   增删表/重命名）经 `EditorDoc` → `CommandHistory.Execute`；打开文件走
   Sheet 写原语 + `history.Clear()`（Core 对接口径）。
3. **重算进撤销域，撤销后摘钩同步**：引擎 `writeValue` 钩子接到
   `SetCellValueCommand`（Core 使用范式）；Undo/Redo 之后缓存不可信，
   `SyncAfterHistory()` 摘钩直写全量重算，不产生新命令——缓存是派生状态，
   撤销还原的是事实。同格连续输入的合并语义由 Core 维护，UI 不干预。
4. **公式清除必须重建依赖图**：`ApplyCellInput`/`ClearCells` 在清掉公式后
   `engine.RebuildGraph()` 再 `MarkDirty+RecalculateDirty`——否则引擎对
   "已无公式"的脏格写回 Blank，产生幻影撤销命令（探针实证）。
5. **借根（borrowed root）宿主**：EditorShell 作为 `app.rootControl`，但公式栏/
   重命名框/网格不挂壳的 children——外壳覆写 `HitTest/FindInputFocus/
   ContainsInputControl` 把指针与焦点路由进三个宿主件（InputRootAdapter 同族
   的轻量形态）。这样每帧摆位完全显式，不依赖 CSS 布局。
6. **文档面恒浅色**：网格面/行列头用固定浅色板（Office 惯例：文档画布不随
   皮肤变暗），公式栏/标签带走 app 主题色。
7. **ARC 纪律**：闭包不捕获宿主 this（WireEngine 捕获 wb/history 字段快照，
   无环，`--check-leaks` 零报告）；状态全部实例级，无包级 static。
8. **滚动单一事实源（W6b）**：滚动状态只有 firstRow/firstCol(+像素残量) 一份
   （GridModel）；滚动条（Gui）只读 VScrollPosPx/VScrollMaxPx 换算 thumb 几何、
   只经 ScrollVPx/ScrollWPx 驱动——滚轮/键盘/冻结钳制改同一对字段，视图随时
   重读，无第二状态可失步。内容范围（已用区）与滚动位置都带脏标缓存（编辑/
   切表失效），避免每帧 O(已用区) 重算。
9. **填充 = 一条线一个语义决定（W6b）**：ApplyFill 按列/行拆"线"，每条线预检
   （全数值？日期格式？任一公式？）定语义（等差/日步进/循环复制），逐目标格
   发命令进一个 CompositeCommand——与粘贴同构（合成命令 + 公式缓存写回各自
   进撤销域）。

## namespace Office.UI — headless 五件（W3 三件 + W5b 两件 + StyleApplySpec）

| 类型 | 形态 | 职责 |
|---|---|---|
| `GridMetrics` | static class | 像素↔模型单位换算；单元格展示文本（W5b：numberFormat 非空走 FormatCode，空走 General；布尔/错误/文本原样）；输入解析（NumText 严格数字 → TRUE/FALSE → 文本）；状态栏数字显示 + 日期格式识别（W6b） |
| `EditorDoc` | class（实例级） | Workbook + CommandHistory + FormulaEngine 三件套装配；打开/保存；编辑提交出口；粘贴/样式应用（W5b）；填充（W6b）；撤销后缓存同步 |
| `GridModel` | class（实例级） | 选区/活动格/滚动/编辑态状态机；键位语义落地（方向/Ctrl+方向/F2/Enter/Tab/Esc/Delete/Home/End/Page）；码点级编辑缓冲；复制/粘贴/跳转（W5b）；冻结结构位（W5b 接通）；滚动条单一事实源 + 填充入口（W6b） |
| `ClipboardOps` | static class（W5b） | 选区 → 纯文本 TSV（Office 口径）；TSV → 矩阵解析 |
| `FindReplace` | static class（W5b） | 单表查找/替换引擎（值/公式双口径、大小写开关、回绕、全部替换一个撤销单元） |
| `SelectionStats` | class（W6b） | 选区统计（Office 口径：均值/计数/数值计数/最小/最大/求和；只走既有记录稀疏迭代，空选区隐藏） |
| `StyleApplySpec` | class（W5b，EditorDoc.zan 内） | Ctrl+1 应用规格：numberFormat/align/bold/italic/setFill+fill |

### 关键签名

```
// GridMetrics
const int MDW = 7;  const int COL_PAD_PX = 5
const int DEFAULT_COL_PX = 64;  const int DEFAULT_ROW_PX = 20
static int    ColPx(double chars)              // px = round(chars*7+5)
static double ColChars(int px)                 // 反算（双击列界写回用）
static int    RowPx(double points)             // px = round(pt*96/72)
static double RowPoints(int px)
static int    ColWidthPx(Sheet, int col) / RowHeightPx(Sheet, int row)
static string BarText(Workbook, Sheet, int row, int col)
              // 公式栏原文：公式带 '=' 显示，其余展示文本；空格 ""
static string CellDisplay(Workbook, Sheet, int row, int col)
static string ValueDisplay(Workbook, Sheet, kind, number, flag, err, textId, styleId)
              // W5b：数字 numberFormat 非空 → FormatCode.Format（日期/分数/百分比/
              // 货币/科学计数全通，display-only 不影响落盘）；空/"General" →
              // GeneralNumber 不回退；文本/布尔/错误原样（@ 节 v2）
static string GeneralNumber(double v)          // 整数纯形 / NumText 精确十进制展开
static string NumberFormatOf(Workbook, int styleId) / StyleOf(Workbook, int styleId)
static bool   IsFormulaText(string text)       // '=' 开头（长度 ≥ 2）
static CellValue ParseInput(string text)       // 非公式输入 → Number/Bool/Text/Blank
// W6b 状态栏显示口径：
static string StatusNumber(double v)           // 15 位有效数字收敛 + 最短往返形态
                                               // （0.1+0.2 → "0.3"、2.675 → "2.675"，
                                               // 非 NumText 的 17 位精确展开）；整数/
                                               // 极端量级走既有口径
static bool   IsDateNumberFormat(string code)  // 日期类格式启发式：非字面量位有 'y'
                                               // 或 'd'+'m' 并存（引号/转义内不计；
                                               // 时间码 h:mm 不触发）

// EditorDoc
EditorDoc()                                    // 空簿（自带 Sheet1）+ 历史引擎
static EditorDoc OpenFile(string path)         // 总是返回实例；失败 wb=空簿 + lastError
bool  SaveTo(string path)                      // XlsxWriter；失败 false + lastError
Sheet ActiveSheet()  / int ActiveSheetIndex()
void  SetActiveSheet(int index)
void  SyncAfterHistory()                       // 撤销/重做后摘钩直写全量重算
bool  ApplyCellInput(int sheetId, int row, int col, string text)
       // 编辑提交唯一出口："" 清空（有公式→复合）、"=…" 设公式、
       // 其余解析成值（覆盖公式时复合"值+清公式"）；成功后 MarkDirty+RecalcDirty
bool  ClearCells(int sheetId, RangeRef sel)    // Delete：既有格复合清空，一个撤销单元
bool  ApplyTsv(int sheetId, int row, int col, List<List<string>> matrix)
       // W5b 粘贴：Office 输入口径分流（""清空/"="公式/ParseInput 落值，覆盖公式
       // 复合"值+清公式"），全部格一个 CompositeCommand；按需 RebuildGraph +
       // 逐格 MarkDirty + RecalculateDirty；越界格跳过
bool  ApplyStyle(int sheetId, RangeRef sel, StyleApplySpec spec)
       // W5b 样式应用：逐格 Clone 现样式覆盖规格字段 → Intern 去重 → 同行连续
       // 同 id 合并为 SetCellStyleCommand → 一个 CompositeCommand（一次撤销）；
       // 空格新建"格式化空格"（撤销回收）；面积超 STYLE_AREA_CAP(65536) 拒绝
       // （false + lastError，不入撤销域）
int   AddSheet(string name)                    // AddSheet 命令；成功返回 id，失败 -1
bool  RenameSheet(int sheetId, string newName)
// 字段：wb, history, engine, filePath, lastError, warnings

// W6b 填充（填充柄提交出口；headless 全语义可测）：
const long FILL_AREA_CAP = 65536               // 填充目标区格数上限
bool  ApplyFill(int sheetId, RangeRef source, RangeRef target)
       // target 必须包含 source 且只单向扩展（上/下/左/右，对角拒绝）；
       // target==source 或全空填充 = true 且零命令。系列语义（按列/行一条线）：
       //   源全数值 ≥2 格 → 等差（步进=前两格差；下/右延伸、上/左回推）；
       //   单数值格 → 复制；但日期格式（IsDateNumberFormat）单数值格默认
       //   日步进 ±1（序列值直接加/减天数）；
       //   其余（文本/布尔/错误/空/混合，含任一格有公式）→ 原样循环复制
       //   （下/右 顶→底|左→右 循环；上/左 底→顶|右→左 循环）；
       //   公式格 = FormulaShift 引用平移 + 重算（W6a 接线，Office 口径）：逐
       //   目标格按位移 (r-sr, c-sc) 调 Shift（同一列向下填充每行位移不同）；
       //   相对/绝对/混合/区域/跨表/出界 #REF! 全语义；Shift null 出按"原样复制"
       //   回落 + lastError。
       // 全部目标格一个 CompositeCommand("填充")；成功后按需 RebuildGraph +
       // 逐格 MarkDirty + RecalculateDirty（公式缓存写回经 writeValue 进撤销域，
       // 与粘贴同口径；平移后公式引用公式格时，引擎拉取式求值会额外写回依赖
       // 公式格——深度按依赖闭包计，撤销步数语义同粘贴）。越界目标钳到
       // MaxRows/MaxCols；面积超上限拒绝（false + lastError，不入撤销域）

// ClipboardOps（W5b）
const long COPY_CELL_CAP = 65536               // 复制/粘贴格数上限
static string BuildSelectionTsv(Workbook, Sheet, RangeRef)
       // 矩形全量铺开（空格补位）、列 \t、行 \r\n 无尾终结符；公式格给缓存值
       // 展示文本（Office 口径）；超上限 null
static List<List<string>> ParseMatrix(string tsv)
       // 兼容 \r\n/\n 行界与尾终结符（尾空行吞掉、中间空行保留）、字段不裁剪

// FindReplace / FindQuery（W5b）
FindQuery { text; matchCase; matchFormula }    // 值口径恒开；公式口径可选（默认 true）
static void CollectCells(Sheet, List<long>)    // 行主序既有格（升序 PackRC 自包装键）
static bool Matches(Workbook, Sheet, row, col, FindQuery)
       // 值口径 = CellDisplay 展示文本；公式口径 = "=" + 原文（两口径都命中时
       // 公式口径优先用于替换）
static bool FindNext(Workbook, Sheet, FindQuery, fromRow, fromCol, out row, out col)
       // 起点之后行主序；找不到回绕（含起点本身）；空查询/空表 false
static int  ReplaceAll(EditorDoc, int sheetId, FindQuery, string replacement)
       // 当前表全部替换一个撤销单元；返回格数；空查询/表不存在/命令失败 -1、
       // 无命中 0（不产生命令）；公式口径命中仍以 '=' 开头 → 更新公式（重算刷新），
       // 否则落值清公式（Office "Values" 同向）；成功后按需 RebuildGraph+重算

// SheetDataOps / SheetSort / SheetFilterState（W12d/W12e，位于 FindReplace.zan）
static bool DetectRegion(Sheet, int row, int col, out RangeRef region)
       // 以活动格（或 8 邻域非空起格）作 BFS 连通分量，产出最小包围连续数据区
static bool SheetSort.ResolveSortRange(Sheet, RangeRef sel, int activeRow, int activeCol, out RangeRef range, out string err)
static bool SheetSort.CanSort(Sheet, RangeRef range, bool hasHeader, out string err)
static bool SheetSort.Apply(EditorDoc, int sheetId, SheetSortSpec spec, out string err)
       // 稳定排序（Number < Text < Bool < Error，空白恒置底），值与 styleId 随行迁，
       // 一个 CompositeCommand("排序") + 全量重算；含公式区域显式拒绝
SheetFilterState // 视图级筛选状态（挂 GridModel.filter）：Enable/Disable/IsRowHidden/
                 // HasColFilter/UniqueValues/SetColFilter/ClearColFilter/ClearAllFilters/Recompute

// GridModel（W5b 增补）
string CopySelectionText()                     // 选区 → TSV；null = 超上限
bool   PasteText(string tsv)                   // TSV → 矩阵粘贴到活动格；编辑态拒绝
void   JumpTo(int row, int col)                // 查找落点：收起单格选区、取消编辑
// freezeRows/freezeCols：W5b 接通——构造/ResetView 从 Sheet.freezeRows/freezeCols
// 同步；ClampScroll 以冻结边界为滚动下限

// W6b 填充柄：以当前选区为源、target（含源）为目标提交填充；编辑态拒绝。
bool   FillTo(RangeRef target)

// W6b 滚动条模型（单一事实源在 firstRow/firstCol(+像素残量)；滚动条只是视图，
// 滚轮 ScrollByPx / 键盘 EnsureVisibleIn / 冻结 ClampScroll 改同一对字段——
// 位置换算随时重读，天然同步）：
void   InvalidateExtent()                      // 编辑改格/列宽行高变化后调用
int    VScrollMaxPx(int gridH) / HScrollMaxPx(int gridW)
                                               // 最大滚动量 = 内容 − 视口（内容 =
                                               // 已用区 + 尾部一屏余量；空表 0）
int    VContentPx(int gridH) / HContentPx(int gridW)
                                               // 内容总高/宽（thumb 比例用）
int    VScrollPosPx() / HScrollPosPx()         // 当前滚动位置 px（相对冻结边界；
                                               // posDirty 缓存，随 firstRow 变化复算）
void   ScrollVPx(int pos, int gridH) / ScrollWPx(int pos, int gridW)
                                               // 绝对滚动（thumb 拖拽/翻页驱动），
                                               // 钳制 [0, max]，状态落 firstRow(+残量)

// W12c 视图缩放与选区行列尺寸（只改像素口径，模型/落盘仍是 100% 真实数值）：
void   SetZoom(int pct)                        // 钳制 [50, 400] + InvalidateExtent
void   ZoomIn() / ZoomOut()                    // 档位 50/75/100/125/150/200/300/400
string ZoomLabel()                             // "100%"
int    ColWAt(Sheet sheet, int col) / ColW(int col)   // 缩放后列宽 px
int    RowHAt(Sheet sheet, int row) / RowH(int row)   // 缩放后行高 px
int    DefaultRowPx() / DefaultColPx()         // 缩放后默认行高/列宽 px
int    FontPx(int basePx)                      // 缩放后文档面字号 px
int    ScreenPxToModel(int px)                 // 屏幕 px 还原 100% 模型 px
bool   SetRowHeightSelection(double points)    // (0, 409]；选区覆盖全部行一次撤销
bool   SetColWidthSelection(double chars)      // (0, 255]；选区覆盖全部列一次撤销
double CurrentRowHeight() / CurrentColWidth()  // 活动行/列当前模型尺寸（对话框预填）

// GridModel
GridModel(EditorDoc doc)                       // 绑定活动表；选区 A1；滚动归零
Sheet Sheet()                                  // sheetId 失效回落活动表
void  ResetView(int sheetId)                   // 切表复位：选区/滚动/编辑态
RangeRef Selection()  / bool HasRange()
bool  MoveActive(int dRow, int dCol, bool extend, bool jump)
       // 方向键；extend=Shift 扩展；jump=Ctrl 数据区跳边（连续段末/下一非空/边界）
void  MoveHome(bool ctrl) / MoveEnd(bool ctrl) / MovePage(int rows, int dir)
void  MoveWithin(int dRow, int dCol)           // 多格选区内 Enter/Tab 循环走格
void  ScrollByPx(int dy, int dx)               // 滚轮：整行/列步进 + 像素残量，钳制
void  EnsureVisibleIn(int row, int col, int gridW, int gridH)   // 滚入视口（最小滚动）
void  BeginEdit(bool keepText, string seed)   // F2/双击带原文；直接键入以 seed 起步
bool  EditInsertText(string s) / EditBackspace() / EditDeleteChar()
bool  EditMoveCaret(int dir) / EditHome() / EditEnd()
bool  CommitEdit(int dRow, int dCol)           // 提交 + 按 dRow/dCol 移动；失败保留编辑态
void  CancelEdit()                             // Esc
bool  SubmitText(int row, int col, string text) // 公式栏提交（无编辑态前提）
bool  DeleteSelection()
void  ClampScroll()
// 字段：doc, sheetId, anchorRow/Col, activeRow/Col, firstRow/Col(+Off 像素残量),
//       editing, editRow/Col, editText, editCaret（UTF-8 字节下标，恒在码点边界）,
//       freezeRows, freezeCols（W5b 接通：随 Sheet 同步，滚动钳制生效）
```

## namespace Office.UI — 壳层框架（W7，headless 模型 + Gui 层皮）

### 壳层模型（headless，零 Gui 依赖——ShellMenu.zan / ShellCommands.zan）

| 类型 | 形态 | 职责 |
|---|---|---|
| `ShellCmd` | static const | 命令 id 常量（菜单/工具栏/右键/快捷键共用一套）：`FileNew/FileOpen/FileSave/FileSaveAs/FileExportPdf/FileExit`、`EditUndo/EditRedo/EditCut/EditCopy/EditPaste/EditFindReplace`、`ViewFreezeRow/ViewFreezeCol/ViewZoom/ViewZoomIn/ViewZoomOut/ViewZoom100`、`InsertRow/InsertCol/InsertSheet`、`FormatCell/FormatRowHeight/FormatColWidth/FormatBold/FormatItalic/FormatQuickFill`、`DataSort/DataFilter`、`HelpAbout`、`CellClear`；**W7b 同文件增补 `DocCmd`**（doc.* 18 个）**与 `PresCmd`**（pres.* 14 个，见文字/演示窗体节） |
| `MenuItem` | class | 菜单项：`id/label/accel/accelKey/accelMods/enabled/separator`；工厂 `Cmd(id,label,enabled)`、`Accel(...,key,mods,enabled)`、`Sep()`。enabled=false = 禁用占位（灰显可点但不动作 → "未实现"状态栏反馈） |
| `MenuSpec` | class | 下拉菜单：`id/label/mnemonic（ASCII 助记，Alt+字母）/items` |
| `MenuBarModel` | class | 菜单条模型：树 + 下拉/右键状态 + 键盘路由（headless 可测）。`Add/MenuCount/MenuAt/FindItem/IsOpen/OpenMenu/CloseAll/OpenContext/SelectItem/ActivateByAlt/HandleKey`；`lastAction/lastEnabled` 携带最近执行 |
| `ToolItemSpec` | class | 工具栏项：`id/label/kind（0 按钮 1 分隔）/enabled`；工厂 `Btn/Sep` |
| `ShellMenus` | static | 默认构建：`BuildTableDefaults()`（七菜单全树）、`BuildCellContext()`（右键）、`BuildTableToolbar()`（单行工具条） |
| `CmdResult` | class | 命令结果：`handled/ok/status/clipboardOut/overlay（0无 1查找 2替换 3格式 4打开 5保存 6缩放 7行高 8列宽 9排序 10筛选 11/12翻页 13导出PDF）/rebindNew/exit/changed` |
| `ShellCommandCenter` | class | 命令中心（壳层 Gui 依赖收敛点）：`Run(id, pasteTsv)` 中央分发 + 各命令直调方法（含 `ExportPdf`/`ExportPdfToPath`、`Undo/Redo/...`）；字段 `doc/model/quickFill/menus` |

```
// MenuBarModel（headless 键盘路由；键码 = Windows VK，返回 0 不消费 / 1 消费 /
// 2 消费并执行——lastAction/lastEnabled 携带结果）
int  HandleKey(int keyCode)          // 下拉开：←→ 切换（回绕）、↑↓ 移高亮
                                     //（跳过分隔线、端点不回绕）、Home/End、
                                     // Enter 执行、Esc 关闭；右键开：↑↓/Enter/Esc
bool ActivateByAlt(int keyCode)      // ASCII 字母（大小写均可）→ 助记菜单；
                                     // 未命中 false 且不关已开的
bool SelectItem(int mi, int ii)      // 点击路由（headless 可测）；分隔线忽略；
                                     // 选完关闭（Office 口径）
void OpenMenu(int i) / void CloseAll()
void OpenContext(List<MenuItem> items)
MenuItem FindItem(string id)

// ShellCommandCenter（每个命令一个 CmdResult；语义见能力映射表）
CmdResult Run(string id, string pasteTsv)
// 已接命令全部落 EditorDoc/GridModel/Core 命令层真调用：
//   file.save → SaveTo(路径或 untitled.xlsx)；file.saveas → "<原名>-副本.xlsx"；
//   file.new → 命令中心内替换 doc/model + rebindNew=true（壳层换挂控件）；
//   edit.cut/copy → TSV 走 clipboardOut（宿主写系统剪贴板）；edit.paste ← 宿主
//   传 TSV；insert.row/col → InsertRowsCommand/InsertColumnsCommand 一个撤销
//   单元 + SyncAfterHistory（公式引用不随移 = Core 已知边界）；format.bold/
//   italic → ApplyFontFlags（单字段开关，其余按格保留）；format.quickfill →
//   快捷黄施加/清除（活动格状态取反）；view.freezerow/col → Sheet 结构位 +
//   视图同步（不进撤销域，W5b 口径）；data.sort → overlay 9（SortPanel）；
//   data.filter → 自动探测数据区开筛选并 overlay 10（FilterPanel）；
//   data.clearfilter → 彻底关闭筛选视图
```

### 壳层 Gui 层皮（ShellWidgets.zan / Dialogs.zan）

| 类型 | 形态 | 职责 |
|---|---|---|
| `ShellMenuBar : Control` | 借根宿主件 | 顶部菜单条 + 下拉浮层 + 右键上下文菜单渲染；`Render(app,x,y,w,h)`（宿主每帧最后画 → 浮层最上层）、`HitAny`（1 条/2 下拉/3 右键）、`HandleMenuKey`、`ActivateAlt`、`OpenContextMenu`；绘制与命中同源同字段（ComputeStrip/ComputePopup/SyncCtxGeometry） |
| `ShellToolBar : Control` | 借根宿主件 | 单行工具条：按钮组/分隔线/禁用态/按下态（Down 记录、Up 确认，拖出取消——Office 口径）+ 悬停高亮；`Render/ItemAt` |
| `ShellStatusBar : Control` | 借根宿主件 | W6b 状态栏自 EditorShell 迁入（接口不变）：左地址/就绪-输入中/反馈（statusText），右选区统计（复用 SelectionStats，缓存键=撤销栈深度/表/选区）；点击回落网格焦点（weak host） |
| `ShellDialog : Control` | 浮层基类 | 统一对话框框架：标题栏（标题 + 右上关闭块）+ 内容区（`PaintContent` 虚）+ 页脚 `[extra][confirm][cancel]` 右对齐（标签空则不画）+ Esc/Enter 路由（`OnConfirm/OnExtra/OnCancel` 虚，默认取消=关闭）；`Close()` 统一走 `shell.OnOverlayClosed()` |
| `ShellCmdSink` | relay | 控件 → 宿主 weak 转发（`Run(id)` → `EditorShell.RunCommand`；子→父 weak 断环） |
| `EditorShell : Control` | 借根外壳（W7 重排） | 菜单条/工具条/公式栏/网格/标签带/状态栏六段布局；命令分发入口 `RunCommand(id)`（headless 分发 + 胶水位转交：剪贴板/浮层/换档/退出）；`RebindDocument`（新建换档）；`MenuWantsKeys/HandleMenuKeys`（菜单键盘路由，网格焦点时转入）；查找/格式浮层宿主（W5b 行为不变） |
| `FindPanel : ShellDialog`（W5b→W7） | 对话框 | 查找替换（Ctrl+F/H 同面板）：迁移为 ShellDialog 消费者（标题/页脚/关闭块由框架绘制），行为逐项不变：Enter=下一个、Esc=关闭、双复选框、BuildQuery 口径 |
| `FormatPanel : ShellDialog`（W5b→W7） | 对话框 | 单元格格式（Ctrl+1）：迁移为 ShellDialog 消费者，12 常用码 + 自定义码 + FormatCode 真引擎实时预览 + 对齐/加粗/斜体/8 色填充板；应用走 ApplyStyle 一次撤销 |
| `ZoomPanel : ShellDialog`（W12c） | 对话框 | 视图缩放（overlay=6）：预设 200/100/75/50% 单选 + 自定义百分比输入（50..400 钳制）；`ZoomInput` 点击或输入自动切自定义档 |
| `SizePanel : ShellDialog`（W12c） | 对话框 | 行高（磅）/列宽（字符）输入浮层（overlay=7/8）：`FormatCode.General` 预填活动行/列当前值 + 作用范围提示；应用走 `SetRowHeightSelection`/`SetColWidthSelection` 一次撤销 |
| `SortPanel : ShellDialog`（W12d） | 对话框 | 排序对话框（overlay=9）：排序列 `<` / `>` 步进 + 升序/降序切换 + 「数据包含标题行」复选框；确定走 `EditorShell.ApplySort` 一次撤销 |
| `FilterPanel : ShellDialog`（W12e） | 对话框 | 自动筛选对话框（overlay=10）：关键字 `FilterSearchInput` + 全选/清空 + 可滚动唯一值勾选列表 + `清除本列` 扩展按钮 |
| `GridControl : Control` | 保留控件 | W3~W6b 全部键位指针 + W7 增补：右键 → 活动格移位（点在选区外先选中，Office 口径）+ `menuBar.OpenContextMenu`；Ctrl+B/I → 命令中心；菜单打开时键盘先路由外壳（`MenuWantsKeys/HandleMenuKeys`）；`shell` 改 weak 背向引用 |
| `FormulaInput` / `RenameInput : Input` | 输入框 | 公式栏/表重命名；`shell` 改 weak；Submit 经 `ShellEventRelay`（weak）接线 |
| `FindInput` / `FormatCodeInput : Input` | 输入框 | 浮层输入框（Enter 面板动作、Esc 关浮层）；`panel` 改 weak；FormatCodeInput.Change 经 `FormatPanelRelay`（weak）接线 |

```
// EditorShell（W7 关键签名；其余同 W5b/W6b）
EditorShell(EditorDoc d)
void   Frame(App app)               // 布局：菜单条/工具条/公式栏/网格/标签带/
                                    // 状态栏；浮层随后；菜单条最后画（浮层最上层）
string statusText { get; set; }     // 转发 ShellStatusBar（接口不变）
void   RunCommand(string id)        // 菜单/工具栏/右键/快捷键统一入口：
                                    // commands.Run → clipboardOut 置剪贴板 →
                                    // status 落状态栏 → overlay 开浮层 →
                                    // changed 同步公式栏/滚动 → rebindNew 换档 →
                                    // exit RequestClose
void   RebindDocument(EditorDoc d)  // 新建/换档：doc/model/grid.model/statusBar
                                    // 全部重挂 + SyncFormulaBar
bool   MenuWantsKeys(int kc, bool alt)
bool   HandleMenuKeys(App app, int kc, bool alt)
void   FocusGrid()                  // 状态栏点击回落焦点
void   SaveDocument() / Undo() / Redo()   // 保留签名，内部转 RunCommand

// 典型装配（app 侧，不变）
EditorDoc doc = EditorDoc.OpenFile(path);
EditorShell shell = new EditorShell(doc);
App app = App.CreateDark(title, w, h);
app.SetRootControl(shell);
app.RunLoop(() => { shell.Frame(app); app.RenderChrome(title); });
```

**ARC 纪律（W7 全壳层贯彻）**：父→子强、子→父 weak——`GridControl.shell` /
`FormulaInput.shell` / `RenameInput.shell` / `ShellDialog.shell` /
`ShellStatusBar.host` / `ShellCmdSink.owner` / `ShellEventRelay.owner` /
`FormatPanelRelay.owner` / `FindInput.panel` / `FormatCodeInput.panel` 全部
weak 背向引用；子控件事件经 weak relay 对象接线（不捕宿主 this）。

**主题约定**：文档面恒浅色（W3 口径，GridControl 自持色板）；壳层
（菜单条/工具条/状态栏/对话框/浮层）走 app 主题（bgSecondary 族 + textDisabled
灰显禁用项）。

## namespace Office.UI — Gui 层（W7 前）

### 关键签名

```
// GridControl
GridControl(GridModel model, EditorShell shell)
void Render(App app, int x, int y, int w, int h)   // 立即宿主入口：设界+渲染
// 可调字段：headerW=48, headerH=22, cellFont=13, headFont=12, 色板 col* 系列；
//   W6b：scrollBarPx=16, scrollThumbMin=24, colScroll* 色板, colFillPreview
// 几何：BodyW/BodyH（控件内网格体）+ ViewW/ViewH（扣除常驻滚动条的可视区——
//   EnsureVisibleIn/命中/单元格绘制都以 View* 为准；行列头铺满 Body 幅面，
//   滚动条压在网格体右/下缘之上）
// 键位：方向/Ctrl+方向/Shift 方向、Enter/Tab（提交并移动）、F2、Esc（取消填充
//   拖拽 → 关浮层 → 取消编辑）、Delete（格清空/编辑内删码点）、Home/End/
//   PageUp/Down、Ctrl+Home/End、Ctrl+Z/Y（撤销重做+SyncAfterHistory）、
//   Ctrl+S（转外壳）、Ctrl+C/X/V（剪贴板 TSV）、Ctrl+F/H（查找浮层）、
//   Ctrl+1（格式对话框）——全部键后 EnsureVisibleIn 同步滚动（W6b）
// 指针：单击选中、拖拽选区、Shift+点扩展、双击进编辑、双击列头自适应宽、
//   行/列头拖拽整行/列选、滚轮滚动；
//   W6b：滚动条（thumb 抓取拖拽平滑滚动、轨道点击翻页、角块吞点击）+
//   填充柄（活动格右下角 5×5 视觉位按下 → 拖拽出单轴目标预览（高亮底色+
//   边框，拖出边缘自动滚屏）→ 释放提交 FillTo；Esc 取消；一个撤销单元）
// W7 增补：右键 = 单元格上下文菜单（点在选区外先把活动格移过去，Office 口径）；
//   Ctrl+B/I（加粗/斜体，走命令中心）；菜单/右键打开时键盘先路由外壳。

// EditorShell（W5b/W6b 面保留；W7 增补签名见"壳层框架"节）
void ActivateSheet(int index)  // 切表（SetActiveSheet + model.ResetView）
void AddSheetAction()          // "+" 新增（W7 起与"插入工作表"同走命令中心）
void BeginRename(int sheetId) / CommitRename() / CancelRename()
void SyncFormulaBar()          // 名称框 + 公式栏 ← 活动格
void OnGridChanged()           // GridControl 状态变化回调
// W5b 浮层（W7 起为 ShellDialog 消费者，行为不变）：
void ShowFind(bool focusReplace)     // Ctrl+F/H；查找框空时以活动格展示文本预填
bool CloseOverlays()                 // Esc：关全部浮层；返回是否有关闭
void FindNextAction()                // 查找下一个（跳格 + EnsureVisible）
void ReplaceAllAction()              // 全部替换（headless 引擎保证一个撤销单元）
void ToggleFormatDialog()            // Ctrl+1 开/关；开时 LoadFromActiveCell 预填
void ApplyFormatAction()             // 应用 → doc.ApplyStyle（一次撤销）→ 关闭
void ToggleFreezeRows() / ToggleFreezeCols()   // （W7 起标签带按钮走命令中心）
void OnOverlayClosed()               // 浮层关闭统一收口（焦点回网格）
// 字段（W7）：doc, model, grid, formulaInput, renameInput, findPanel,
//   formatPanel, menuBar, toolBar, statusBar, commands + 布局基数
//   menuBase/toolBase/barBase/tabBase/nameBase/statusBase（Frame 时 Scale）；
//   statusText 为属性转发 ShellStatusBar（接口不变）；
//   statsText/statsKey 缓存随 ShellStatusBar 迁入。
```

## namespace Office.UI — 文字窗体骨架（DocShell，W7b）

消费 W7a 壳层（ShellMenuBar/ShellToolBar + DocMenus/DocCmd 菜单模型）+ Zan.Docx
（DocxReader/DocText/DocStyles）+ Zan.TextLayout（TextLayoutEngine/LayoutFacts，
固定 pgSz 像素口径）的**只读静态渲染骨架**。布局先完成、深度功能全部占位
（能力映射表见下）；Gui 依赖收敛在 DocShell.zan 单文件。

| 类型 | 形态 | 职责 |
|---|---|---|
| `DocDocState` | class（headless，探针可直构） | 文档状态：doc（失败回落空文档）+ loadOk/loadError/filePath + firstPara/paraCount/charCount/pageCount 布局事实摘要 |
| `DocCommander` | class（headless） | 文字窗体命令中心：`Run(state, id)` 中央分发（对齐 ShellCommandCenter 口径）；`menus` 字段供占位反馈取标签 |
| `DocPipeline` | static class（headless） | 渲染管线纯函数：`FirstParagraph`（首段文本）/ `AlignOfJc`（jc→HAlign，Docx 对接提示 #2 口径）/ `BuildParaInputs`（全段落→TextParagraph，缩进/行距/分页按 EffectivePara 三级合并映射，hanging 优先 firstLine）/ `CountChars`（非空白码点字数）/ `DerivePath`（另存为派生"-副本"路径） |
| `DocCanvasMetrics` | class : IFontMetrics（Gui 层皮） | TextLayout 度量适配器：`AdvanceOf(cp)` = `Canvas.MeasureText` 单码点像素（M0-5 逐码点可加口径）；ascent/descent 走 `Canvas.FontAscent/FontHeight`；全像素口径（排版盒与输出坐标同单位） |
| `DocShellSink` | relay（weak） | 控件 → 宿主 weak 转发（`Run(id)` → `DocShell.RunCommand`） |
| `DocShell : Control` | 借根外壳 | 菜单条/工具条/文档画布/样式窗格位/状态栏五段布局；`Frame(app)` 每帧摆位；`RunCommand(id)` 分发入口；`LoadFile(path)`/`RebindDocument()`/`RecomputeLayout(fontPx)` |

```
// DocShell 关键签名
DocShell(string path)              // 构造即装载（path 空 = 空文档）
void   Frame(App app)              // 布局：菜单条/工具条/文档画布/样式窗格位/
                                   // 状态栏；几何就绪 → RenderTree → 工具条 →
                                   // 菜单条最后画（下拉浮层最上层）
string statusText { get; set; }    // 状态栏反馈文案
bool   pendingExit                 // file.exit 断言位（实窗直接 RequestClose）
void   LoadFile(string path)       // 成功 → 渲染事实；失败 → 空文档 +
                                   // "打开失败：path（error）"反馈（OpenFile 同口径）
void   RebindDocument()            // 新建/换档后重算布局事实
void   RecomputeLayout(int fontPx) // 页面像素口径 = page setup（twip/15，96dpi；
                                   // A4 = 794×1123px）；pxPerTwip = fontPx/240；
                                   // TextLayout 全文档分页 → 第一页行集合
void   RunCommand(string id)       // 菜单/工具栏统一入口 → DocCommander.Run

// 布局口径（v1）：
//   页面 = 文档 DocPageSetup（twip/15 → px，96dpi；超窗等比 fit 缩小且字号随
//   fit 重排，保证文字与页面同口径）；正文基准 16px（12pt @96dpi）；
//   衬底灰/白页/阴影描边 = 固定浅色板（文档面恒浅色，W3 口径）；
//   多页只画第一页 + 页码提示（第 1 / N 页）；表格块不排（见边界）。
```

### DocShell 能力映射表（Word 惯例七菜单；探针 _scratch/w7-docs 逐项验证）

| 菜单 | 项（加速键） | 命令 id | 状态 | 落点 |
|---|---|---|---|---|
| 文件(F) | 新建（Ctrl+N） | file.new | 已接 | `NewDocument`：换空文档（默认 A4）+ rebindNew → 重算布局 |
| 文件(F) | 打开（Ctrl+O） | file.open | **占位** | 无文件选择器（M0-10 同族缺口，W8 接）；灰显反馈 |
| 文件(F) | 保存（Ctrl+S） | file.save | 已接 | `DocxWriter.SaveFile`（路径写死：原路径或 untitled.docx） |
| 文件(F) | 另存为 | file.saveas | 已接 | 派生"<原名>-副本.docx"（选择器 W8） |
| 文件(F) | 退出 | file.exit | 已接 | `pendingExit` + `app.RequestClose()` |
| 开始(H) | 粘贴/剪切/复制（Ctrl+V/X/C） | edit.paste/cut/copy | 已接 | `DocEditModel.PasteText/CutText/CopyText`（选区文本经 `clipboardOut` 交宿主写系统剪贴板；纯文本，富文本缺口同表格） |
| 开始(H) | 查找和替换（Ctrl+F） | edit.findreplace | 已接（W12f） | `DocFindPanel`（overlay=1）+ `DocEditModel.FindNext/ReplaceOne/ReplaceAll`（大小写开关、保留 run 格式、全部替换一次撤销） |
| 开始(H) | 加粗/斜体/下划线（Ctrl+B/I/U） | doc.format.bold/italic/underline | 已接 | `DocEditModel.ToggleBold/Italic/Underline`（有选区 = 直接改 run 格式，再按一次取消；无选区 = 设待输入格式，新输入继承） |
| 开始(H) | 样式 | doc.home.style | **占位** | 样式应用模型未建（TODO） |
| 插入(I) | 图片/表格/页码 | doc.insert.picture/table/pagenum | **占位** | 插入命令层未建（TODO） |
| 布局(L) | 页边距/页面设置... | doc.layout.margin/pagesetup | 已接（W12f） | `DocPageSetupPanel`（overlay=7）+ `DocEditModel.ApplyPageSetup`（A4/A3/Letter、横纵向、边距预设/mm 校验、一次撤销） |
| 布局(L) | 纸张方向 | doc.layout.orient | 已接（W12f） | `DocEditModel.ToggleOrientation`（纵向 ↔ 横向，一次撤销） |
| 布局(L) | 分页符（Ctrl+Enter） | doc.layout.pagebreak | 已接（W12f） | `DocEditModel.InsertPageBreak`（劈段 + `pageBreakBefore=On`，一次撤销） |
| 引用(R) | 目录/脚注 | doc.ref.toc/footnote | **占位** | 引用功能未建（TODO） |
| 审阅(U) | 拼写检查 | doc.review.spelling | **占位** | 拼写引擎未建（TODO） |
| 审阅(U) | 字数统计 | doc.review.wordcount | 已接 | `DocPipeline.CountChars`（非空白码点）→ 状态栏反馈 |
| 视图(V) | 页面视图（适应页宽） | doc.view.pageview | 已接（W12f） | `DocViewModel.ZoomFit`（<=100% 自适应页宽） |
| 视图(V) | 上一页/下一页（PageUp/Down） | doc.view.prevpage/nextpage | 已接（W12f） | `DocViewModel.PrevPage/NextPage` + `DocShell.ScrollToPage`（overlay=11/12） |
| 视图(V) | 放大/缩小/100%/缩放 | view.zoomin/zoomout/zoom100/zoom | 已接（W12f） | `DocViewModel` 缩放档位（50..400% / 适应页宽）+ 重排 + 滚轮/状态栏联动 |
| 工具栏 | 新建/打开/保存 | file.new/open/save | 已接/已接/已接 | 同菜单（W8 起打开走文件选择器浮层） |
| 工具栏 | 撤销/重做 | edit.undo/redo | 已接 | `DocEditModel.Undo/Redo`（快照式撤销域：一个编辑动作一个快照；连续键入合并为一个撤销单位） |
| 工具栏 | 加粗/斜体/下划线 | doc.format.* | 已接 | 同开始菜单 |
| 工具栏 | 左对齐/居中/右对齐 | doc.align.left/center/right | 已接 | `DocEditModel.SetAlign`（选区覆盖的所有段；否则光标所在段 → 写段落直接格式 jc） |

### W12 文字编辑模型与光标映射（DocEdit.zan / DocCaret.zan）

文字窗体的编辑语义分两层：**模型层 headless**（`DocEditModel`，零 Gui 依赖，
探针可直构断言）+ **映射层**（`DocCaretMap`，像素 ↔ 码点，UI 层自建）。

| 类型 | 形态 | 职责 |
|---|---|---|
| `DocCp` | static（headless） | 码点工具：`CpLen`/`CpToByte`/`CpSlice`（UTF-8 字节串 ↔ 码点偏移） |
| `DocEditModel` | class（headless） | 编辑状态机：`doc` + 光标（段序 + 段内**码点**）+ 选区锚 + `pendingFmt` + 脏标 + 撤销/重做栈。动作：插入/退格/前删/分段/并段/删选区/复制/剪切/粘贴/加粗斜体下划线/段落对齐/全选/光标移动。撤销粒度 = 一个编辑动作一个快照；连续键入经 `MergeIfTyping` 合并为一个撤销单位（Word 口径） |
| `DocCaretMap` | class（Gui 依赖仅 `Canvas` 静态度量） | 像素 ↔ 码点映射：行带（`LineAtY`）、光标 x（`CaretX`）、行内 x → 码点（`CpAtX`，就近吸附）、命中测试（`HitTest`）、光标所在行（`LineOfCaret`）。度量口径与排版引擎一致（逐码点 `Canvas.MeasureText`、tab 按制表位、两端对齐空格附加 `spaceExtra`） |

**口径与边界**

- 光标位置 = （段落序号, 段内码点）。段序 = `DocDocument.blocks` 里 `DocParagraph`
  的出现次序（表格块不进编辑，v1）。
- **两套码点空间**：模型码点空间 = 段内 run 文本码点；布局码点空间 =
  `DocText.ParaText`（段内软换行 `<w:br/>` 占一个 `"\n"`）。二者经
  `DocEditModel.LayoutCpOf`/`ModelCpOf` 精确换算——光标映射与复制都走换算，
  故带软换行的段落光标不错位、复制不丢换行。段内边界（模型 cp 落在两个 run
  之间）映射到**下一个 run 文本起点**（= 换行占位之后），与编辑插入点一致。
- 插入落在 run 中间 → **劈开**该 run（左右各一段同格式），新 run 继承光标处
  格式（除非有 `pendingFmt`）。
- 撤销 = 快照式（段落块结构 + run 文本/格式 + 光标），上限 200 步；`Undo`
  后 `dirty=true`（v1 不区分"撤销回初始态"）。
- 选区格式切换为覆盖式：选区整体已带该格式 → 再按一次取消（Office 口径）。
- **TextLayout 无命中测试 API**（引擎只出"行事实"），故命中/光标 x 映射在 UI
  层自建（`DocCaretMap`）；表格块与图片 run 不参与命中（v1）。
- 多页：排版事实覆盖全部页，但**渲染与光标只画第一页**（v1 渲染边界，见下）。
- 纯文本剪贴板（富文本缺口同表格窗体 M0-10）。

## namespace Office.UI — 演示窗体（PresShell，W7b 骨架 / W12b 编辑接线 / W13b 缩放·放映·真缩略图）

消费 W7a 壳层（ShellMenuBar/ShellToolBar + PresMenus/PresCmd 菜单模型）+
Zan.Pptx（PptxReader/PptInherit/Units）。W7b 为只读三栏渲染骨架；W12b 起
接入 `PresEditModel`（headless）——画布选中/拖拽、双击文字键入、光标绘制、
加页与形状增删、形状级剪贴与撤销；W13b 起接入 `PresViewModel`（headless）——
缩放档位/滚动钳制、放映状态机、放映方式设置，并落真缩略图（每页形状清单）。
Gui 依赖收敛在 PresShell.zan 单文件，编辑/视图语义全部在 headless 模型/命令
中心（探针可直构）。

| 类型 | 形态 | 职责 |
|---|---|---|
| `PresDocState` | class（headless，探针可直构） | 演示状态：pres（失败回落空 16:9 一页）+ loadOk/loadError/filePath；活动页/选中/文本编辑态归 `PresEditModel` |
| `PresEditModel` | class（headless，PresEdit.zan） | 编辑模型：活动页/选中形状/文本光标（段序+码点）+ 加删页/插文本框与形状/移动/删除/形状剪贴/撤销重做（快照式，连续键入合并一个撤销单位）；`dirty` 标记未保存 |
| `PresViewModel` | class（headless，PresView.zan） | 视图模型：缩放档位（适应窗口 / 10..400% 档位表）+ 滚动偏移与钳制 + 放映状态机（放映中/结束画面/起始页/末页）+ 放映方式（范围/循环/单击换片/定时换片间隔）；`PresCommander.view` 与 `PresShell.view` 共用同一实例 |
| `OfficeChartData` | class（headless） | `Create` 将共享分类、系列和稀疏值转为图表数据。按顺序调用 `Draw(doc, number)` 插入正文内嵌绘图，序号从 1 开始。`PresChartExport.WordPackage(drawings)` 为新讲义生成配套的 `DocxPackage`，须传给 `DocxWriter.package`。 |
| `DocChartPreview` | static class | `Bind(doc, pkg)` 为正文中的内嵌图表生成内存 PNG，供排版、打印和 PDF 共用。只读内部关系的缓存。`DocShell.BindEditModel` 自动调用。`OfficeChartData.IsPreview(run)` 区分图表预览与可编辑图片。 |
| `DocChartEdit` | class | `Allocate` 分配新图表的部件及关系。`Open` 校验旧图表和内嵌工作簿可无损重建。`DocEditModel.ApplyChart` 记录图表与预览的撤销快照。`DocDocState.PrepareWriter` 在另存、加密及恢复文件写入前合并部件，失败时须停止写入。 |
| `DocChartPanel` | class | `DocShell.ShowChartDialog` 打开本地正文内嵌图表。窗口可容纳时显示最多 10 行、含分类共 6 列的网格。批量模式允许 199 个分类与 11 个系列，保留缺失值与零的区别。 |
| `DocEditModel.EffectiveInputFormat()` | 方法 | 返回当前插入点的有效字符格式，合并继承属性与待输入格式。功能区同步显示字体和半磅精度字号，移动光标清除待输入格式。有选区时读取起点处的字符格式，正向与反向选择一致。 |
| `DocEditModel` 选区操作 | 方法 | `HasTextSelection()` 区分正文和活动单元格。`MoveByWord(right, extend)` 按词移动或扩选，`MoveToTextPosition(para, cp, extend)` 使用码点位置。`SelectWordAtCaret()` 按连续汉字、字母与数字、空白、标点分组，保留数字之间的小数点与千位逗号。`SelectCurrentParagraph()` 仅选当前段。 |
| `ShellRibbon.SetContextTabs` | 方法 | `ShellRibbonBuilders.BuildWordTable()` 返回表格布局和设计两个选项卡。进入表格时追加一次，保留折叠状态。传入 `null` 移除，返回最近一次选择的普通选项卡。工具按钮在派发命令前将焦点交还给 `editorFocus`，新打开的输入面板可以接管焦点。 |
| `DocEditModel` 表格操作 | 方法 | `CanMergeTableCellRight()`、`CanMergeTableCellDown()` 和 `CanUnmergeTableCell()` 共用执行前校验。`SetTableCellVAlign` 接受 `top`、`center`、`bottom`。`SetTableCellShading` 接受 `Argb` 或 `Argb.None()`。两者针对合并起点，值未变时不入撤销栈。`ToggleTableHeader()` 设置首行重复或取消连续表头。有效网格插列时按原列宽比例为新增列腾出空间。 |
| `DocSizePanel` | class | 表格内 `Ctrl+Shift+T`、样式侧栏或右键菜单打开。按厘米设置当前列宽、当前行高度，留空行高恢复自动。首次渲染后聚焦可用字段，Tab 切换，Enter 应用，Esc 放弃。校验失败选中出错字段，保留另一项。确认时检查文档、单元格、编辑序号和协同、修订状态。 |
| `DocEditModel` 精确尺寸 | 方法 | `SetTableDimensions(width, height)` 使用 twip，宽为 0 保留原宽，高为 0 恢复自动。与右邻列联动，末列与左邻联动。合并格、单列或无有效网格时只允许调行高。两项先校验再合并为一次撤销。`DistributeTableColumns()` 按累计边界取整均分整表，保持总宽不变，误差不超过 1 twip，已等宽时保留重做栈。 |
| `DocTableResize` | class | 在正文表格的内部列界和行底显示调整光标与参考线。命中沿用当前页的缩放、重复表头、合并跨度和页边距。预览以厘米显示，松手时校验编辑序号并一次提交，Esc、滚轮、失去捕获或切换文档会取消。协同和修订期间关闭手势。 |
| `DocEditModel` 表格尺寸 | 方法 | `ResizeTableColumn(block, leftCol, width)` 使用从零开始的逻辑列号与 twip 宽度，成对调整并同步合并格和续格的 `tcW`。缺少有效网格或行跨度不齐时拒绝调整列宽。`ResizeTableRow(block, rowIndex, height)` 使用从零开始的行号和 twip 高度，保留 `exact`，其余使用 `atLeast`。两者成功时各生成一个撤销点。 |
| `DocSelectionBar` | class | 鼠标拖选、双击选词或三击选段后显示，可连续切换粗体、斜体、下划线、删除线，应用黄色高亮、清除格式和复制。按 Esc 收起并保留选区，再按 Esc 取消选区。正文拖到上下边缘可连续滚动，单元格内的拖选限定在当前单元格。 |
| `PresChartExport` | class（headless） | `Save(pres, source, password, out message)` 返回 PPTX 字节，失败返回 null。保存、另存和自动恢复共用此入口。新建或重写的图表用 `XlsxWriter` 生成内嵌工作簿，缓存与单元格引用同步，最后对整包加密。未改动的导入图表按原包透传。 |
| `PresCommander` | class（headless） | 演示窗体命令中心：`Run(state, id)` 中央分发；`menus` 字段供占位反馈取标签；`edit` 字段指向当前编辑模型；`view` 字段指向视图模型（缩放/放映语义落 `PresViewModel`） |
| `PresShapeView` | class（headless） | 形状渲染事实：shapeIdx（slide.shapes 下标，命中/选中回指）+ kind（0 矩形/1 椭圆/2 线/3 其它→矩形近似）+ x/y/w/h（画布相对 px）+ texts（txBody 每段一行）+ fontPx（sz 缺省 18pt）+ anchor |
| `PresLayout` | static class（headless） | 几何纯函数：`FitCanvas`（幻灯片 EMU → 区域内等比居中矩形，零/负页面回落 16:9）/ `ShapeViews`（`PptInherit.EffectiveXfrm/EffectiveTextBody` 唯一入口 → EMU 等比映射 px；不可定位形状跳过；`Units.RoundHalfUp` 取整；字号下限可调——缩略图用小下限）/ `KindOf`（prstGeom → 分型） |
| `PresShowSetupPanel` | class（Gui，ShellDialog 子类） | 设置放映方式浮层：放映范围（全部/从当前幻灯片）+ 换片方式（手动/定时，间隔 1..600s 可调）+ 循环放映 + 单击换片；工作副本，确认时写回 `PresViewModel` |
| `PresShellSink` | relay（weak） | 控件 → 宿主 weak 转发 |
| `PresShell : Control` | 借根外壳 | 菜单条/工具条/左缩略图栏/中央幻灯片画布/右属性栏/状态栏；`Frame(app)`；`RunCommand(id)`；`LoadFile(path)`/`ActiveSlide()`/`SelectSlide(index)`；W12b 画布指针与键盘路由；W13b 缩放/滚轮/放映态/真缩略图（见下） |

```
// PresShell 关键签名（W12b 增补）
PresShell(string path)             // 构造即装载（path 空 = 空 16:9 一页）
void   Frame(App app)              // 三栏几何/视图清单 → RenderTree → 工具条 → 菜单条
void   BindEditModel()             // 新建/打开/打开失败回落时重挂 PresEditModel
                                   // （commands.edit 同步；拖拽态清零）
void   SetViewport(int x, int y, int w, int h)  // 画布页几何落定 + 重建视图
void   RefreshViews()              // 按当前几何重建活动页形状清单（编辑后即时命中）
PresShapeView ViewOfShape(int idx) // 形状下标 → 当前帧视图（不可定位 = null）
int    ShapeAt(int x, int y)       // 画布命中（绘制逆序；框选口径），-1 = 空白
bool   PlaceTextCaretAt(int x,int y) // 文本态点选定位光标（y→段、x→码点）
void   LoadFile(string path)       // 成功/失败都换绑编辑模型；失败 → 空白片 + 反馈
Slide  ActiveSlide()               // 活动页（edit.slideIndex；越界回落第一页）
void   SelectSlide(int index)      // 缩略图点击切页（退出选中/文本态）
void   RunCommand(string id)       // 菜单/工具栏/键位统一入口 → PresCommander.Run
string statusText { get; set; }    // 状态栏反馈
bool   pendingExit                 // file.exit 断言位
string imeError                    // Ime.SetCaret 失败诊断（不影响编辑）

// W12b 编辑口径：
//   选中 = 单击画布形状（最上层命中）；拖拽超过 3px 才起拖，首次位移推撤销点，
//   位移按总 px 折 EMU（残差随总位移重算，不漂移）；Delete 删对象（有撤销）。
//   双击形状进文本编辑态（无本地文本体则建空体）；键入经 WM_CHAR/OnTextInput
//   落模型；方向/Home/End 移动光标（跨段）；Esc 先退文本态再取消选中。
//   光标绘制用 Canvas.MeasureText 前缀宽度；驱动缺失（返回 -1）时按
//   ASCII 0.55 字宽/其余 1.0 字宽估算，光标不失效。
//   选中框 = 蓝框 + 8 控制点；右属性栏显示选中类型/位置/尺寸/文本光标（非占位）。
//   缩略图 = 真缩略图（W13b：每页形状清单缩放绘制；文字按行画灰条示意——
//             缩略图尺度文字不可读；缓存随文档变更失效重算）。
//   文档面恒浅色（W3 口径）；右侧属性栏/状态栏走 app 主题。

// W13b 缩放 / 放映 / 浮层：
PresViewModel view                    // 视图模型（与 commands.view 同一实例）
void   SetCanvas(int x,int y,int w,int h)  // 画布区几何注入（缩放几何的基准）
void   UpdateZoomGeometry()           // 按当前缩放口径重算画布内幻灯片矩形
List<List<PresShapeView>> ThumbCache() // 每页缩略图形状清单（缓存，文档变更失效）
void   InvalidateThumbs()             // 缩略图缓存失效（编辑动作后调用）
bool   AdvanceShow()                  // 放映换页（下一张；末页无循环 → 结束画面）
void   ShowShowSetup()                // 打开设置放映方式浮层
void   ApplyShowSetup(bool rangeAll, bool timed, int intervalSec,
                       bool loop, bool clickAdvance)  // 浮层确认写回视图模型
Slide  ViewSlide()                    // 当前渲染页（放映态=放映页，否则活动页）
```

### W13b 缩放 / 放映 / 真缩略图口径

- **缩放**：`zoomFit=true` = 适应窗口（等比铺满画布区，默认口径）；否则按
  `zoomPct`（档位 10/25/50/75/100/125/150/200/300/400，Ctrl+滚轮、菜单
  放大/缩小、Ctrl+= / Ctrl+- / Ctrl+0 走档）。**100% = 96dpi 下 1px = 9525 EMU**
  （16:9 演示 12192000 EMU = 1280px 宽）。幻灯片大于视口时普通滚轮滚动
  （Shift+滚轮横向），偏移相对居中位置，钳制在 ±(幻灯片−视口)/2；形状与字号
  随幻灯片像素宽同比例变（`PresLayout.ShapeViews` 以 cw 派生字号）。
- **放映**：菜单「放映 → 从头开始/从当前开始」或 F5 / Shift+F5 起放映（放映范围
  设为"从当前幻灯片"时 F5 也从当前页起）；放映态整窗黑底 + 等比白页，隐藏菜单/
  工具条/缩略图/属性栏/状态栏。键位：Esc 退出、←/↑/PageUp 上一页、→/↓/PageDown/
  空格下一页、Home/End 首末页；单击换片（可关）；末页无循环 → 结束画面（单击或
  Esc 退出）。「视图 → 普通视图」退出放映。
- **定时换片**：设置放映方式里选"定时"并给间隔（1..600 秒）。Zan.Gui 无 Timer
  类——用动画帧当定时器（`App.RequestAnimationFrame` 到期触发一帧，帧内比对
  `Window.GetTickMs()` 单调钟），到点自动换页。
- **设置放映方式**：`PresShowSetupPanel`（ShellDialog 子类）——放映范围（全部/
  从当前幻灯片）、换片方式（手动/定时+间隔 −/+）、循环放映、单击换片；面板改
  工作副本，确认才写回 `PresViewModel`（取消不生效）。
- **真缩略图**：左栏每页一份形状清单（`ThumbCache`），按缩略图尺寸等比缩放
  绘制（形状描边 + 文字行灰条）；缓存按"文档变更 / 缩略图尺寸变化"失效重算。

### PresShell 能力映射表（PPT 惯例七菜单；W12b 后）

| 菜单 | 项（加速键） | 命令 id | 状态 | 落点 |
|---|---|---|---|---|
| 文件(F) | 新建（Ctrl+N） | file.new | 已接 | `NewDocument`：换空 16:9 演示 + rebindNew → `BindEditModel` |
| 文件(F) | 打开（Ctrl+O） | file.open | 已接（W8） | FilePicker 浮层（pptx 过滤）→ `LoadFile` 换绑编辑模型 |
| 文件(F) | 保存（Ctrl+S） | file.save | 已接 | 已有路径时通过 `PresChartExport.Save` 和 `OfficeFileSave.Write` 写入。未命名时打开另存为，成功后清除修改标记 |
| 文件(F) | 另存为 | file.saveas | 已接（W8） | FilePicker 保存模式；确认后 `SaveToPath` + 清 dirty |
| 文件(F) | 退出 | file.exit | 已接 | `pendingExit` + `app.RequestClose()` |
| 开始(H) | 撤销/重做（Ctrl+Z/Y） | edit.undo/redo | 已接（W12b） | `PresEditModel.Undo/Redo`（快照）；无操作给状态栏反馈 |
| 开始(H) | 粘贴/剪切/复制（Ctrl+V/X/C） | edit.paste/cut/copy | 已接（W12b） | 形状级剪贴（模型内快照；系统剪贴板富文本仍留 M0-10） |
| 开始(H) | 新建幻灯片/文本框/形状 | pres.start.newslide/textbox/shape | 已接（W12b） | `AddSlide`（当前页后插页并切过去）/ `AddTextBox`（默认框位，插入即文本态）/ `AddShape`（默认矩形） |
| 插入(I) | 图片/表格/图表 | pres.insert.picture/table/chart | 已接 | 选择图片或通过对话框插入表格、原生图表 |
| 插入(I) | 编辑图表数据 | pres.chart.edit | 已接 | 选中图表后编辑分类和系列，`PresEditModel` 记录改动。撤销、重做时恢复图表修改标记和 3D 旋转参数。 |
| 设计(D) | 主题/页面设置 | pres.design.theme/pagesetup | **占位** | 主题/页面设置模型未建（TODO） |
| 切换(T) | 切换效果/声音 | pres.trans.effect/sound | **占位** | 切换动画未建（TODO） |
| 放映(S) | 从头开始（F5）/从当前开始（Shift+F5）/设置放映方式 | pres.show.begin/current/setup | 已接（W13b） | `PresCommander.StartShow` → `PresViewModel.StartShow`（范围=从当前时 F5 也从当前页起）；设置放映方式 = `PresShowSetupPanel` 浮层（overlay=6） |
| 视图(V) | 普通视图 | pres.view.normal | 已接（W13b） | 退出放映（`PresViewModel.EndShow`）；排序视图/母版视图仍待建 |
| 视图(V) | 放大/缩小/适应窗口 | pres.view.zoomin/zoomout/zoomfit | 已接（W13b） | `PresViewModel` 缩放档位（10..400% / 适应窗口）+ 画布几何重算 |
| 工具栏 | 新建/打开/保存 | file.new/open/save | 已接 | 同菜单 |
| 工具栏 | 撤销/重做 | edit.undo/redo | 已接（W12b） | 同开始菜单 |
| 工具栏 | 新建幻灯片/文本框/形状 | pres.start.* | 已接（W12b） | 同开始菜单（文本框插入后焦点交画布） |
| 工具栏 | 放映 | pres.show.begin | 已接（W13b） | 同放映菜单（从头开始） |

### W7b 壳层消费增补（ShellMenu.zan / ShellWidgets.zan 最小增量）

- `ShellCmd` 同文件新增 **`DocCmd`**（doc.* 前缀 18 个 id）与 **`PresCmd`**
  （pres.* 前缀 14 个 id）命令常量；`ShellMenus` 同文件新增
  **`DocMenus.BuildDefaults/BuildToolbar`**（Word 惯例七菜单树 + 工具栏）与
  **`PresMenus.BuildDefaults/BuildToolbar`**（PPT 惯例七菜单树 + 工具栏）——
  菜单模型仍在 headless 层（w7docs 探针直接断言树结构/导航/分发闭合）。
- `ShellCmdSink` 增补 **`ShellCmdAction` 委托构造**：非 EditorShell 壳宿主
  （DocShell/PresShell）自建 weak relay（DocShellSink/PresShellSink），
  壳→sink→委托→relay→(weak)壳 无强环（ARC 纪律同既有 sink）；EditorShell
  既有路径不变（w7/w7_dialog 探针回归通过）。

## 使用范式

- **UI 交互编辑**：一律 GridModel → EditorDoc（→ CommandHistory）。控件层不直接
  调 Sheet 写原语；加载器/批量导入不受此限（Core 对接口径）。
- **键位语义**：模型方法与具体键码解耦（`MoveActive(dRow,dCol,extend,jump)`），
  控件负责把 `keyCode/modifiers` 翻译成语义调用——headless 探针直接驱动模型。
- **编辑缓冲**：`editCaret` 是 UTF-8 字节下标，码点步进在模型内实现（续字节
  0x80..0xBF 判界），IME 提交字符按码点整串插入，中文编辑零乱码。
- **多 sheet**：`doc.SetActiveSheet(idx)` + `model.ResetView(id)` 成对调用
  （EditorShell.ActivateSheet 已封装）；删除/重排表 v1 未接 UI，Core 命令位保留。

## 已知边界（W3 v1 明确不做 / W5b 增补 / W6b 增补 / v2 建议）

- **滚动条（W6b）**：双轴常驻（内容不足一屏时 thumb 铺满轨道且点击被吞，不隐藏
  ——Office 是灰显常驻，同形）；内容范围以 `GetUsedRange()` 上界口径计（Core
  maxRow/maxCol 只增不减，删格后滚动条可能略偏大——无碍正确性）；轨道点击翻页
  单页无按住连翻；滚轮只有纵向（横向走滚动条）；thumb 拖拽为绝对映射（按下点
  即 thumb 相对位）。
- **状态栏统计（W6b）**：错误格只进"计数"不阻断数值统计（Office 遇错误整体不给
  统计，v2 对齐）；隐藏行列不剔除；均值/求和显示走 15 位有效数字收敛 + 最短往返
  （StatusNumber），与网格 General 展示（NumText 精确展开）口径不同——显示层
  差异，不影响落盘；统计缓存键 = 撤销栈深度+表+选区，绕过命令层的 Sheet 直写
  不触发刷新（UI 编辑全走命令层，加载后 history.Clear() 亦安全）。
- **填充柄 v1（W6b，W6a 接线后）**：公式 = FormulaShift 引用平移 + 重算（相对/
  绝对/混合/区域/跨表/出界 #REF! 全语义；Shift null 出按"原样复制"回落+lastError）；
  平移后公式引用公式格时，引擎拉取式求值会额外写回依赖公式格（撤销深度按依赖
  闭包计——既有引擎口径）；不复制样式（Office 会连格式填充，v2）；混合系列
  （数值+文本混排）整线走循环复制不走线性趋势（Office Fill Series 的趋势项
  v2）；单方向（对角扩展拒绝）；区域上限 65536 格；日期识别为启发式
  （IsDateNumberFormat：'y' 或 'd'+'m'，时间码不触发日步进）；拖拽中自动滚屏
  步进固定 40px/事件（无加速/无边缘悬停连续滚）。
- 滚动条（W3 v1 明确不做 → W6b 已交付）、状态栏统计（W6b 已交付）、填充柄
  （W6b v1 已交付）。列头拖拽改宽仍未做（双击自适应已有）。冻结窗格 W5b 已
  接通（标签带按钮）。
- **剪贴板（W5b 纯文本 TSV）**：单元格内含 \t/\n 不转义（Office 引号包裹，v1
  原样透传，可能破坏列对齐）；粘贴不携带样式（HTML 格式缺口 = M0-10 平台扩展）；
  Ctrl+X = 复制+立即清除，非 Office 引用移动语义；编辑态（单元格输入中）粘贴
  拒绝（Office 会进编辑缓冲，v2）；复制/粘贴上限 65536 格。
- **查找替换（W5b）**：范围 = 当前 sheet（跨 sheet v2）；值口径匹配格式化展示
  文本（Office "Look in: Values" 同口径）；大小写不敏感在 ToUpper 变长字节串
  （个别 Unicode）时回落大小写敏感（正确性优先）；替换以展示文本为底稿，
  数字格被替换后按 ParseInput 重新解析落值。
- **单元格格式（W5b，W7 增补）**：五字段全量落格（numberFormat/align/bold/
  italic/fill），其余字段按格保留；W7 增补四个保留开关 `setNumberFormat/
  setAlign/setBold/setItalic`（缺省 true = 既有全量落格口径不变）供工具栏单
  字段切换（加粗/斜体/填充色快捷）只动一个字段、其余按格保留（Office 工具栏
  口径）；板外填充色（不在 8 色板）以 setFill=false 保留；面积上限 65536 格
  （整列选区拒绝，v2 走列样式记录）；@ 文本节/布尔不走 FormatCode（v1 只接
  数字，见探针边界断言）。
- **冻结（W5b）**：直接写 Sheet.freezeRows/freezeCols（Core 无冻结命令，属
  冻结评审位），不进撤销域；EnsureVisibleIn 未考虑冻结区偏移（活动格在冻结行
  内时可能轻微跳滚）。
- **W7 壳层（布局先完成、功能最后调）**：
  - Alt 助记激活的**平台位缺口**：Win32 后端只投递 WM_KEYDOWN（256），不投
    WM_SYSKEYDOWN（264）——Alt/Alt+字母/F10 到不了应用，菜单 Alt 激活的模型
    （`ActivateByAlt`）与路由钩子（`MenuWantsKeys/HandleMenuKeys`）已就位但
    实机无效，等 Gui 上游补投递（见交付报告 Gui 适配点清单）。
  - 菜单/工具栏/右键命令语义全部在 `ShellCommandCenter`（headless 可测）；
    禁用占位项（打开/缩放/行高/列宽/排序/筛选）灰显可点但不动作，状态栏给
    "未实现"反馈（任务口径）。
  - 另存为 v1 无文件选择器，按 `<原名>-副本.xlsx` 派生路径落盘；打开 = 占位
    （文件选择器缺口与 M0-10 平台扩展同族，W8 接）。
  - 插入行/列已接 Core 结构命令（一个撤销单元），但**公式引用不随移**（Core
    未做引用翻译，缓存经 SyncAfterHistory 直写全量重算保证一致）——见下条
    既有边界。
  - 填充色快捷固定单色（快捷黄 0xFFFFFF00，FormatPanel palette[0] 同源），
    色板下拉 v2。
- **W7b 文字/演示窗体骨架（布局先完成、深度功能占位——调功能阶段的账）**：
  - **文字窗体（DocShell）已可编辑（W12）**：光标/选区/键入/撤销/格式/对齐
    已接（见上节 W12 文字编辑模型与光标映射）。剩余只读项：只排 DocParagraph
    块——表格块、图片 run、编号定义（numbering.xml）不排；run 级混排格式
    （字号/颜色/高亮）v1 不渲染（整段统一墨色 16px，样式语义已在 DocStyles
    备好）；run 级分页符（DocBreakKind.Page）未拆段（ParaText 落 '\n'，页数
    提示为近似值）；jc=distribute 按 Left 近似（TextLayout v1 边界同源）。
  - **多页渲染、翻页与缩放（W12f 已接）**：全文档多页纵向堆叠绘制（视口裁剪 +
    纵向滚动条），`DocCaretMap.HitTestOnPage/LineAtYOnPage/FirstLineOfPage`
    支持跨页精确点选与每页独立选区/光标绘制；支持 `PageUp/PageDown`、状态栏按钮与
    菜单翻页、Ctrl+滚轮 / Ctrl+=/-/0 / 适应页宽缩放（50..400%）、`DocFindPanel`
    查找替换浮层（保留 run 格式）、`DocPageSetupPanel` 页面设置浮层及 `Ctrl+Enter`
    分页符（`pageBreakBefore=On`）。
  - 页面 fit：页像素口径超窗等比缩小且字号随 fit 重排（resize 触发一次
    TextLayout 重排；W12f 起可在「适应页宽」与 50..400% 缩放档位间切换）。
  - **演示窗体（PresShell）形状描边渲染**：roundRect/任意 prstGeom 都按矩形
    描边（v1 无 prst 路径表）；椭圆 = 48 段折线近似（Canvas 无椭圆原语）；
    线 = 左上→右下对角（flipH/flipV/rot 未建模——Pptx 边界同源）；形状
    填充/线条样式（solidFill/ln）不渲染（Pptx 未建模）；rPr 字号取首个
    已设 sz 的 run 且整形状同字号（逐 run 混排 v1 不做）；anchor 只做
    t/ctr/b 粗定位（无 m/锚点计算）；图片形状（PptPicture）v1 只画矩形框
    （不解码媒体字节）。
  - 缩略图无滚动（页数超出可视高度截断）、无拖拽重排；切页点击为唯一
    交互。缩略图内容 = 形状描边 + 文字行灰条（W13b 真缩略图：按缩略图尺寸
    等比缩放；文字在缩略图尺度不可读，改画灰条示意；图片形状仍只画框）。
  - 演示窗体撤销域/形状剪贴/加页/插文本框与形状已接（W12b，PresEditModel；
    连续键入合并一个撤销单位）。遗留：图片/表格/图表插入、主题/页面设置、
    切换效果/声音、查找替换、母版编辑、文本框自动排版（菜单仍灰显 + "未实现"
    反馈）；系统剪贴板仍为纯文本，形状剪贴为模型内快照（M0-10 口径）。
  - 缩放/放映已接（W13b，PresViewModel）：缩放档位 10..400% + 适应窗口，
    100% = 96dpi 下 1px = 9525 EMU；放映态整窗黑底 + 等比白页，F5/Shift+F5
    起放映，Esc/方向/空格/Home/End 换页，单击换片可关，定时换片用动画帧当
    定时器（Zan.Gui 无 Timer 类）。遗留：换页动画/切换效果、放映时演讲者
    备注视图、放映时不隐藏系统任务栏（窗口内整窗覆盖口径）。
- 演示窗体已接键盘路由（W12b：WM_CHAR/OnTextInput 键入、方向/Home/End/
  退格/Delete/回车/Esc、Ctrl+Z/Y/C/X/V/S；新建文本框后焦点交画布）。文字
  窗体键盘路由见 W12。
- 结构命令（插入/删除行列）后公式引用不随移（Core 未做引用翻译，UI 撤销后
  全量重算保证缓存一致；引用翻译属 Core M2 扩展位）。
- 公式栏编辑期间无单元格实时预览；公式栏有未提交内容时切换选区将静默丢弃
  （Office 会提示，v1 简化）。
- EditorDoc 的重算结果经 writeValue 进撤销域（任务口径）：撤销"输入"的第一次
  Ctrl+Z 先撤联动缓存刷新、第二次撤输入本身——最后状态一致，步数与 Office
  不同；若要"一步撤全程"需 Core 提供跨格合并语义（未决，见交付报告）。
  W5b 粘贴/全部替换同口径（合成命令 + 公式缓存写回各自一条）。

## W7 能力映射表（菜单树 → headless 能力；探针 _scratch/w7-shell 逐项验证）

每个菜单项/工具栏按钮/右键项 → 已接 headless 能力（可执行，分发到
EditorDoc/Core 命令层真调用）或禁用占位（灰显可点但不动作，状态栏"未实现"
反馈，TODO 清单）。命令 id 全集见 `ShellCmd`；分发入口 `ShellCommandCenter.Run`。

| 菜单 | 项（加速键） | 命令 id | 状态 | 落点（headless 真调用） |
|---|---|---|---|---|
| 文件(F) | 新建（Ctrl+N） | file.new | 已接 | `NewDocument()`：命令中心内换新 EditorDoc/GridModel，壳层 RebindDocument 重挂控件 |
| 文件(F) | 打开（Ctrl+O） | file.open | **占位** | 无文件选择器（M0-10 同族缺口）；灰显反馈，W8 接 FilePicker 浮层 |
| 文件(F) | 保存（Ctrl+S） | file.save | 已接 | `doc.SaveTo(filePath 或 untitled.xlsx)` |
| 文件(F) | 另存为 | file.saveas | 已接 | `doc.SaveTo("<原名>-副本.xlsx")`（派生路径；选择器 W8） |
| 文件(F) | — | | | 分隔线 |
| 文件(F) | 退出 | file.exit | 已接 | `app.RequestClose()`（壳层胶水；headless 给 exit 位） |
| 编辑(E) | 撤销（Ctrl+Z） | edit.undo | 已接 | `history.Undo + SyncAfterHistory + InvalidateExtent` |
| 编辑(E) | 重做（Ctrl+Y） | edit.redo | 已接 | `history.Redo + SyncAfterHistory` |
| 编辑(E) | — | | | 分隔线 |
| 编辑(E) | 剪切（Ctrl+X） | edit.cut | 已接 | `CopySelectionText → clipboardOut` + `ClearCells`（v1 = 复制+清除，非引用移动；与 Ctrl+X 同口径） |
| 编辑(E) | 复制（Ctrl+C） | edit.copy | 已接 | `CopySelectionText → clipboardOut`（宿主置系统剪贴板） |
| 编辑(E) | 粘贴（Ctrl+V） | edit.paste | 已接 | 宿主取系统剪贴板 → `model.PasteText(tsv)` → `doc.ApplyTsv`（多格一个撤销单元） |
| 编辑(E) | 查找替换（Ctrl+F） | edit.findreplace | 已接 | overlay=1 → `ShowFind(false)`（Ctrl+H → overlay=2 焦点进替换框） |
| 视图(V) | 冻结首行 | view.freezerow | 已接 | `Sheet.freezeRows` 写位 + `model.freezeRows` 同步 + ClampScroll（不进撤销域，W5b 口径） |
| 视图(V) | 冻结首列 | view.freezecol | 已接 | 同上 freezeCols |
| 视图(V) | — | | | 分隔线 |
| 视图(V) | 缩放 | view.zoom | **占位** | 缩放模型 v1 未建（TODO：Ctrl+滚轮缩放 + 视图缩放因子） |
| 插入(I) | 插入行 | insert.row | 已接 | `InsertRowsCommand(sheetId, activeRow, 1)` 一个撤销单元 + SyncAfterHistory；公式引用不随移（Core M2 扩展位） |
| 插入(I) | 插入列 | insert.col | 已接 | `InsertColumnsCommand(sheetId, activeCol, 1)` 同上 |
| 插入(I) | 插入工作表 | insert.sheet | 已接 | `doc.AddSheet("SheetN" 顺延避让) + SetActiveSheet + model.ResetView` |
| 格式(O) | 单元格...（Ctrl+1） | format.cell | 已接 | overlay=3 → `ToggleFormatDialog` → FormatPanel → `ApplyStyle` 一次撤销 |
| 格式(O) | — | | | 分隔线 |
| 格式(O) | 行高 | format.rowheight | **占位** | 行高对话框 v1 未建（TODO：行高输入 + SetRowHeight 命令接线） |
| 格式(O) | 列宽 | format.colwidth | **占位** | 列宽对话框 v1 未建（TODO：列宽输入；双击列界自适应已有） |
| 数据(D) | 排序 | data.sort | **占位** | 排序引擎 v1 未建（TODO：选区排序 + 公式重算语义） |
| 数据(D) | 筛选 | data.filter | **占位** | 筛选 v1 未建（TODO：AutoFilter 模型 + 筛选行掩码） |
| 帮助(H) | 关于 | help.about | 已接 | 状态栏反馈产品信息 |
| 右键 | 剪切/复制/粘贴/清除内容 | edit.cut/copy/paste、cell.clear | 已接 | 同上；`cell.clear` = `model.DeleteSelection()`（一个撤销单元） |
| 右键 | — | | | 分隔线 |
| 右键 | 设置单元格格式（Ctrl+1） | format.cell | 已接 | overlay=3（同上） |
| 工具栏 | 新建/打开/保存 | file.new/open/save | 已接/占位/已接 | 同菜单（打开为占位） |
| 工具栏 | 撤销/重做 | edit.undo/redo | 已接 | 同菜单 |
| 工具栏 | 复制/粘贴 | edit.copy/paste | 已接 | 同菜单 |
| 工具栏 | 加粗（Ctrl+B） | format.bold | 已接 | `ApplyFontFlags`：活动格状态取反应用到选区；`setNumberFormat/setAlign/setItalic/setFill=false` 其余按格保留（Office 工具栏口径）；一次撤销 |
| 工具栏 | 斜体（Ctrl+I） | format.italic | 已接 | 同上斜体 |
| 工具栏 | 填充色 | format.quickfill | 已接 | 活动格已是快捷黄 → 清除选区填充；否则施加（0xFFFFFF00，palette[0] 同源）；一次撤销 |

## 嵌入宿主支撑（`EditorShell` / `DocShell` / `PresShell`）

三端窗体同时支持独立作 `app.rootControl` 或作为 `app/ZanOffice`（`OfficeAppShell`）的多标签页子壳嵌入：
- `int hostTop`（默认 `-1`）：`>= 0` 时覆盖 `Frame(App)` 的 `app.ContentTop()`，为外层标签栏留出顶部空间（`PresShell.view.showMode` 全屏放映仍走 `app.ContentTop()`）。
- `bool embeddedHost`（默认 `false`）：为 `true` 时 `file.exit` 仅置 `pendingExit = true`，不直接调 `app.RequestClose()`，由外层产品外壳先持久化设置/最近文档后再决定退出。
- `ContainsInputControl` 同时覆盖子壳的 `menuBar` / `toolBar` /（表格）`statusBar`，保证产品外壳 `OfficeAppShell.ContainsInputControl` 转发无死角。

