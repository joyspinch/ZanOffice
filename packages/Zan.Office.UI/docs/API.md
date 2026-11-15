# Zan.Office.UI — 公开 API 清单（W5b）

- 版本：W5b（2026-11-15，M1 日常编辑能力接线）
- 状态：草案——随里程碑迭代演进；Core/Xlsx/Format 对接口径以各自 docs/API.md 为准。
- 命名空间：`Office.UI`（唯一）。
- 依赖方向：`Zan.Gui` + `Zan.Office.Core` + `Zan.Xlsx`（NumText）+ `Zan.Office.Format`
  （FormatCode，W5b 展示接线；单向，无反向）。
- **headless 分层**：`GridMetrics` / `EditorDoc` / `GridModel` / `ClipboardOps` /
  `FindReplace`（+ EditorDoc.zan 内的 `StyleApplySpec`）**零 Gui 依赖**，
  可独立编译进 CLI/服务端/AI 自动化；`GridControl` / `EditorShell` /
  `Dialogs`（FindPanel/FormatPanel）是 Gui 层皮。headless conformance
  （`_scratch/w3-ui/conformance.zan`，109 PASS / 零泄漏）只枚举 W3 三件；
  W5b 探针（`_scratch/w5b-ui/w5b.zan`，131 PASS / 零泄漏）枚举 headless 五件。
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

## namespace Office.UI — headless 五件（W3 三件 + W5b 两件 + StyleApplySpec）

| 类型 | 形态 | 职责 |
|---|---|---|
| `GridMetrics` | static class | 像素↔模型单位换算；单元格展示文本（W5b：numberFormat 非空走 FormatCode，空走 General；布尔/错误/文本原样）；输入解析（NumText 严格数字 → TRUE/FALSE → 文本） |
| `EditorDoc` | class（实例级） | Workbook + CommandHistory + FormulaEngine 三件套装配；打开/保存；编辑提交出口；粘贴/样式应用（W5b）；撤销后缓存同步 |
| `GridModel` | class（实例级） | 选区/活动格/滚动/编辑态状态机；键位语义落地（方向/Ctrl+方向/F2/Enter/Tab/Esc/Delete/Home/End/Page）；码点级编辑缓冲；复制/粘贴/跳转（W5b）；冻结结构位（W5b 接通） |
| `ClipboardOps` | static class（W5b） | 选区 → 纯文本 TSV（Office 口径）；TSV → 矩阵解析 |
| `FindReplace` | static class（W5b） | 单表查找/替换引擎（值/公式双口径、大小写开关、回绕、全部替换一个撤销单元） |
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
static string GeneralNumber(double v)          // 整数纯形 / NumText 最短编码
static string NumberFormatOf(Workbook, int styleId) / StyleOf(Workbook, int styleId)
static bool   IsFormulaText(string text)       // '=' 开头（长度 ≥ 2）
static CellValue ParseInput(string text)       // 非公式输入 → Number/Bool/Text/Blank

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

// GridModel（W5b 增补）
string CopySelectionText()                     // 选区 → TSV；null = 超上限
bool   PasteText(string tsv)                   // TSV → 矩阵粘贴到活动格；编辑态拒绝
void   JumpTo(int row, int col)                // 查找落点：收起单格选区、取消编辑
// freezeRows/freezeCols：W5b 接通——构造/ResetView 从 Sheet.freezeRows/freezeCols
// 同步；ClampScroll 以冻结边界为滚动下限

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

## namespace Office.UI — Gui 层

| 类型 | 形态 | 职责 |
|---|---|---|
| `GridControl : Control` | 保留控件 | Canvas 画网格线/行列头/单元格文本/选区/编辑框；指针（选中/拖拽/双击编辑/列界自适应/滚轮）与键盘全部键位；IME 光标定位 |
| `EditorShell : Control` | 借根外壳 | 公式栏（名称框 + fx + FormulaInput）+ 网格 + sheet 标签带（切换/"+"新增/双击重命名/冻行冻列按钮）；查找/格式浮层宿主路由；Ctrl+S 保存；借根路由覆写 |
| `FormulaInput : Input` | 输入框 | 公式栏；Enter 提交走 Submit；Ctrl+S/Z/Y 全局键代管 |
| `RenameInput : Input` | 输入框 | 表重命名；Esc 取消 |
| `FindPanel : Control`（W5b） | 浮层面板 | 查找替换（Ctrl+F/H 同面板）：查找/替换输入框 + 区分大小写/含公式原文复选框 + 查找下一个/全部替换/关闭；Enter=下一个、Esc=关闭 |
| `FormatPanel : Control`（W5b） | 浮层对话框 | 单元格格式（Ctrl+1）：12 常用码 + 自定义码 + FormatCode 真引擎实时预览 + 对齐/加粗/斜体/8 色填充板；应用走 ApplyStyle 一次撤销 |
| `FindInput` / `FormatCodeInput : Input`（W5b） | 输入框 | 浮层输入框：Enter 面板动作、Esc 关浮层（不走 Submit 委托，OnKeyDown 收口） |

### 关键签名

```
// GridControl
GridControl(GridModel model, EditorShell shell)
void Render(App app, int x, int y, int w, int h)   // 立即宿主入口：设界+渲染
// 可调字段：headerW=48, headerH=22, cellFont=13, headFont=12, 色板 col* 系列
// 键位：方向/Ctrl+方向/Shift 方向、Enter/Tab（提交并移动）、F2、Esc、
//       Delete（格清空/编辑内删码点）、Home/End/PageUp/Down、Ctrl+Home/End、
//       Ctrl+Z/Y（撤销重做+SyncAfterHistory）、Ctrl+S（转外壳）、
//       Ctrl+C/X/V（剪贴板 TSV：复制/复制+清除/粘贴，W5b）、
//       Ctrl+F/H（查找浮层）、Ctrl+1（格式对话框）、Esc（先关浮层）
// 指针：单击选中、拖拽选区、Shift+点扩展、双击进编辑、双击列头自适应宽、
//       行/列头拖拽整行/列选、滚轮滚动

// EditorShell
EditorShell(EditorDoc doc)
void Frame(App app)            // 每帧入口（app.RunLoop 的 body 调用）：画壳+摆件+渲染
void ActivateSheet(int index)  // 切表（SetActiveSheet + model.ResetView）
void AddSheetAction()          // "+" 新增（默认名 SheetN 顺延避让）
void BeginRename(int sheetId) / CommitRename() / CancelRename()
void Undo() / Redo()           // 含 SyncAfterHistory + 公式栏同步
void SaveDocument()            // Ctrl+S；无路径落 untitled.xlsx
void SyncFormulaBar()          // 名称框 + 公式栏 ← 活动格
void OnGridChanged()           // GridControl 状态变化回调
// W5b 浮层与冻结：
void ShowFind(bool focusReplace)     // Ctrl+F/H；查找框空时以活动格展示文本预填
bool CloseOverlays()                 // Esc：关全部浮层；返回是否有关闭
void FindNextAction()                // 查找下一个（跳格 + EnsureVisible）
void ReplaceAllAction()              // 全部替换（headless 引擎保证一个撤销单元）
void ToggleFormatDialog()            // Ctrl+1 开/关；开时 LoadFromActiveCell 预填
void ApplyFormatAction()             // 应用 → doc.ApplyStyle（一次撤销）→ 关闭
void ToggleFreezeRows() / ToggleFreezeCols()   // 标签带"冻行/冻列"按钮
void OnOverlayClosed()               // 浮层关闭统一收口（焦点回网格）
// 字段：doc, model, grid, formulaInput, renameInput, findPanel, formatPanel,
//       statusText, barH/tabH/nameW

// 典型装配（app 侧）
EditorDoc doc = EditorDoc.OpenFile(path);       // 或 new EditorDoc() 空簿
EditorShell shell = new EditorShell(doc);
App app = App.CreateDark(title, w, h);
app.SetRootControl(shell);                      // 借根：指针/焦点路由经 shell 覆写
app.RunLoop(() => { shell.Frame(app); app.RenderChrome(title); });
```

## 使用范式

- **UI 交互编辑**：一律 GridModel → EditorDoc（→ CommandHistory）。控件层不直接
  调 Sheet 写原语；加载器/批量导入不受此限（Core 对接口径）。
- **键位语义**：模型方法与具体键码解耦（`MoveActive(dRow,dCol,extend,jump)`），
  控件负责把 `keyCode/modifiers` 翻译成语义调用——headless 探针直接驱动模型。
- **编辑缓冲**：`editCaret` 是 UTF-8 字节下标，码点步进在模型内实现（续字节
  0x80..0xBF 判界），IME 提交字符按码点整串插入，中文编辑零乱码。
- **多 sheet**：`doc.SetActiveSheet(idx)` + `model.ResetView(id)` 成对调用
  （EditorShell.ActivateSheet 已封装）；删除/重排表 v1 未接 UI，Core 命令位保留。

## 已知边界（W3 v1 明确不做 / W5b 增补 / v2 建议）

- 滚动条（仅滚轮+键盘滚动）、状态栏统计（求和/均值/计数）、填充柄、列头拖拽
  改宽（双击自适应已有）。冻结窗格 W5b 已接通（标签带按钮）。
- **剪贴板（W5b 纯文本 TSV）**：单元格内含 \t/\n 不转义（Office 引号包裹，v1
  原样透传，可能破坏列对齐）；粘贴不携带样式（HTML 格式缺口 = M0-10 平台扩展）；
  Ctrl+X = 复制+立即清除，非 Office 引用移动语义；编辑态（单元格输入中）粘贴
  拒绝（Office 会进编辑缓冲，v2）；复制/粘贴上限 65536 格。
- **查找替换（W5b）**：范围 = 当前 sheet（跨 sheet v2）；值口径匹配格式化展示
  文本（Office "Look in: Values" 同口径）；大小写不敏感在 ToUpper 变长字节串
  （个别 Unicode）时回落大小写敏感（正确性优先）；替换以展示文本为底稿，
  数字格被替换后按 ParseInput 重新解析落值。
- **单元格格式（W5b）**：五字段全量落格（numberFormat/align/bold/italic/fill），
  其余字段按格保留；板外填充色（不在 8 色板）以 setFill=false 保留；面积上限
  65536 格（整列选区拒绝，v2 走列样式记录）；@ 文本节/布尔不走 FormatCode（v1
  只接数字，见探针边界断言）。
- **冻结（W5b）**：直接写 Sheet.freezeRows/freezeCols（Core 无冻结命令，属
  冻结评审位），不进撤销域；EnsureVisibleIn 未考虑冻结区偏移（活动格在冻结行
  内时可能轻微跳滚）。
- 结构命令（插入/删除行列）后公式引用不随移（Core 未做引用翻译，UI 撤销后
  全量重算保证缓存一致；引用翻译属 Core M2 扩展位）。
- 公式栏编辑期间无单元格实时预览；公式栏有未提交内容时切换选区将静默丢弃
  （Office 会提示，v1 简化）。
- EditorDoc 的重算结果经 writeValue 进撤销域（任务口径）：撤销"输入"的第一次
  Ctrl+Z 先撤联动缓存刷新、第二次撤输入本身——最后状态一致，步数与 Office
  不同；若要"一步撤全程"需 Core 提供跨格合并语义（未决，见交付报告）。
  W5b 粘贴/全部替换同口径（合成命令 + 公式缓存写回各自一条）。
