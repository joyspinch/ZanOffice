# Zan.Xlsx — 公开 API 冻结清单（W2a 草案）

- 版本：W2a（2026-11-14）
- 状态：**草案**——随 W2a 验收定稿；下游（UI 层）按此对接。
- 命名空间：`Office.Xlsx`（读写 + 编解码小件）、`Office.Formula`（公式引擎）。
- 依赖：`Zan.Office.Core`（`Office` 模型 + `Office.Commands` 写回钩子可选）、
  `Zan.IO`（Zip）、`Zan.Xml`（DOM）。**不依赖 Zan.Gui**（headless 硬约束）。
- 坐标/日期口径：全部沿用 Core 冻结口径（0 基坐标；日期 = 序列值 double，
  是否按日期呈现由样式 numberFormat 决定）。

## 选型备忘（W2a 落点）

1. **失败不抛异常**：读写的结构性失败（坏 zip / 缺部件 / 坏 XML）返回 null +
   `error` 诊断（"阶段: 细节"形态）；非致命降级（越界索引、未知属性值）进
   `warnings` 继续加载。`XmlException`/IO 异常在包内收口，不泄漏给调用方。
2. **样式往返等价，不保 id**：cellXfs 下标 == 模型 styleId（写侧），读侧经
   `StyleTable.Intern` 去重后 id 可能收敛——比对样式一律比**解析值**（见
   conformance 的 StyleSig 口径），不比 id。0 号样式恒为全默认（占位字体
   "名字+字号=簿默认"读回时归一为继承形态，与写侧"0 号字体=簿默认"对称）。
3. **sharedStrings 全局合并**：Core StringPool 是每 Sheet 一份；写侧合并进
   全局表并做 per-sheet textId 重映射（按表序寻址）；读侧 `t="s"` 按当前表
   `Intern`。公式缓存文本值按 Excel 惯例走 `t="str"` 内联，不进 sharedStrings。
4. **公式引擎 = 拉取式 DFS + 模型即缓存**：引擎把结果经写回钩子落进模型单元格，
   重算只发生在脏集内；UI 可把钩子换成 `SetCellValueCommand` 执行，让重算结果
   进撤销域（Core 使用范式的落点，见"写回钩子"）。
5. **依赖图区域前驱按已用包络截断**：建图时对每个表快照 maxRow/maxCol，区域
   前驱展开截断到包络；单区域超过 100k 格记"常脏"全量重算不进图。写入越出
   建图包络 → `MarkDirty` 自动重建图。
6. **错误值像值一样传播**：`1/0` 产生 `Error(Div0)` 值沿表达式流动；IF 丢弃
   未选分支的错误值（参数先求值，错误是值不是异常）；环上单元格显式置
   `#REF!` + info "循环引用"，环路径进 `FormulaEngine.cycles` 报告。
7. **1900 日期系统**：序列值换算用 1900 口径（serial 1 = 1900-01-01，serial 60
   假闰日映射到 1900-02-28 并入 59 段）。1900-03-01 起走 +1 桥接
   （`NumFmt.SerialFromParts` / `SplitSerial` 唯一实现，TEXT/DATE/YEAR/CSV 共用）。

## namespace Office.Xlsx

| 类型 | 形态 | 职责 |
|---|---|---|
| `XlsxReader` | class（实例级） | zip 字节流 → Workbook；`error`/`warnings` 可查询 |
| `XlsxWriter` | class（实例级） | Workbook → zip 字节流；`error`/`warnings` 可查询 |
| `XlsxResult` | class | 统一结果通道（预留：过程型 API 用；Load/Save 走 null+error） |
| `NumText` | static class | 严格数字文本解析/编码（xlsx `<v>`、公式字面量、CSV 共用） |
| `NumFmt` | static class | 内建数字格式表 + 日期格式识别 + 最小格式化 + 1900 序列值换算 |
| `XlsxStyles` | static class | 枚举↔xlsx 属性串、`<color>` 解析（rgb/indexed）、颜色序列化 |
| `XlsxStyleReader` | class | styles.xml 解构（字体/填充/边框/xf spec）→ `CellStyle.Resolve` |
| `XlsxSpecs` | — | `XlsxFontSpec`/`XlsxFillSpec`/`XlsxBorderSpec`/`XlsxXfSpec`（读侧中间形态） |

### 关键签名

```
// XlsxReader
Workbook Load(byte[] data)          // 失败 null；error/warnings 必读
string error                        // "zip: …"、"package: …"、"xml[部件]: …"
List<string> warnings               // 降级清单（每次 Load 清空）
// 静态小件（读侧/公式共用）
static string RichText(XmlNode si)  // <si> 文本（run 拼接、<rPh> 剔除）
static RangeRef ParseRange(string)  // "A1:B2"/"A1"；非法给 min>max 形状
static CellError ParseErrorText(string)  // CellErrorText.Display 逆映射；未知给 Calc

// XlsxWriter
byte[] Save(Workbook doc)           // 失败 null；error/warnings 必读
string error;  List<string> warnings
// 静态小件
static string EscText(string) / EscAttr(string)   // XML 转义（控制字符剔除）
static List<int> CopyKeys(List<int>) / SortInts(List<int>)  // 插入排序

// NumText
static bool TryParse(string, out double)     // [+-]?d[.d][(e|E)[+-]d]，严格
static bool TryParseInt(string, out int)
static bool TryEncode(double, out string)    // NaN/Inf false；整数纯形；1E-06→1E-6
static string Encode(double)                 // 失败给 ""
static string NormalizeExponent(string)

// NumFmt
static string BuiltinCode(int numFmtId)      // 0..49 内建段；未列给 ""
static bool   IsDateFormat(int numFmtId, string code)   // 内建日期段 + 代码扫描
static string Apply(string code, double v, out bool isDate)  // TEXT/CSV 展示
static string ApplyDate(double)              // "yyyy-mm-dd hh:mm:ss" 基准形
static string ApplyDateCode(string code, double v)  // m/d/yyyy、h:mm、AM/PM 子集
static void   SplitSerial(double, out y, out m, out d, out hh, out mm, out ss)
static double SerialFromParts(int y, int m, int d, int hh, int mm, int ss)
static string ApplyNumber/ApplyGroupDigits/PrimarySection/Pad2/Pad4

// XlsxStyles
static string BorderName(BorderStyle) / BorderOf(string)
static string HAlignName(HAlign) / HAlignOf(string)
static string VAlignName(VAlign) / VAlignOf(string)
static string UnderlineName(UnderlineStyle) / UnderlineOf(string)
static Argb ColorOf(XmlNode color, List<string> warnings)  // rgb/indexed；theme→None
static string ColorText(Argb)               // "FFRRGGBB"；None → ""
```

**读取覆盖面**：sharedStrings（含富文本 run 拼接）+ inlineStr、styles.xml
（字体/填充/边框/对齐/numberFormat → CellStyle，走 StyleTable.Intern；indexed
64 色调色板按 ECMA-376 §18.8.27）、合并区（AddMerge 校验失败进 warning）、
列宽/行高/隐藏/bestFit、sheetFormatPr 默认宽高、冻结窗格（state=frozen）、
公式文本（SetFormulaCore）+ 缓存值、多 sheet（保序、文件 sheetId 尽量保留——
首表 sheetId==1 时由占位表顶用）、workbookView activeTab、日期格式识别（内建
14..22/45..47 + 自定义代码扫描 → numberFormat）。

**写回纪律（Core 对接建议的落点）**：加载用 Sheet 写原语批量建模，**加载完成后
由调用方对 CommandHistory 调 `history.Clear()`**（加载不在撤销域内）。

## namespace Office.Formula

| 类型 | 形态 | 职责 |
|---|---|---|
| `FormulaEngine` | class（每 Workbook 一份） | 依赖图 + 惰性求值 + 脏标记重算 + 环检测 |
| `FormulaFuncs` | class（引擎内一份） | 函数表：内置 45 函数 + `Register` 扩展位 |
| `FormulaParser` | class | 公式文本 → AST（`error` 可查询） |
| `FormulaEval` | static class | AST 求值 + Excel 强转口径 + 区域遍历 |
| `FormulaValue` | class | 运行期值：Number/Text/Bool/Error/Range/Blank |
| `FNode` | class | AST 节点（Number/Text/Bool/ErrorLit/CellRef/RangeRef/Unary/Binary/Call） |
| `FormulaLookup` | static class | VLOOKUP/HLOOKUP/INDEX/MATCH/COUNTIF/SUMIF/AVERAGEIF + criteria/通配 |

### 关键签名

```
// FormulaEngine
FormulaEngine(Workbook doc)
ValueWriter writeValue             // 写回钩子（delegate void(int sheetId,int row,int col,CellValue v)）
                                   //   默认 null=直写模型；UI 可换成命令层执行（重算进撤销域）
void   RebuildGraph()              // 扫全簿公式建图（解析失败置 #NAME? + warning）
bool   RecalculateAll()            // 全量重算；返回是否有环
void   MarkDirty(int sheetId,int row,int col)   // 值变更 → 该格+后继闭包置脏
bool   RecalculateDirty()          // 增量重算；返回本次是否有新环报告
int    FormulaCount { get; }
List<string> warnings              // 解析失败等（Rebuild 清空）
List<string> cycles                // 环路径 "Sheet1!A58 → Sheet1!A59 → Sheet1!A60 → Sheet1!A58"
static FormulaValue FromCellValue(CellValue)
static long PackKey(int sheetId,int row,int col) / UnpackSheet/UnpackRow/UnpackCol

// FormulaFuncs（内置 45：SUM AVERAGE COUNT COUNTA MIN MAX IF AND OR NOT IFERROR
//   ISERROR ISBLANK ISNUMBER ISTEXT TRUE FALSE ROUND ABS SQRT INT MOD POWER
//   LEFT RIGHT MID LEN TRIM UPPER LOWER CONCATENATE TEXT TODAY NOW DATE YEAR
//   MONTH DAY VLOOKUP HLOOKUP INDEX MATCH COUNTIF SUMIF AVERAGEIF）
void Register(string name, Fn impl)   // 扩展位（实例级；键大写归一，可覆盖内置）
delegate FormulaValue Fn(List<FormulaValue> args, FormulaEval.Ctx ctx)
static FormulaValue Call(string name, List<FormulaValue> args, Ctx ctx)  // 未知 → #NAME?
// 文本码点小件（中文按字符不按字节）
static string TextLeft/TextRight/TextMid(string, int...)
static int ByteOffsetOfCodePoint(string, int)

// FormulaParser
FNode Parse(string text)           // 失败 null；error 必读；容忍前导 '='
static bool TryParseRefWord(string, out row, out col)
// 文法：比较 → & → + - → * / → ^（左结合，Excel 口径）→ 前缀 -/+ → 后缀 % → 原子
// 引用：A1、$A$1、Sheet1!A1、'My Sheet'!A1:B2、区域、全列 A:B、全行 1:5

// FormulaEval
static FormulaValue Eval(FNode, Ctx)
class Ctx { Workbook doc; int curSheetId; CellReader readCell; FormulaFuncs funcs; }
delegate FormulaValue CellReader(int sheetId, int row, int col)   // 空格返回 Blank
delegate bool RangeVisitor(FormulaValue v)                        // false=提前终止
static bool RangeIterate(FormulaValue range, Ctx, RangeVisitor)   // 全列按已用上界截断
static FormulaValue ToNumber/ToText/ToBool(FormulaValue)          // Excel 强转口径
static FormulaValue Scalarize(FormulaValue, Ctx)                  // 单格区域解引用
static int StrCompare(string, string)                             // 字节序（小写化后）

// FormulaValue
static FormulaValue Num/Txt/Bl/Er/Blank/Rng(...)
FValKind { Number, Text, Bool, Error, Range, Blank }
```

**强转/比较口径**（对齐 Excel，详证见探针）：算术文本严格数字解析（失败
`#VALUE!`）、布尔 1/0、空格 0；`&` 数字走 General 编码、空格 ""；条件文本只认
TRUE/FALSE；比较"数值域（数/布尔/空格）< 文本"，文本对文本不区分大小写。
聚合口径：区域参数只取数字格（文本/布尔跳过）；直接文本参数可解析才收
（失败 `#VALUE!`）；COUNTA 数一切非空；AVERAGE 无数字 `#DIV/0!`。

## 使用范式（下游对接提示）

```
// 读文件（headless；加载后清撤销历史）
XlsxReader reader = new XlsxReader();
Workbook doc = reader.Load(bytes);
if (doc == null) { show(reader.error); }
for (string w in reader.warnings) { ... }        // 降级提示
history.Clear();                                  // Core 对接建议

// 重算（加载后/打开后）
FormulaEngine engine = new FormulaEngine(doc);
engine.RebuildGraph();
bool hasCycle = engine.RecalculateAll();          // 环详情 engine.cycles

// UI 编辑路径（命令层执行 + 引擎增量重算；重算结果经钩子进撤销域）
engine.writeValue = (int sid, int row, int col, CellValue v) => {
    history.Execute(doc, new SetCellValueCommand(sid, row, col, v));
};
history.Execute(doc, new SetCellValueCommand(sid, r, c, CellValue.Number(1)));
engine.MarkDirty(sid, r, c);
engine.RecalculateDirty();

// 写文件
XlsxWriter writer = new XlsxWriter();
byte[] out = writer.Save(doc);
if (out == null) { show(writer.error); }
```

## 已知边界（W2a 明确不做 / 未决问题）

- **共享公式**（`<f t="shared" si="n">）从属格不翻译相对引用偏移——缓存值仍正确
  读入，公式文本只有主格有。M2 扩展位：读侧按 si 表 + ref 偏移翻译。
- **主题色**（`<color theme="n"/>`）与图案/渐变填充不解析（Core CellStyle 冻结
  边界外）→ None + warning。等 Core M2 扩展位落地再接。
- **未列入内建表的 numFmtId**（27..36 本地化日期变体等）按 General 处理——
  numberFormat 与日期判定保持同一口径，避免"格式串未知却按日期展示"的错位。
- **公式求值是值语义**：INDEX/MATCH 返回值不是引用（不支持 `INDEX:A1` 二次
  定位）；不支持数组公式溢出（#SPILL! 检测）、不支持定义名、交叉运算符
  （空格交集）、`INDIRECT/OFFSET` 动态引用。函数表 `Register` 是扩展点。
- **XML 1.0 非法控制字符**（除 \t\n\r）在写出时剔除（极少见）。
- **`TEXT()` 数字段**支持 0/#/,/% 子集；科学计数/分数段回落 General 编码。
- 大表性能未做基准（依赖图区域展开有 100k 帽 + 常脏兜底，语义正确优先）。
