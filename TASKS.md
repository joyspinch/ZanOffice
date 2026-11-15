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

- [ ] 未建模部件 pass-through（T2 真保真）：XlsxWriter/DocxWriter/PptxWriter 均从模型
  重建整包，只写 ~6 个建模部件——打开带图表/图片/条件格式/数据验证/批注/媒体的真实
  文件再保存即丢失（XlsxWriter.zan:103-143 实证；fp 36 类 facts 测不出）。需：读侧
  保留未建模 ZIP 部件原文 + 写侧透传 + rels/[Content_Types] 修补 + 与模型化部件
  冲突规则；xlsx 先行（charts/drawings/media/CF/DV 一组），docx/pptx 随后。语料：
  每格式加 2~3 份带未建模部件的语料，闸门加"部件存在性+字节保真"事实类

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
- [ ] 多 sheet 成组选择、公式栏实时预览与函数提示、列宽拖拽改宽、填充样式复制
- [ ] W7 功能布局：**已验收提交**（d4efa17 + b89989b）——OfficeShell 统一框架 +
  三窗体骨架齐（表格 39 命令映射/文字 DocShell/演示 PresShell），851 新断言、
  六重回归不回退；Gui 依赖收敛 ShellWidgets 一处。摘要见提交正文。
  调功能阶段账目在 docs/API.md W7a/W7b 边界节与能力映射表
- [ ] 文件选择器浮层（打开/另存为真路径）——M0-10 同族平台缺口，W8 候选
- [ ] 结构命令（插删行列）公式引用翻译——Core 未做，属冻结变更，需评审后才动
- [ ] 重算结果进撤销域的步数语义（"撤销一次输入"需两步）——根治需 Core 跨格事务语义，同上需评审
