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
> 基准库首航即抓出两个真缺陷，收敛基线确立（摘要见提交正文）。

- [ ] M0-2 安装剩余依赖包：Zan.Gui 系（M0-5 spike 前装）与 Zan.Pdf；Zan.IO / Zan.Xml 已装
- [ ] M0-10 剪贴板 HTML 格式缺口：Gui.Backend.Clipboard 仅纯文本（实测），Excel 式富文本粘贴需平台驱动扩展（M1 编辑器时启动）

## 缺陷

- [ ] D1 编译器 binder 双层缺陷（已根因定位，IR 实证）：**① 扩展方法可见性泄漏**——编译单元合并 using（§一.8 同族残留）使未 import Linq 的文件看到 Enumerable 系扩展；**② void 接收者漏闸**——扩展候选的接收者兼容检查对"类型判不出"放行。合成效应：Gui 导入 + 链式 `StringBuilder.Append`（内建签名 `void Append(object)`，builtin_api.c:52）→ 第二环被 `Enumerable.Append<T>(this List<T>,T)`（Zan.Linq Enumerable.Modern.zan:257）接住，StringBuilder 当 this 传入 → 运行期段错误。IR 铁证：Main 内 `Enumerable_Append$$string(%sb,…)`（g6.ll:2199878 附近）。污染面：生态扩展方法 243 个。修复：扩展可见性按文件 using 快照过滤 + void 接收者在扩展候选前直接拒绝；conformance 用 g11（必须 E3068）/g9 形态（必须通过）。复现矩阵 `_scratch/m0/g1~g12`；上游 zan-lang 闭包在途（call/binder 大波改动未落库），补丁草案已备、待落库合入
- [ ] D2 double 序列化非精确往返（写侧保真）：`Num()` 用 `ToString()` 输出约 16 位有效数字，读→写→读后 ULP 漂移（`1.0000000000000006E+300`→`…12E+300`；列宽 `26.082031249999996`→`…99999`）。证据 `_scratch/m0/rt_com_values_v4.facts` 等 5 例（基准库首航抓出）。修复：fp.Num 与 writer 数值串改 17 位精确往返格式（或 shortest-round-trip 保证），reader 严格解析对齐 strtod 精度
- [ ] D3 writer 默认字体继承未保真：golden 里 `font="" sz=0`（读侧归一为"等于簿默认即继承"），writer 把 Calibri/11 物化进每个样式，往返后归一失效。证据 `_scratch/m0/rt_com_style_v1~v3.facts`。修复：XlsxWriter 输出簿默认字体、样式省略与默认相等的 font/size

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

（引擎五包全部冻结交付，波次 3 待 M0-5/6/7 spike 出结论后启动。）
