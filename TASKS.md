# TASKS.md — 任务台账

> 只记当前欠账：未开工的结构性任务与未修缺陷。结单即整条移出（摘要进提交正文），
> 编号不复用，作废留 `[-]` 并注原因。不做工作日记。

## M0 骨架与可行性（进行中里程碑）

> M0-1/3/4 已结单（xlsx 双闭环，见提交 b0f8bd0）；M0-5 已结单：Gui 静态度量
> 无头可用、逐码点可加性差 0px、线性 200%、ascent 1.06em（CJK 正常），
> IFontMetrics 适配器契约已实证（摘要见提交正文）。

- [ ] M0-2 安装剩余依赖包：Zan.Gui 系（M0-5 spike 前装）与 Zan.Pdf；Zan.IO / Zan.Xml 已装
- [ ] M0-6 IME spike：合成输入事件在自绘网格编辑态中可用（中文输入法实机，需用户配合）
- [ ] M0-7 剪贴板 spike：文本 + HTML 格式读写能力结论
- [ ] M0-8 保真度基准库工具链 v1：语料目录约定、渲染 diff、分数报告端到端
- [ ] M0-9 xlsx 基准语料首批 ≥30 份（Office/WPS 混合来源）

## 缺陷

- [ ] D1 编译器 binder 双层缺陷（已根因定位，IR 实证）：**① 扩展方法可见性泄漏**——编译单元合并 using（§一.8 同族残留）使未 import Linq 的文件看到 Enumerable 系扩展；**② void 接收者漏闸**——扩展候选的接收者兼容检查对"类型判不出"放行。合成效应：Gui 导入 + 链式 `StringBuilder.Append`（内建签名 `void Append(object)`，builtin_api.c:52）→ 第二环被 `Enumerable.Append<T>(this List<T>,T)`（Zan.Linq Enumerable.Modern.zan:257）接住，StringBuilder 当 this 传入 → 运行期段错误。IR 铁证：Main 内 `Enumerable_Append$$string(%sb,…)`（g6.ll:2199878 附近）。污染面：生态扩展方法 243 个。修复：扩展可见性按文件 using 快照过滤 + void 接收者在扩展候选前直接拒绝；conformance 用 g11（必须 E3068）/g9 形态（必须通过）。复现矩阵 `_scratch/m0/g1~g12`；上游 zan-lang 闭包在途（call/binder 大波改动未落库），补丁草案已备、待落库合入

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
