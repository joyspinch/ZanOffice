# TASKS.md — 任务台账

> 只记当前欠账：未开工的结构性任务与未修缺陷。结单即整条移出（摘要进提交正文），
> 编号不复用，作废留 `[-]` 并注原因。不做工作日记。

## M0 骨架与可行性（进行中里程碑）

- [ ] M0-1 git init 与包级目录骨架（packages/Zan.Office.Core、Zan.Xlsx、Zan.TextLayout…，引擎包依赖声明不含 Zan.Gui），首次提交 PLAN/TASKS
- [ ] M0-2 安装依赖包：Zan.IO、Zan.Xml、Zan.Pdf、Zan.Gui、Zan.Gui.DataTable、Zan.Gui.Charts、Zan.Gui.Workplace、Zan.AppUpdate
- [ ] M0-3 xlsx 只读闭环：解 zip → 解 sheet1.xml/sharedStrings → 模型 → 打印全部单元格
- [ ] M0-4 xlsx 写回闭环：改两个单元格 → 重新打包 zip → 用 WPS/Office 打开核验
- [ ] M0-5 Gui 文字测量 spike：中英文混排测量精度与 shaping 能力结论
- [ ] M0-6 IME spike：合成输入事件在自绘网格编辑态中可用（中文输入法实机）
- [ ] M0-7 剪贴板 spike：文本 + HTML 格式读写能力结论
- [ ] M0-8 保真度基准库工具链 v1：语料目录约定、渲染 diff、分数报告端到端
- [ ] M0-9 xlsx 基准语料首批 ≥30 份（Office/WPS 混合来源）

## 缺陷

（无）

## 引擎波次（M0 出口后启动）

- [ ] W1 Core：Zan.Office.Core 模型+命令层完成并 API 冻结（并行闸门）
- [ ] W2a Xlsx：完整读写+公式引擎+CLI 转换器（依赖 W1）
- [ ] W2b TextLayout：行断/分页引擎+golden 测试（依赖 W1）
- [ ] W2c Docx：格式解析/写回先行，排版接入依赖 W2b
- [ ] W2d Pptx：格式解析/写回先行，排版接入依赖 W2b
