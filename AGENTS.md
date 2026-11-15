# AGENTS.md — Zan Office 项目约定

完整开发计划见 [PLAN.md](PLAN.md)，任务台账见 [TASKS.md](TASKS.md)。

## 构建命令（唯一正确形态，工作目录 = 仓库根 D:\project\office）

```
D:/project/zan-lang/build/zanc.exe <全部.zan源文件...> --auto-stdlib -o build/<名字>.exe
```

- `--auto-stdlib` 自动发现 stdlib 与 `.zan-packages/` 里的包命名空间（装包用
  `zan pkg_install`，落在 `.zan-packages/`，不入库）。
- **不会**自动拉取项目内兄弟 .zan 文件——同包多文件必须全部枚举在命令行里。
- 运行时工作目录必须是仓库根，相对路径（如 `tests/fixtures/probe.xlsx`）按根解析。
- **GUI 工程（Form + .html 设计通道）手动构建必须带 `--embed src/名字.html=名字.html`**：
  `zan.proj` 的 `gen.embed` 只在 IDE 构建管线生效，手动 `zanc 目录` 不带 embed 会得到
  白板窗体（FindDoc 找不到设计文档，实证 2026-11-15）。
- **CLI 与探针不同编**：`tools/xlsx2csv` 有自己的 `Main`，探针编译时枚举源要排除 tools/
  （`find packages/... 探针.zan`），CLI 单独枚举含 tools/ 全源。
- 编译器版本 zanc v0.2.22；诊断读 `diagnostics[]`（file/line/column），从第一条修起。

## 目录

| 路径 | 内容 |
|---|---|
| `packages/<Name>/src/…` | 引擎与格式包（每包一个 README，公开 API 见包内 docs/API.md） |
| `app/` | 应用外壳（可执行） |
| `tools/` | 命令行工具与基准库 diff 工具 |
| `tests/fixtures` | 测试语料与固定样本 |
| `_scratch/<主题>/` | 一次性探针（不入库，收尾清理） |
| `build/` | 编译产物（不入库） |

## 纪律

- 引擎包（`packages/Zan.Office.Core`、`Zan.Xlsx`、`Zan.Docx`、`Zan.Pptx`、`Zan.TextLayout`）
  不得依赖 Zan.Gui——headless 是包级强制。
- GPL/AGPL 开源 Office 项目只做黑盒对照，不读源码；蓝本限 Apache/MIT/BSD 项目与 ECMA-376 规范。
- 探针只进 `_scratch/`；一次性产物不进源码树；提交信息 `<scope>: <一句话结果>`，路径限定提交。
- `System` 根命名空间的内建类型（Console/StringBuilder/Convert/Task 等）无需 `using` 即可用（实证 2026-11-14）；子命名空间仍需显式 using 到声明层。
- **禁止链式 `StringBuilder.Append`**（`.Append(x).Append(y)`）：内建 Append 返回 void；链式第二环在 void 接收者上会被**扩展方法**错误接住（D1：扩展可见性泄漏 + void 接收者漏闸），编译通过、运行期必然段错误。一律单语句逐次 Append；拼串优先用插值/`+`（实证安全）。
- `set` 是保留字（同 var/out/base 族，实证 2026-11-15）；char/ToCharArray/new string(char[]) 均不存在——ASCII 字节操作走 `byte[]` + `arr.ToStr(0,len)`。
- 高精度 double 解析禁累乘（`x = x*10 + d` 在 ≥16 位有效数字有 ULP 误差）——用 strtod 系：`s.ToDouble()`（StringExtensions，正确舍入）；NumText.TryParse 已换 strtod 核心（D2 修复）。
- PowerShell 5.1 对无 BOM .ps1 按 ANSI 读：脚本含中文必须走 `[char]0xXXXX` 码点拼接（astral 用代理对 0xD83D+0xDE00），否则字面量静默乱码（com_smoke 首版实证）。
- Gui 文字度量（M0-5 实证）：`Canvas.MeasureText / FontHeight / FontAscent` 是**静态度量，控制台无头可用**（无需窗口，像素口径）；逐码点可加性成立（差 0px）、字号线性 200% 成立；`descent = FontHeight − FontAscent`，CJK 字体 ascent≈1.06em 属正常。TextLayout 的 IFontMetrics 适配器契约：`AdvanceOf(cp) → MeasureText(Encoding.Utf8FromCodePoint(cp), 像素字号)`。
- Zan 语言陷阱速查与验证纪律：`C:\Users\QQ\.agents\skills\zan-development\SKILL.md`；
  数据建模纪律：`C:\Users\QQ\.agents\skills\data-modeling\SKILL.md`。
