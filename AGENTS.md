# AGENTS.md — Zan Office 项目约定

完整开发计划见 [PLAN.md](PLAN.md)，任务台账见 [TASKS.md](TASKS.md)。桌面 AI 助手的配置、数据范围和验证方法见 [AI.md](AI.md)。

## 构建命令（工作目录 = 仓库根）

- **Windows 桌面整包**：`python -I tools/build_windows.py`，默认以 `--publish` + `--auto-stdlib` 按需加载产出零外部 DLL 的单文件 `build/ZanOffice.exe`（`--dev` 切换 `-O0` 快速迭代，`--oz` 启用 `-Oz` 极致体积优化，`--verify-sdk` 按 `tools/windows-sdk.lock.json` 校验锁定 SDK）。
- **macOS 桌面整包 / 类型检查**：`python3 -I tools/build_macos.py`（自动识别本机 `zanc`/`zanc2` 与宿主架构并内嵌 `skins`/`icons`/`chartthemes`/`earthrise`，支持 `--check-only` / `--dev` / `--oz` / `--arch arm64|x64`，兼容 `../zan-lang/packages` 与同级 `../zan-packages-split/` 独立包仓）。
- **跨平台回归门禁**：`python3 -I tools/run_gates.py`（支持 `--only <gate>` 与 `--no-publish`）。

以下通用命令用于单独构建 CLI 和探针：

```
../zan-lang/build/zanc <全部.zan源文件...> --auto-stdlib -o build/<名字>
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

## Windows SDK 验收与复现

`tools/windows-sdk.lock.json` 的 `revision` 指向 `zan-lang` 上游源码提交。`inputs` 分别校验 39 个包（含 `zan.pkg`、源码、Zan.Gui.Charts 主题及 win-x64 驱动）、标准库、运行时源码 `src/runtime`、加速源码 `src/accel`、皮肤、图标、本机编译器、链接器及 MinGW 库，共 47 组输入。构建和门禁都显式指定 `ZAN_RUNTIME_SRC` 和 `ZAN_ACCEL_SRC`，导出目录须包含这两组源码。严格构建和门禁运行时忽略环境中的 `ZAN_RUNTIME_OBJ` 和 `ZAN_RUNTIME_EXTRA_OBJS`。文本按 LF 比较，二进制按原始字节比较。`--verify-sdk` 直接检查传入的源码目录，发现改动即退出。开发构建仍可使用工作区。

从 `1776964862` 起，`zan-lang` 主仓通过 `tools/sdk_packages/zan.lock` 锁定独立包。Office 的导出和审计读取**目标提交**中的包锁。优先复制内容摘要匹配的本机安装目录，否则从同级 `../zan-packages-split/<仓库名>` 的 Git 对象库提取锁定提交。按 `zan-pm` 的 `zan-pkg-tree-v1` 格式再次校验整包 SHA-256 后才计算 Office 的 47 组输入。若本机缺包，在干净的 SDK 检出中运行 `python -I -B scripts/restore_sdk_packages.py`，或取得独立仓中锁定的提交。审计本身不联网，不更改包工作区。旧版单仓提交仍使用主仓 `packages/` 快照。

共享 SDK 正在开发时，可从本地 Git 对象库导出锁定版本到一个新目录。下面的命令在 Office 根目录执行，`--compiler` 应指向原 SDK 的 `build/zanc.exe`。编译器、`ld.lld.exe` 和 `mingw/lib` 下的 `.a`、`.o` 文件须与验收指纹匹配。仅复制编译器会缺少链接依赖。

```powershell
python -I tools/build_windows.py --export-sdk build/sdk-release
python -I tools/run_gates.py --sdk build/sdk-release --compiler ../zan-lang/build/zanc.exe
python -I tools/build_windows.py --sdk build/sdk-release --compiler ../zan-lang/build/zanc.exe --verify-sdk --check-only
python -I tools/build_windows.py --sdk build/sdk-release --compiler ../zan-lang/build/zanc.exe --verify-sdk
```

对照上游时，先执行 `git -C ../zan-lang fetch origin main`，再运行 `python -I tools/build_windows.py --audit-upstream origin/main`。命令只读取本地 Git 对象和工作区，输出 JSON，不刷新锁。`lock_to_upstream` 列出验收锁到上游提交的输入变化，`upstream_to_head` 列出本地提交差异，`head_to_worktree` 列出工作区差异。`local_toolchain_changes` 单列本机编译器、链接器和库的变化，`compiler_matches_lock` 只反映编译器本身。`upstream_contains_locked_commit` 为 false 时请核对两边的提交历史，判断是否有需要保留的修复。默认审计只报告差异，严格构建仍使用 `--verify-sdk`。

要让自动验收在上游缺少锁定提交或任一输入变化时失败，可使用 `python -I tools/build_windows.py --audit-upstream origin/main --require-aligned`。命令保留 JSON 报告，`aligned` 为 false 时退出码为 1。`locked_only_commits` 和 `upstream_only_commits` 分别统计两边独有的提交。前者大于零时先检查原锁独有的修复，必要时将其连同测试同步上游。上游已包含锁定提交且 47 组输入全部一致时，其他包的更新或本机工作区差异不会阻塞上游验收。

若 `locked_commit_available` 为 false，当前 Git 对象库找不到旧锁提交。此时提交包含关系和独有提交数为 null，仍逐组比较指纹，严格审计失败。先尝试获取旧对象。历史无法恢复时，用通过旧锁验证的源码快照和候选快照复核差异，再走候选验收流程。

升级时先将需保留的行为和回归用例同步到 `zan-lang`。执行 `git -C ../zan-lang fetch origin main`，再运行 `python -I tools/build_windows.py --candidate origin/main --export-sdk build/sdk-next`。候选锁只写入导出目录。用 `build/sdk-next` 运行上述门禁。验收前可执行 `python -I tools/build_windows.py --sdk build/sdk-next --compiler ../zan-lang/build/zanc.exe --verify-sdk --sdk-lock build/sdk-next/windows-sdk.lock.json --output build/ZanOffice-candidate.exe`，按候选锁严格构建并联调。此命令不修改仓库验收锁。门禁、桌面联调、提交与编译器核对通过后，再将同一份候选 `windows-sdk.lock.json` 替换到 `tools/`，按默认锁复核。锁规则测试命令为 `python -I tests/test_windows_sdk.py`。

## 目录

| 路径 | 内容 |
|---|---|
| `packages/<Name>/src/…` | 桌面 UI 交互包（`Zan.Office.UI`、`Zan.Bitable.UI`、`Zan.Workflow.UI`）；11 个纯 headless 引擎包已上移至 `../zan-lang/packages/`（`Zan.Office.Core/Format/Pdf/Collab/Collab.Net/Workflow`、`Zan.Xlsx/Docx/Pptx/TextLayout`、`Zan.Bitable.Core`） |
| `app/` | 应用外壳（可执行） |
| `tools/` | 命令行工具与基准库 diff 工具 |
| `tests/fixtures` | 测试语料与固定样本 |
| `_scratch/<主题>/` | 一次性探针（不入库，收尾清理） |
| `build/` | 编译产物（不入库） |

## 纪律

- 纯 headless 引擎包（已上移至 SDK/独立包仓的 `Zan.Office.Core`、`Zan.Office.Format`、`Zan.Office.Pdf`、`Zan.Xlsx`、`Zan.Docx`、`Zan.Pptx`、`Zan.TextLayout`、`Zan.Bitable.Core` 等）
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
