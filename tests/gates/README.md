# 闸门（tests/gates/）——可复跑的回归判据

闸门 = **判定用的可执行断言**，不是一次性探针。一次性探针仍按项目约定进
`_scratch/`；闸门进 `tests/gates/`，随仓走、随 CI 走。

## 硬规矩

1. **不依赖任何外部程序**：闸门只用 zanc 编译产物 + 标准库（ZIP/XML/IO）就能跑。
   不许把 Microsoft Office / WPS / COM 当成判据——那些机器没装 Office 就红，
   判据就不成立。Office 只能作为**可选加分证据**（单独的脚本，跑不跑都不影响
   判定结果）。
2. **断言包级事实**：部件存在性、字节一致、关系闭合、内容类型覆盖、模型往返
   一致——这些在任何机器上都能复算。
3. **退出码即结论**：0 = 全过，1 = 有失败项（逐条打印原因）。

## 现有闸门

| 闸门 | 判据 |
|---|---|
| `report_layout_gate.zan` | 离屏生成 Word 和 PPT 报表。覆盖普通明细、汇总与合计、1 至 120 条不等高明细、整组同页、逐页表头及续标、末条与小计、无解拒绝、字号和手工行高、窄纸、二次刷新、移行、批注重定位、换序改值及名称带“（续）”的新增分类。检查 PPT 原样刷新、越界图表、重叠表格、超大标题和安全位移。使用 `examples/Office-sales-source.zbit` 的字段结构和内存合成数据。 |
| `doc_layout_gate.zan` | Windows 编辑器离屏排版与演示保存。检查 DOCX 中英文分组、数字和非 BMP 码点、跨段反选、单元格内多段选择、选区格式、半磅字号与输入格式继承、七类原生图表插入与改值、撤销重做、空确认、非法数据、相邻图表及内嵌工作簿保真、预览去重、空点与零值、环绕命令保护、加密另存后图表与工作簿字节一致。覆盖 PPT 图表嵌入工作簿、组合图和散点图、零值及负数、3D 图表撤销与重做、原样透传、加密重开和数据同步。验证另存与导出文件名、空文件名拦截、表格上下文切换与折叠、合并能力检查、合并起点底纹和对齐、表头开关、上方插行和左侧插列、插列保留列宽比例、表格厘米值往返、末列调宽、宽高原子校验、整表均分取整与自动行高恢复、表格宽高预览、合并格与续格宽度、重复提交保护、修订拦截、调整后缩放与撤销重做、表格空段、相邻段间距、固定行高、最小行距、讲义 75%～200% 六档分页、重复表头、打印缩放及恢复，以及独立 PDF 导出、单倍与固定行距、去掉段后距、普通与嵌套表格的临界分页。使用 `examples/` 的三份 DOCX 和本机字体，基准字体为微软雅黑，无需安装 Office。 |
| `docx_gate.zan` | docx 保真透传（部件字节保真/内容不丢/关系闭合/内容类型覆盖/未建模元素留存）+ 模型往返一致性 |
| `pptx_gate.zan` | pptx 保真透传（同上五条）+ 模型往返一致性 + **编辑流**（删页/加页后保存） |
| `xlsx_gate.zan` | xlsx 基准语料读侧 + roundtrip 事实一致（对照 `tests/baseline/xlsx/*/golden.facts`；含共享公式偏移、theme 色+tint、图案/渐变填充降级语义） |
| `grid_gate.zan` | 不启动窗口，执行真实查找、替换、撤销、重算和筛选。用稠密数组对拍乱序稀疏写入后的查找结果 |
| `ai_gate.zan` | 离线检查服务地址、摘录范围、视图命中数、批量填充行映射与撤销重做、AI 字段保存重开与跨批次更新、按字节和行数分批、十批上限、末批变化时整体拒写和整组撤销重做、人工值保护、来源选择上限与顺序、隐藏与删除来源列后的规则修复、规则过期拦截、修改任务后的重算与撤销重做、空表字段与看板持久化、节点确认与过期、AI 输入列顺序、重名及缺列拦截、选列后字节上限、文本与记录混接拦截、CSV 筛选后经 AI 节点写 Word 并导出 PDF、结构化回复校验及 CSV/XLSX/多维表回读、双分支共享筛选与独立确认、源文件和目标路径冲突检查、隐式 PDF 路径、单分支过期、运行历史上限与翻页、汇报大纲结构与长度限制、DOCX/PPTX 保存重开、标题与列表、演讲者备注、双向本地转换、UTF-8 长段拆分及删除修订排除、可编辑表格往返、非等宽列适配、异常宽度与合并校验、多行跨页表头、隐藏组合和备注选择、PNG 媒体复用、浮动图锚点与图注往返、图表混排顺序、裁剪与删除图片排除、Word 跨页表格生成原生图表、异常数据保留原表、图表数据转讲义、隐藏图表排除和未保存编辑优先 |
| `bitable_gate.zan` | 多维表格模型与持久化、AI 规则克隆、普通文件兼容及无效规则和摘要的容错 |
| `collab_gate.zan` / `collab_ws_gate.zan` | 协作模型与 WebSocket 同步 |
| `commercial_gate.zan` | 文件保存、恢复、设置及跨格式回归 |
| `workflow_gate.zan` | 工作流与文档集成、自动化断链与分叉拒绝、试跑快照隔离及跳过 Webhook |

## 编译与运行

在仓库根目录执行，默认从相邻的 `../zan-lang` 读取 SDK。每个门禁单独编译，产物写到 `build/gates/`。

```powershell
python -I tools/run_gates.py
python -I tools/run_gates.py --only ai
python -I tools/run_gates.py --only doc_layout
python -I tools/run_gates.py --only report_layout
python -I tools/run_gates.py --only grid
python -I tools/run_gates.py --only xlsx
```

### 使用已验收的 SDK

如果相邻仓库正在并行开发，可用锁文件对应的编译器和独立源码快照复现构建。在 PowerShell 中将 `$compiler` 设为已验收的 `zanc.exe` 绝对路径，将 `$snapshot` 设为尚未创建的快照目录。编译器旁的链接器和库也要保留。

```powershell
python -I tools/build_windows.py --audit-upstream origin/main --compiler $compiler --require-aligned
python -I tools/build_windows.py --export-sdk $snapshot --compiler $compiler
python -I tools/build_windows.py --sdk $snapshot --compiler $compiler --verify-sdk
python -I tools/run_gates.py --sdk $snapshot --compiler $compiler
```

审计输出中的 `lock_to_upstream` 显示源码输入差异，`local_toolchain_changes` 单列编译器、链接器和库的变化。`locked_only_commits` 大于零时，先核对锁中独有的提交是否需要同步到上游。上游已包含原锁且有新改动时，可用 `--candidate origin/main --export-sdk <新目录>` 导出候选，再通过 `--verify-sdk --sdk-lock <新目录>/windows-sdk.lock.json` 和候选源码构建验证。

`--check-only` 默认只做常规类型检查。要在链接前检查发布时的包能力声明和严格诊断，可在候选快照上显式加 `--publish`。通过后仍需运行门禁并构建整包联调。

```powershell
python -I tools/build_windows.py --sdk $snapshot --compiler $compiler --verify-sdk --sdk-lock "$snapshot/windows-sdk.lock.json" --publish --check-only
```

### 桌面与 PDF 检查

在 1920 × 1182、缩放 150% 的 Windows 桌面上使用新目录运行下列脚本。`verify_office_corpus.py` 遍历 `examples` 的 DOCX 和 PPTX，分别在隔离目录中打开副本并另存，核对正文、备注、表格行数、图片、图表缓存及嵌入工作簿部件。该脚本不比较渲染像素。`smoke_report_designer.py` 需要 Pillow，使用回环服务核对 AI 发送内容。带 `--office` 时还需 pywin32、Word 和 PowerPoint。

```powershell
python -I -X utf8 tests/verify_office_corpus.py build/ZanOffice.exe build/verify/corpus
python -I -X utf8 tests/smoke_report_designer.py build/ZanOffice.exe build/verify/designer --office
python -I -X utf8 tests/verify_grouped_pdf.py build/ZanOffice.exe build/verify/designer build/verify/grouped-pdf
python -I -X utf8 tests/verify_word_layout.py build/ZanOffice.exe build/verify/word-layout
python -I -X utf8 tests/verify_picker_layout.py build/ZanOffice.exe build/verify/picker
python -I -X utf8 tests/verify_ppt_curves.py build/ZanOffice.exe build/verify/curves --office
python -I -X utf8 tests/verify_word_rows.py build/ZanOffice.exe build/verify/rows
python -I -X utf8 tests/verify_word_baselines.py build/ZanOffice.exe build/verify/baselines
python -I -X utf8 tests/verify_ribbon_layout.py build/ZanOffice.exe build/verify/ribbon
python -I -X utf8 tests/verify_ppt_connectors.py build/ZanOffice.exe build/verify/connectors --office
python -I -X utf8 tests/verify_ppt_chart_layout.py build/ZanOffice.exe build/verify/chart-layout
python -I -X utf8 tests/verify_word_inline.py build/ZanOffice.exe build/verify/inline --office
python -I -X utf8 tests/verify_chart_frames.py build/ZanOffice.exe build/verify/frames --office
python -I -X utf8 tests/verify_report_reflow.py build/ZanOffice.exe build/verify/reflow --office
```

`verify_word_inline.py` 比较图文段落中的手动换行、行首空行、连续换行、表格及跨页定位，并按兼容模式 14 和 15 检查无显式边距的表格与行框。另测保留 settings 但未指定 compatibilityMode 的表格，以及父样式左边距、子样式右边距、表格直接覆盖右边距的组合。三种对齐共 12 个词和 6 张图片，横向误差小于 0.25 磅，纵向误差小于 0.4 磅。在 150% DPI 下，三张表的左右底纹和六张行内图片的四边与同一份文件的 PDF 偏差不得超过 2 像素。`verify_chart_frames.py` 检查 PPTX 未指定图框和网格线时的透明背景、刻度与组合标签，以及显式绘图区底色、边框和两种网格线。带 `--office` 时还使用 Excel，并比较 PowerPoint 的柱边、主次刻度端点（包括末尾不足一个间隔时的次刻度）、独立轴标签和标题颜色、字号及字重。`verify_report_reflow.py` 依赖本次 `report_layout` 生成的样本，核对普通明细第二页缩窄后的 38 条记录、逐页边距、移行底色和再次刷新后的 XML。另核对 12 个分类在汇总续页缩窄后仍与合计按顺序排布，并在删除或替换分类后保持合计与末条同页，24 或 26 个金额的页码与 Word 相同，横坐标和基线误差均小于 0.25 磅。

`verify_word_inline.py` 另测八份没有 settings 部件的 DOCX。保留或移除 stylesWithEffects 关系，各自检查左右边距都省略、仅设置左侧和仅设置右侧。再交换父子表样式的声明顺序，核对首格是否继承 12 磅的左边距。截图用金色条与绿色填充共同定位完整图片，仍要求四边与 PDF 相差不超过 2 像素。

独立表样式只指定左边距 7 磅时，右边距应为零。三层继承样本按父到子依次设置左右 12 和 8 磅、右 4 磅、左 7 磅。无 settings 时，顺序声明的结果为左 7 右 4 磅，反向声明为左 7 右 0 磅。兼容模式 14 下反向声明仍为左 7 右 4 磅。四份 DOCX 均与 Word 对照文字、图片位置，并核对桌面截图。

`verify_chart_frames.py` 在全负与正负混合的 PPTX 中分别检查系列的 3 磅紫色轮廓、独立点的 5 磅红色轮廓和仅覆盖填充的独立点。最后一种情况的负柱反色边框应为 0.75 磅黑色，正柱无边框。加 `--office` 时对照 PowerPoint 的矢量颜色和线宽，线宽误差须小于 0.01 磅。

同一份 PPTX 仅关闭 `showVal` 时，四根柱仍须显示系列名、分类名和色块。逐项核对标签与底部图例的填充、边框和最高 4 磅的描边宽度。标签中心和图例名称位置相对 PowerPoint 的偏差均须小于 3 磅。单独打开数值或关闭 `showLegendKey` 时，底部分类图例应保持不变。移动交叉轴到 40、最大值或最小值时，图例色块应与各柱的实际颜色一致。

`report_layout` 另将汇总末页的两个金额列都缩至 450 缇，分类列扩至 8700 缇。连续刷新两次，核对分类列释放空白、两个金额列都能完整显示、总宽 9600 缇不变，以及相邻页列宽和末行底色。`verify_report_reflow.py --office` 核对 26 个金额与 Word 同页且位置偏差小于 0.25 磅。

`report_layout` 将汇总续页的一个金额列缩至 450 缇。刷新应从同页另一金额列补足，保留分类列的 640 缇、表宽 9600 缇和右边距 260 缇，原文档不变。`verify_report_reflow.py` 检查两次刷新的正文 XML 完全一致、单元格宽度与网格一致、区域 7 和合计的底色跟随金额。加 `--office` 时核对全部 26 个金额的页码、横坐标与基线。

删除占满中间一张汇总表的区域 8 至 10 后，区域 11 和 12 应随原末表的列宽、380 缇右边距和 `28416F` 表头一起前移。检查剩余九个分类、合计 51.00 和 1,851.00、区域 7 与合计的高亮，并对照两次刷新后的正文 XML。`--office` 比较全部 20 个金额的页码、横坐标与基线，位置偏差须小于 0.25 磅。

文件选择器和曲线测试用独立 Windows 桌面、默认浅色主题与 Pillow。文件选择器检查目录和类型两侧的实际像素、上级按钮与空白间隔。曲线样本覆盖旋转椭圆、负向椭圆弧、三次及二次贝塞尔。带 `--office` 时使用 PowerPoint 导出参考图，在 1204 × 676 的幻灯片区域双向检查轮廓，横纵各允许 2 像素偏差。`verify_word_rows.py` 需要桌面 Word 与 PyMuPDF，比较 36 行对称和非对称边距样本的 PDF 行高，以及另 18 行双列混合边距的文字相对位置，允许偏差小于 0.2 磅。

`verify_grouped_pdf.py` 读取上一条命令保存的两份分组报表与 Office 参考 PDF，检查两端页数、组内明细顺序、每组小计及小计所在页。`doc_layout` 在 100%、125%、150%、175%、200% 和 250% 缩放下离屏绘制三种功能区，在 880 和 1060 逻辑像素两种宽度下检查四周像素。`verify_ribbon_layout.py` 在最小客户区 880 × 560 逻辑像素下核对字号菜单下翻、上翻、触发按钮及功能区水平翻页。连接符测试覆盖折线和曲线 2 至 5、自定义调整点、旋转、翻转与组缩放，带 `--office` 时比较 PDF 端点、控制点及双向轮廓。柱形图测试用 PyMuPDF 核对显式系列色、正负柱、零值、标签开关和显示格式，并覆盖柱形、折线和组合图超出手工轴范围时的边界交点与微小非零柱。

报表设计测试覆盖 Excel 原范围和多维表过滤视图、毛利折线、关闭明细、更新 D2 后切换选区、刷新前后两份报表、四种汇总、按指标单独设置并刷新、分组明细和组末小计、分组条数不等和负半分舍入、取消 AI 预览与确认发送。`doc_layout` 另测非对称上下边距、固定及最小行高、自动行高、PPT 占位符恢复母版位置与锁定对象保护、多行表头、跨页均排行高、旧版图表重新编辑、PPT 匹配宽高及保存重开。

桌面脚本会移动输入焦点。建议在独立的 Windows 测试桌面串行执行，避免其他窗口输入干扰选区与文件名。`verify_word_layout.py` 使用 pywin32 创建临时测试桌面，复用 `smoke_office_ai.py` 的文字选区和表格交互检查。脚本退出时释放该桌面。

完成验收后，可运行 `python -I tools/package_portable.py build/ZanOffice-portable.zip`，默认打包 `build/ZanOffice.exe`、指南、示例和 SDK 锁。`--extras` 可指定已核对的预览、说明和测试记录目录。输出文件须为新文件，脚本重新打开 ZIP 核对各文件 SHA-256。这个步骤不执行代码签名。

#### Excel 选区生成 Word 和 PowerPoint 报表

在客户区 1920 × 1182、缩放 150% 的 Windows 环境运行以下命令，使用新的输出目录。需要 PyMuPDF。带 `--office` 时还需 pywin32 和本机 Excel、Word、PowerPoint。

```powershell
python -I -X utf8 tests/smoke_office_reports.py build/ZanOffice.exe build/verify/reports --office
```

测试从 `examples/Office-sales-source.xlsx` 的副本选择 A1:D10，点击两种报表入口，检查原文件字节、表格逐行内容、图表缓存、嵌入工作簿、PDF 及隐藏数据。另测含合计行和超出两位小数的选区，检查提示、活动标签和选区。`--office` 使用 Excel 的 SUBTOTAL 核对金额，分别由 Word、PowerPoint 读取原生对象、导出 PDF，将汇总表头改为“销售区域”后另存。Zan Office 重新打开、导出 PDF 并另存，再由 Microsoft Office 复核修改结果和全部图表分类、数值。

在安装上述软件的电脑上，可用 `python -I -X utf8 tests/verify_report_charts.py build/ZanOffice.exe build/verify/embedded` 验证嵌入数据的编辑。脚本复制 `examples/Office-sales.docx` 与 `examples/Office-sales.pptx`，分别激活嵌入工作簿，将 B2 改为 43000.25。Zan Office 另存后，由 Word 和 PowerPoint 重新打开，分别检查序列和 Excel 单元格，同时确认独立汇总表的首项仍为 42,250.70。Excel 编辑窗口可能短暂出现。

`doc_layout` 分别验证 DOCX、XLSX、PPTX 的外部编辑、损坏后从备份打开和临时文件恢复。主文件可正常读取时，旧的 `.sha256` 和 `.bak` 不应触发回滚。主文件损坏时只在内存中打开备份，检查原文件字节数不变。另测临时文件已改名但摘要还没更新时，按日志校验新文件并补写摘要。`smoke_office_reports.py --office` 在 Word 和 PowerPoint 修改表头后放入旧摘要及备份，检查桌面导出与另存重开均保留修改，且不改变原件和旁路文件。

`verify_word_inline.py` 把表间空段的段落标记设为 18 磅，检测三张表的文字和图片位置。短页分别测试禁止和允许拆行。设置 `w:cantSplit` 后第三张表整体移到第二页，图片上沿距页顶 73.43 磅。允许拆行时两列首段留在第一页，图文段在第二页从 60 磅开始。将第三张表的最小行高分别设为 20 磅和 66 磅。前者仅第一页的片段保留最小高度，后者整行移至第二页。检查底纹高度、两页文字顺序和图片数量，图片纵坐标偏差小于 0.1 磅。仅核对加载、排版和导出，SDK 写回时的空段标记仍待补齐。

`doc_layout` 在两种缩放下检查单个表格段落的三页续排。同一字节位置的两张图须按原顺序保留各自的尺寸和后续文字的链接，打印视图不改写原段落。`verify_word_inline.py --office` 另用自动换行、手动换行、文字在图前、纯图片四份 DOCX 对照 Word。每份同一单元格内有九张不同高度的图，每页显示三张，旁列文字只出现在首页，表后文字位于末页。逐页核对图框四边与文字位置，容差分别为 0.1 磅和 0.25 磅。在 150% DPI 下滚动至末页，检查两张续页的图片上下沿和页间空白。

`verify_chart_frames.py` 从同一份报表生成标准和带标记的雷达图。核对四个分类、十个刻度、标题及图例，逐段检查折线与文字是否相交，刻度右边缘偏差须小于 2 磅。加 `--office` 后，四个分类文字中心与 PowerPoint 的横纵坐标偏差须小于 6 磅。`doc_layout` 另测八个方向及窄图框中的标签避让。

`verify_chart_frames.py` 检查上界为 42,250.70 的自动柱轴，演示 PDF 和原生 Word、PowerPoint 的刻度应覆盖 0 至 45,000，每格 5,000。另用 13 份演示文稿检查正负混合、零线落在半像素时的零值柱、全负、近等值及全零数据，覆盖分类轴标签 `nextTo`、`low`、`high`、`none` 和轴交叉值、上下限。按横坐标逐柱检查系列和数据点各自的 `invertIfNegative` 默认值与显式关闭行为。白色反色柱还须在浅底上保留可辨识的轮廓。比较刻度、公共基线和柱高占绘图区的比例，比例偏差小于 0.005。`--office` 另对照 PowerPoint 的柱边和分类标签纵坐标，误差小于 0.5 磅。`verify_report_reflow.py` 从 DOCX 汇总页的图表图像中检测圆角框、八个轴标签、12 根柱高和完整分类前缀。对照 Word 的 12 根矢量柱四边，误差小于 1.5 磅。

`report_layout` 将分组明细第二页首列缩至 640 缇，右内边距调至 260 缇，连续刷新两次。检查续标、记录底色、下一页恢复的宽度与正文 XML 稳定性。`verify_report_reflow.py --office` 另核对四张明细页分别有 12、9、13、4 条记录，金额 24.00 的底色随记录移到第三张明细页，两个小计均紧随组末行。分组的 80 个金额和普通明细的 76 个金额与 Word 页码相同，横坐标与基线误差小于 0.25 磅。另在第四条位置插入、删除记录，或插入新记录并同时删除原第 30 条，分组与普通明细的第一页仍分别以高亮的 12.00 和 13.00 结尾。核对六份报表刷新两次后正文 XML 一致、续页列宽与右内边距保留，并按上述容差比较 468 个金额的位置。

`verify_report_reflow.py --office` 对照普通和分组报表在两次刷新后的分页。明细表列宽相同，右内边距分别为 5、13 和 19 磅。核对 38 个金额的顺序和逐页右边距，偏差须小于 0.25 磅。

#### 图文混排与跨页表格

`verify_word_nested.py` 还检查单个正文行高于整页的六份双列表格。多段落、手工换行、中英混排各有 139 个编号，自动换行和跨页混色各有 421 个编号。混合样本的左列在两段长文之间插入跨页子表，右列为混色自动换行文字，共 233 个编号，另存重开后检查子表、换行和文字位置。逐页检查五页的编号顺序、重复表头、短列结束后的留空和末行后的正文。混色样本还检查每组编号的颜色、另存后的行数和源文本。`--office` 逐词对照 Word 的页面和位置，横纵偏差均须小于 0.25 磅。`doc_layout` 在 50%、100%、150%、200% 检查续页行号和源文档隔离。

`verify_chart_frames.py` 从相同的 DOCX 和 PPTX 图表读取 10,000 至 60,000 的纵轴，每格 6,250。演示还覆盖轴上限为 61,000 的情况，末刻度仍为 60,000。检查九个可选刻度无重叠，柱高与刻度间距成比例。`--office` 对照 Word 和 PowerPoint 的矢量柱形，检查文字 PDF 和演示截图中每根柱相对第一根的高度，误差须小于 0.015。

下面的 `--office` 检查也使用 PyMuPDF，对照 Word 与 Zan Office 导出的 PDF，检查第 2、3 页重复表头、18 条时段顺序和 13:00 的换页位置。另由 PowerPoint 检查折线平滑设置。

在客户区 1920 × 1182、缩放 150% 的 Windows 环境执行 `python -I tests/smoke_editorial.py build/ZanOffice.exe build/verify/exhibition`，输出目录须为新目录。脚本从首页分别创建“影像展策划书”和“影像展提案”，另存、重开并导出 PDF。检查三页文档的图片、每格宽度、表头与 18 个时段，逐页检查六页演示的对象边界、图片出处、表格，并比对小时折线图缓存、嵌入工作簿和文档中的计划人数。可选参数 `--office` 通过 pywin32 在桌面版 Word 和 PowerPoint 中校验表宽、分页、图表序列和表格，并导出对应的参考 PDF。桌面构建通过 `tools/build_windows.py` 内嵌 `app/ZanOffice/earthrise`，手工构建也需传 `--embed app/ZanOffice/earthrise=earthrise`。

安装了桌面版 Word、Excel 和 pywin32 的 Windows 环境可运行 `python -I tests/verify_word_chart.py`。脚本用临时副本打开 `examples/Office-chart-handout.docx`，将嵌入工作簿的 B7 从 204 改为 246.25。重新打开后核对两个系列和两张独立正文表格。该验证会启动 Office，常规门禁不需要安装 Office。 传入 `--desktop-dir <导出目录>` 可验证桌面另存的 `edited.docx` 和 `inserted.docx`，先读到 231.75，再由 Excel 改为 246.25，等 Word 刷新后保存并重开，同时检查插入第二张图后两图的数据。使用同一轮导出的 `selected.docx` 和 `cross-page.docx` 验证 Word 实际读取的斜体、下划线范围、页数、表格和图表。

运行 `doc_layout` 后，可以用 `python -I tests/verify_doc_pdf.py` 检查 `build/gates/layout-*.pdf` 的可提取文字、重复表头、页码与行距。这项可选检查使用 PyMuPDF。若已用 Word 将 `examples/Office-speaker.docx` 另存为 PDF，可追加 `--word-reference <参考文件路径>` 逐页比对正文，忽略空白并单独校验页码。

在 Windows 桌面测试环境（客户区 1920 × 1182，缩放 150%），可再运行以下两条命令。第一条分别通过按钮和回车导出 Word 讲义和 PPT，为避免混用旧结果，`--pdf-output` 指向一个新目录。第二条逐页比对讲义和独立 PDF 的文字，检查表格行距，按示例 PPTX 核对页面尺寸和可提取文字，确认未夹带演讲者备注。检查还会逐页比对两种操作的渲染像素，讲义同时对照独立导出结果。使用 `--fields` 代替 `--pdf-only` 可同时运行完整桌面测试，并输出 `chart-handout.pdf`，检查标题、图表和数据表是否同页，空点与零是否对齐。

```powershell
python -I tests/smoke_office_ai.py build/ZanOffice.exe --pdf-only --pdf-output build/verify/desktop-pdfs
python -I tests/verify_doc_pdf.py --desktop-dir build/verify/desktop-pdfs
```

`--only` 接受表中去掉 `_gate.zan` 后的名称。可用 `--sdk` 指向其他 SDK 源码树，`--compiler` 指定编译器，`--check-leaks` 启用泄漏检测。

XLSX 门禁还会在内存中新建双表工作簿，改名、调序、修改单元格并移动空白分组行，再透传保存并重开，核对分组层级和折叠状态。此项需要 SDK 的 `Zan.Xml` 保证 `XmlNode.Element()` 取到的子节点修改会反映到父文档的序列化结果中。若读侧通过但重开空表，先核对 `xl/workbook.xml` 中的 `r:id` 与 `xl/_rels/workbook.xml.rels` 中的 `Id`。

Windows 桌面 AI 的可选联调测试见 [AI.md](../../AI.md)。它启动桌面程序，通过本机回环服务验证五种编辑器的快捷键、结构化节点请求与未确认文本和记录的输出拦截，不需要模型密钥。加 `--fields` 可检查 AI 字段的保存、增量更新、规则编辑与跨页选列，以及画布筛选风险记录后两类 AI 节点的输入列范围、隐藏数据排除与属性栏编辑后保存重开。多批更新覆盖预览、取消、丢弃已生成结果、暂停、继续和仅重试失败批次。双分支工作流覆盖生成画布、逐路选列、部分确认或路径重复时不写入、两路确认后回读 Word 和 CSV。汇报场景检查 AI 生成 Word 和 PPT、错误大纲拦截，长表分页、包含备注及取消后的讲义标题，以及两种本地转换期间零请求。图文回归使用 `examples/Office-figures.docx` 和 `examples/Office-figures.pptx`，通过回车和按钮分别确认另存，检查文件名、PNG/JPEG 媒体字节、图片引用和可编辑图注。图表回归由 `examples/Office-charts.docx` 生成演示，沿幻灯片、图表、工作簿关系逐级读取，校验工作表名称、引用区域、系列名和 12 个数值，再验证讲义里的原生折线图、工作簿和正文表格均能区分缺失点与零值，重新打开并导出 PDF 后仍有图表预览。 文字编辑器使用真实按下、移动和松开事件验证标题局部斜体、双击选中文、三击选段、反向拖选表格数字、停在底边跨页滚动。另存后逐个检查字符格式和两张表格，核对原文、图表及嵌入工作簿。表格拖动测试检查相邻列总宽、每行 `tcW`、表头、第二行最小高度、Esc 取消和原地单击保留重做。重开 `resized.docx` 后沿新边界缩小行高并撤销一次调宽，检查 `resized-again.docx`。尺寸面板回归用快捷键打开，输入越界宽度，在保留高度的情况下纠错，再次打开后取消并重做。重开 `precise.docx` 后用侧栏均分列宽和恢复自动行高，得到 `balanced.docx`。`ribbon.docx` 验证从表格功能区打开尺寸面板后直接输入、垂直靠下、Esc 关闭调色板、配色、换格保留设计选项卡、清除底纹后撤销及独立重复表头，在 Microsoft Word 中回读两格的颜色和对齐方式。`verify_word_chart.py --desktop-dir` 通过 Word 复核各样本两张表的列宽以及首表第二行的高度规则和磅值。测试还覆盖图表逐格改值、撤销重做、取消、插入第二张图、图表与工作簿同步、保留正文表格以及重开导出 PDF。另存含公式或共享工作簿的样本时，还会核对图表和工作簿原始字节。

## 桌面排版对照

`ai` 门禁检查汇总和明细分页的容量、孤行、格式迁移和图表标签碰撞。`doc_layout` 门禁检查嵌套表格按合并行组换页以及导出视图与源文档隔离。运行门禁后，`python -I tests/verify_doc_pdf.py` 逐页检查 PDF 中可选择的文字、行序和边界。

以下桌面测试在独立的 Windows 桌面中运行，使用 1920 × 1182、150% 缩放，依赖 pywin32、Pillow 和 PyMuPDF。每次指定新目录。去掉 `--office` 可跳过本机 Microsoft Office 对照。

```powershell
python -I -X utf8 tests/verify_wide_reports.py build/ZanOffice.exe build/verify/wide --office
python -I -X utf8 tests/verify_word_nested.py build/ZanOffice.exe build/verify/nested --office
python -I -X utf8 tests/verify_word_nested_stress.py build/ZanOffice.exe build/verify/nested-stress --office
python -I -X utf8 tests/verify_dense_charts.py build/ZanOffice.exe build/verify/dense
python -I -X utf8 tests/verify_chart_frames.py build/ZanOffice.exe build/verify/chart-frames --office
python -I -X utf8 tests/verify_word_inline.py build/ZanOffice.exe build/verify/inline --office
```

`verify_word_baselines.py` 用微软雅黑、宋体、等线、Calibri、Arial 各两档字号，比较单倍、1.3 倍、双倍、固定值和最小值行距。Word 和桌面程序分别导出同一份 50 页文件，按文字原点计算首行基线和行进距，允许偏差小于 0.25 磅。另造一份四页短纸文档，页眉和页脚分别距纸边 21 和 27 磅，首页左对齐、偶数页右对齐、普通奇数页居中。按关系 ID 取样式并保留一个未引用的页脚，验证三种字号、正文坐标、页码顺序，位置和字号误差均须小于 0.25 磅。150% DPI 的真实编辑器首屏与导出 PDF 页眉和页脚墨迹四边误差不得超过 2 像素。已纳入 `verify_office_desktop.py --office`。

`verify_word_inline.py` 用两份相同来源的 DOCX 对照固定行距、制表位与单栏超宽行内图。14 个图框和 6 个图框的样本均须只占一页。检查 PDF 可选文字和实际裁切像素，另测 150% DPI 下编辑器的可见图高。Word 对同一段中连续超高图片有时允许后图覆盖前图，桌面端按行裁切。单元格样本核对顶端、居中、底端对齐的 12 个图框与 17 个词，按 PDF 原始文字顺序检查图注，并比较绝对坐标。另在兼容模式 14 和 15 下各测七个表格，覆盖正负缩进、居中、靠右及忽略不适用的缩进。与同一文档的 Word 导出对照，文字水平起点误差须小于 0.15 磅。两种兼容模式再分别检查 45 个文字起点和 12 个图框的横坐标，覆盖表级左右不等、单格只覆盖一侧、显式零值和居中、靠右的段落。文字和图片误差分别须小于 0.25 和 0.1 磅。`doc_layout` 和 `verify_doc_pdf.py` 还核对同一 run 内的制表符、光标往返、三行表格图片和图注。

`verify_word_inline.py` 核对七个内嵌图框、图注和 12 行图文混排。窄版样本把 15 张图分到四页，逐页图数须为 5、5、5、0。末尾两个 run 组成的一个单词应完整留在第四页。另测两页中文图文混排和 48 字母连续长词的 33、15 字母断行。跨格式样本将同一长词分成 12、16、20 个字母的三段，依次改变颜色、粗斜体和中间一段的字号。三页图数须为 4、4、1，前两个长词按 33、15 断行，混合字号按 26、22 断行。在 150% DPI 下核对前两个长词在编辑器中的行末墨迹与基线。表格样本在 148 磅正文宽度内比较无缩进、悬挂 1 磅和首行缩进 2 磅，图片后首行须分别容纳 33、32、33 个字母。图框四边和文字起点相对 Word 的误差分别须小于 0.1 和 0.25 磅。`--office` 让 Word 打开同一份 DOCX 导出参考 PDF，核对四边、图文相对顺序、基线和字距。`verify_report_columns.py --office` 比较五份报表首页的图框和表头最上沿，允许误差小于 1 磅。来源、主标题、汇总标题、表头、行名和金额的文字基线误差须小于 0.5 磅。五份报表共 46 页，逐页检查页码、总页数和页脚，横坐标误差小于 0.5 磅，基线误差小于 0.25 磅，字号误差小于 0.1 磅。`doc_layout` 另测两档缩放、单元格多图折行、正文和单元格图文同排、左右缩进、自动换页和光标。窄表格在三行图文后放置图注，正文中三对图文按 2、1 分页，纯图片段落按 2、2、1 分页。`verify_doc_pdf.py` 核对矢量打印与文件导出逐页像素、图片坐标、可选文字和正文总页数字段。

`smoke_report_designer.py` 在 150% 缩放下检查 `Zan.Gui.Charts` 折线和两轴标签的可见像素，覆盖工作表与多维表格入口。`smoke_office_reports.py` 从销售数据重新生成文档，检查演示 PDF 保留可选的数值轴、图例和四个金额，逐项核对金额位于对应柱体上方。`verify_report_columns.py` 同时核对 DOCX 原生系列与预览使用报表主题色 `0D766E`。`doc_layout` 检查投影时保留备注、图层顺序和未投影图表，不改动可编辑的原始图表，并核对工作表单轴图和次轴分流。

`verify_chart_frames.py --office` 还用 Excel 生成两份 30 天的工作表。前 24 天相同，最后 6 天一份全正，一份全负。逐列扫描桌面和 Excel 的柱形轮廓，均须有 30 根柱，正负方向和零点一致，以末柱高度为基准的比例误差小于 0.015。`doc_layout` 另测整列引用、偏移起点、稀疏区间和第 24 项之后的极值。图表锚定在数据右侧的空白列时，自动打印须绘制图表，手工指定只打印数据区域时须排除图表。

`verify_chart_frames.py` 还会将同一份演示从桌面导出 PDF。组合图的三个矢量标记需保留尺寸与稀疏点位置，柱形图需保留四项颜色、两位小数的金额轴和 75% / 225% 间距。检查矢量路径与可选文字，排除整图位图替代。

`verify_chart_frames.py` 用四种颜色检查饼图的五种图例位置、隐藏类别、长图例换行与扇区间距。按像素复核占圆面积、扇区比例和中线颜色，覆盖从十二点起画及 315 度跨零点。另用占全圆 1/800 的首项隐藏图例，检查演示截图和文字 PDF 中 0.45 度扇区的实际着色像素。`--office` 检查 Word 和 PowerPoint 中的扇区填充和隐藏图例项。

`verify_chart_frames.py` 分别读取演示桌面截图与文字 PDF 中的图表，核对折线缺失点、逐点配色、隐藏标记、一个柱形系列与两条折线的位置。另在 180 磅高的演示图框内，核对左、右、右上三种侧栏都将 10 个可见图例分成两列，保留隐藏项索引，并与 44 根矢量柱分离。按填充颜色分别定位绘图区和图例，检查上、下、左、右、右上五种位置，以及系列图例不会带上逐点覆盖。另用同一个组合图逐行扫描 12 磅方形、16 磅菱形和 10 磅三角形的填充轮廓，核对屏幕缩放和逐点覆盖，`--office` 还会与 Word 和 PowerPoint 的矢量图元比较直径，误差不超过 3 像素。`ai` 门禁另测反向线段和大标记对标签的避让。按像素判断四根柱子的颜色顺序，由中心距和柱宽反算 75% 和 225% 两档间距。`--office` 额外核对 Word 和 PowerPoint 参考 PDF 的柱形颜色和金额刻度。`verify_report_columns.py` 也检查窄纸图框两轴采样比例、单系列图例和柱形间的留白。`doc_layout` 另验收一个图表关系被多个尺寸的图框引用时，编辑、撤销、重做会更新全部预览。

`verify_chart_frames.py --office` 还检查单系列按点着色的柱形图。分别在 DOCX 和 PPTX 中核对四个分类与金额组合标签、两处逐点覆盖、隐藏第二个分类后的三个图例色块，以及标签与网格线的避让。

运行完整的桌面排版回归时可使用下列命令。默认串行，`--jobs 6` 最多并行六组。启用 `--office` 会在测试副本中调用 Word、PowerPoint 和 Excel，最后单独复核嵌入工作簿编辑。脚本保存 `desktop.json`，其中包括实际测试的 EXE 的 SHA-256 和各组退出码。第二条命令还需要先运行 `doc_layout` 门禁生成对照文件。

```powershell
python -I -X utf8 tests/verify_office_desktop.py build/ZanOffice.exe build/verify/desktop --office --jobs 6
python -I -X utf8 tests/verify_doc_pdf.py --desktop-dir build/verify/desktop/desktop-pdf
```

`verify_word_inline.py --office` 还对照未设置兼容模式和兼容模式 15 的八份样本，覆盖中文“普通表格”、无边距的自定义默认表样式、默认缩进与表格直接缩进的优先级。`report_layout` 独立验证 PPT 表格顶端、居中和底端对齐在新建、修改和同页另一张表透传时的保存与重开，另检查四种报表主题刷新后保留手工底纹。桌面套件中的 `verify_report_templates.py` 验证商务蓝模板跨进程载入、重映射和折线颜色。

单独运行以下专项，从同一工作簿切换四种主题，刷新后生成八份 DOCX 和 PPTX。脚本检查设计器预览、标题与封面、四根柱的颜色与高度、表头与合计底纹，以及每份 PDF 的十个金额是否相交。另在同一张 PPT 表格里混用顶端、居中、底端与缺省对齐，保持 `bodyPr` 居中，核对排版服从 `tcPr`。加 `--office` 后用原生 Word 和 PowerPoint 打开同一批文档导出 PDF，金额文字框下沿的最大偏差须分别小于 1 磅和 0.4 磅。

```powershell
python -I -X utf8 tests/verify_report_themes.py build/ZanOffice.exe build/verify/report-themes --office
python -I -X utf8 tests/verify_ppt_table_metrics.py build/ZanOffice.exe build/verify/table-metrics --office
```

`verify_ppt_table_metrics.py` 从 `examples/Office-sales.pptx` 的第三页生成 14 份文稿，覆盖 8 种字体、9 至 28 磅字号、三种垂直对齐、单行及双行、固定行距和百分比行距。两份混排样本在同一行内将 9 磅与 16、18 或 20 磅的文字组合，分别用微软雅黑、宋体与 Calibri 交替排在前后。检查文字出现次数、基线顺序、居中位置及换行步长。加 `--office` 后逐项对比同一文件在 PowerPoint 与 Zan 的 306 处文字基线，最大偏差须小于 0.4 磅。另在 150% DPI 下选中第三页，核对单行、双行和混排样本共 72 个单元格的编辑器文字上下边界，允许 2 像素偏差。

加 `--office` 后，`verify_ppt_table_metrics.py` 还比较 14 磅 Calibri 的左对齐、居中和右对齐。以首行零字距为参照，核对 1 至 5 磅字距下 15 个单元格的文字左右边缘与 PowerPoint 相差不超过 2 像素。`report_layout` 用三个不能同时放在两行内的英文单词验证断行，另用中文验证字距按码点计算。

`doc_layout` 正反顺序交替测量正体和斜体，核对字宽、升部和行高缓存，并检查表样式继承、条件边距、行高均分。`verify_word_inline.py` 另用 20 份 DOCX 核对祖先缩进、子样式覆盖、显式零值、四边内边距、首尾行列开关、四角规则、带状样式和单格直接格式。再用八份单行、单列和单格表格核对首尾行列、四角条件同时命中时的边距优先级。另有八份双列表格在首行、中间行、末行或每一行使用跨整行的 `w:gridSpan`，逐行核对合并格及相邻普通格的图片和文字位置。编辑器的底纹与图片边界相对 Zan PDF 的偏差不超过 2 像素。加 `--office` 后逐项对比 Word 的文字和图片位置，水平与垂直偏差须分别小于 0.25 和 0.4 磅。

`report_layout` 分别删除首张、中间和末张汇总表的全部分类并连续刷新两次。`verify_report_reflow.py` 复核剩余表格的列宽、右边距、表头底纹、合计格式和每页金额，检查重复刷新后正文 XML 保持一致。普通和分组明细各测首张、中间和末张整页删除。核对保留页的单元格右边距、表头底纹、分组续标、小计及连续两次刷新的正文 XML，检查每页文字有无重叠。加 `--office` 后核对六份明细报表中 334 个金额的页码、横坐标和基线，位置偏差须小于 0.25 磅。

`verify_report_columns.py --office` 还检查新建柱形图显式关闭负值反色。全负数样本中，Zan 预览与 Word 的两根柱子均应使用主题色，柱顶对齐，第二根向下延伸更远。`verify_chart_frames.py --office` 继续按原文档的系列及数据点设置检查缺省反色和显式开关。

`report_layout` 在普通和分组明细中交换同分类的记录，再执行撤销、重做和来源换序，复核行高、底纹、字符样式与新金额是否各自跟随正确的记录。运行 `report_layout` 后，以下命令会比较第二次刷新生成的文档 XML，核对四份报表的逐页金额、表头、小计和明细文字是否相交，并采集打印预览。省略 `--office` 时只检查 Zan 的输出。使用新的输出目录。

```powershell
python -I -X utf8 tests/verify_report_refresh.py build/ZanOffice.exe build/verify/report-refresh --office
python -I -X utf8 tests/verify_report_reflow.py build/ZanOffice.exe build/verify/report-reflow --office
python -I -X utf8 tests/verify_report_columns.py build/ZanOffice.exe build/verify/report-columns --office
```

`report_layout` 在普通和分组明细中各删除再插入一行、移行并改写金额，验证同一分类仅缺一个来源 ID 时格式随记录恢复。另测有两行无法区分时不自动迁移。`verify_report_reflow.py --office` 逐项核对 38 条明细，并在 Zan 与 Word 的实际 PDF 中检查高亮位于刷新后的金额 1.00。

`report_layout` 把明细首列调至 480 缇，连续刷新两次后检查续页列宽、换行高度、金额和第 18 条记录的底纹。`verify_report_reflow.py --office` 复核 38 条明细在普通报表和分组报表中的顺序、金额、表头、小计、页码及文字重叠，与 Word 导出同一份文件的结果比较。

`verify_report_reflow.py` 对照连续两次刷新的正文及批注 XML，检查手工移行后的 13 处底纹和高度、两条批注锚点、分组续页的独立配色，以及 10 张 PPT 的边界、尺寸、金额和标题与表格文字间距。平铺与分组刷新均检查重新创建并移动的明细行，核对 DOCX 和导出 PDF 的单格右边距 21 磅、相邻行继承表级右边距 13 磅。另生成九行纵向合并子表，检查双行标签、三页各三条记录、表后两段文字和未引用的页脚不显示。加 `--office` 时比较 Word 和 Zan 的 13 个文字位置，纵向偏差须小于 2 磅。

`verify_report_columns.py` 复核 `report_layout` 生成的五份窄纸报表。用 27 行、四项正负金额独立计算各组汇总、加权平均、小计和明细，检查图表缓存、工作簿 B2 与 B3、连续刷新后的 XML、逐页列宽及渲染后的金额边界。版心宽 6100 twip 时每组两项，4000 twip 时每组一项。两组手工调宽样本另检查目标行底纹。加 `--office` 后在 Word 中打开相同文件并逐页复核 PDF。`report_layout` 同时检查精确容纳、差 1 twip 无解、单页错误列宽不影响其他页，以及 Word 的分列和图表标签策略不改变 PPT 数据。

宽表覆盖 12 类、120 条记录和 4 个正负指标，检查表头、每项金额、汇总和明细行序。子表覆盖不同上下边距、纵向合并、编辑器、预览、另存及 PDF。两页样本检查 36 行按 22、14 分页。三页样本左格内有两张表和分隔段落，右格提前结束，检查首列每页 20、20、16 行，次列 16、10、0 行。每页都有外层表头。核对全部 82 行和 41 个合并标签的位置及文字相交情况。加 `--office` 后用 Word 分别重开原件及另存件，对照 135 处文字的纵向位置。独立长表测试 `verify_word_nested_stress.py` 将 12 个父行连续排版，核对 35 页中 984 行、492 个合并标签及 60 段附文的出现次数、位置和相交情况。启用 Word 后再逐页比较 1607 个文字块。两页、三页和长表均按 PDF 原始提取顺序核对页号、文字、横坐标和基线，不按坐标重排。横向偏差须小于 0.15 磅，基线偏差须小于 0.25 磅。三级表另测缺省、14、15 三种兼容模式下是否声明缩进，覆盖零边距、缺省边距、各层不同留白和连续五组表后的累计偏移。合并格的短标签可跨页，续格不重印标签。`doc_layout` 另检查居中标签整组换页。密集图表对比显隐数值标签的像素差，几何避让另由 `ai` 门禁检查。

## 语料再生

`tests/baseline/` 下的语料是**提交进仓的二进制**，闸门不需要外部程序即可跑，
也不需要装 Office。再生只有一条路：

- **合成层**：`tools/mkcorpus/mkcorpus.zan` 手工写各部件（不经过本仓 writer，
  保持独立真值），任何机器都能再生：

  ```bash
  ../zan-lang/build/zanc.exe tools/mkcorpus/mkcorpus.zan --auto-stdlib --pkg-dir ../zan-lang/packages -o build/mkcorpus.exe
  build/mkcorpus.exe docx tests/baseline/docx/com_synth_v1/src.docx
  build/mkcorpus.exe pptx tests/baseline/pptx/ppt_synth_v1/src.pptx \
      tests/baseline/pptx/ppt_synth_v1/provenance.md
  build/mkcorpus.exe xlsx tests/baseline/xlsx/xlsx_semantic_v1/src.xlsx \
      tests/baseline/xlsx/xlsx_semantic_v1/provenance.md
  ```

  合成语料是**部件级真值**（照 OOXML 结构手写），因此它同时是"写侧实现写错
  了"的对照物——闸门不是拿本仓的写侧产物给自己判分。

> 曾经存在的 `tools/gen_corpus_docx.ps1`（Word COM 生成真 Office 语料）已删除：
> 它在本机自动化会话里会挂在模态对话框上并留下僵尸 WINWORD 进程，而语料
> 本身已经入库、闸门不需要它。**不把 Office 当判据**是本目录的第一条硬规矩。
