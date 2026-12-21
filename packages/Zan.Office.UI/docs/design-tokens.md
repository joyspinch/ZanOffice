# Zan.Office.UI 设计令牌契约（W9b 输入）

> 状态：W9b 视觉设计波的设计契约。实现落 `src/Office.UI/Platform/UiTheme.zan`（static 常量类，零 Gui 依赖：
> 纯 Argb/Metric 常量，Gui 层消费）。三窗共用一套令牌，只有 `Accent` 按应用切换。
> 观感基准：Office 365 浅色（ribbon 式）+ Excel/Word/PowerPoint 三强调色。
> 画布能力已核实：FillRect / FillRoundRect（含逐角）/ FillVGrad / FillCircle / FillRadial /
> FillSector / DrawImage / PushClip / DrawText(Bold/Centered/Rot) / MeasureText / FontHeight。
> 阴影用「多层半透明圆角矩形叠边」近似（alpha 填充可用），不依赖真阴影原语。

## 1. 颜色（浅色主题，ARGB）

| 令牌 | 值 | 用途 |
|---|---|---|
| `Surface` | `0xFFFFFFFF` | ribbon 主体 / 对话框 / 文档页 |
| `SurfaceAlt` | `0xFFF3F3F3` | tab 条底 / 状态栏 / 标题区 |
| `Pasteboard` | `0xFFE6E6E6` | 文档页外围衬底 |
| `Border` | `0xFFD8D8D8` | 面板/控件 1px 边框 |
| `BorderStrong` | `0xFFC6C6C6` | 分隔线、对话框边 |
| `TextPrimary` | `0xFF262626` | 主文字 |
| `TextSecondary` | `0xFF666666` | 辅助文字/分组标签 |
| `TextDisabled` | `0xFFA6A6A6` | 禁用态 |
| `Hover` | `0xFFE9E9E9` | 按钮/菜单 hover 底 |
| `HoverAlt` | `0xFFEAF1F8` | 菜单项 hover（偏蓝） |
| `Pressed` | `0xFFD6D6D6` | 按钮按下底 |
| `AccentExcel` | `0xFF217346` | 表格强调（选区/活动格/选中 tab 下划线） |
| `AccentWord` | `0xFF2B579A` | 文字强调 |
| `AccentPpt` | `0xFFD24726` | 演示强调 |
| `AccentTint` | accent 12% alpha 叠加 | 选区填充 / tab 悬停 |
| `GridLine` | `0xFFD6DCE4` | 网格线 |
| `HeaderBg` | `0xFFF5F5F5` | 行列表头底 |
| `HeaderText` | `0xFF595959` | 表头文字 |
| `HeaderBorder` | `0xFFC9C9C9` | 表头边线 |
| `SelectionFill` | accent @ 0x14 | 选区底色 |
| `FreezeLine` | `0xFF8A8A8A` | 冻结分割线（2px） |
| `ScrollTrack` | `0xFFF0F0F0` | 滚动条轨道 |
| `ScrollThumb` | `0xFFC1C1C1` | 滚动条滑块（hover `0xFFA8A8A8`） |

## 2. 字体与字号

- UI 字体：`Microsoft YaHei UI`（缺省回退 `Segoe UI`）——Canvas 目前按像素字号取系统字体，
  实现时以实测度量为准（M0-5 契约），字号表：
  - `FontUi = 12`（菜单/tab/按钮/状态栏）
  - `FontCaption = 11`（分组标签/快捷键提示）
  - `FontBody = 13`（对话框正文/输入框）
  - `FontTitle = 16`（对话框标题）
- 网格单元格字体：沿用工作簿默认字体口径（W3 已实现，不动），行高/列宽单位继续 Core 冻结口径。

## 3. 度量（4px 栅格）

| 令牌 | 值 |
|---|---|
| `Unit` | 4 |
| `TabStripH` | 30（ribbon 选项卡条高） |
| `RibbonBodyH` | 88（分组按钮区高；大按钮 64，小按钮 3×22 堆叠） |
| `RibbonLargeBtn` | 64×56（图标 32 + 标签 12） |
| `RibbonSmallBtn` | 22 高（图标 16 + 标签 12，横排） |
| `GroupSep` | 1px `BorderStrong`，左右各 6px 间隙 |
| `StatusBarH` | 22 |
| `MenuBarH` | 24（文件菜单下拉触发条 / 右键菜单行高 24） |
| `DialogHeaderH` | 36 |
| `DialogRadius` | 8（外框）/ 4（按钮/输入） |
| `ButtonPadX` | 8 |
| `GridHeaderW` | 40（行头）/ `GridHeaderH` | 20（列头） |
| `ScrollBarW` | 16 |
| `CellPadX` | 3（文本内边距，GridControl 既有口径校准后统一） |
| `IconSm` | 16 / `IconMd` | 20 / `IconLg` | 32 |

## 4. 组件状态规格

- **Ribbon 按钮**：常态透明；hover `Hover` 圆角 4；pressed `Pressed`；禁用 `TextDisabled` 文字 +
  图标 30% alpha；键盘焦点 1px accent 内描边。禁用大按钮同规格。
- **选项卡**：未选 `SurfaceAlt` 底 + `TextSecondary` 文字；hover `Hover` 底；选中 `Surface` 底 +
  `TextPrimary` + 底部 2px accent 条。文件(F) tab 特殊：底色 accent（白字），点击弹文件菜单。
- **菜单项**：行高 24，左图标槽 16px + 8px 间隙 + 标签 + 右对齐快捷键（`FontCaption`/`TextSecondary`），
  分组间 1px `BorderStrong` + 上下 3px。hover `HoverAlt` 圆角 2。
- **下拉/浮层**：`Surface` 底 + `Border` 1px + 圆角 6 + 叠边阴影（外侧 1px `0x22000000`，
  再外 3px `0x11000000` 渐隐）；菜单浮层无阴影（Office 惯例平贴）。
- **输入框**：`Surface` 底 + `Border` 1；聚焦 `Accent` 1；文字 `FontBody`。
- **对话框**：`Surface` 底 + 8 圆角 + `BorderStrong` 1 + 阴影叠边；标题栏 36 高 `SurfaceAlt` 底，
  标题 `FontTitle` `TextPrimary`，右上关闭按钮 16 图标 hover 红底（`0xFFE81123` 白 ×）。
- **状态栏**：`SurfaceAlt` 底 + `Border` 上边线；左格地址 `TextPrimary`，右统计 `TextSecondary`。
- **滚动条**：轨道 `ScrollTrack` 全圆角；滑块 `ScrollThumb` 圆角 8，最小长 24，hover 加深。
- **网格**：线 `GridLine` 1px；表头 `HeaderBg`/`HeaderText` + 右下边框；选区 `SelectionFill` 覆盖 +
  活动格 2px accent 边 + 填充柄 accent 3px 方块（W6b 已有位）；冻结线 `FreezeLine` 2px。

## 5. 三窗体差异（仅强调色与应用图标）

| 应用 | Accent | 窗口图标 | ribbon 选项卡 |
|---|---|---|---|
| 表格 | `AccentExcel` | icon_app（绿） | 文件/开始/插入/页面布局/公式/数据/审阅/视图 |
| 文字 | `AccentWord` | icon_app（蓝） | 文件/开始/插入/布局/引用/邮件/审阅/视图 |
| 演示 | `AccentPpt` | icon_app（橙） | 文件/开始/插入/设计/切换/动画/放映/审阅/视图 |

> 图标资产：`assets/ui/icons/icon_<name>.png`（64×64 RGBA，DrawImage 缩放到 IconSm/Md/Lg）。
> ribbon 分组按钮：大按钮 = 图标+下标签；小按钮组 = 图标+右标签横排，3 行一列。

## 6. 落地纪律（W9b）

1. 令牌全部为 `UiTheme` 静态常量（零 Gui 依赖，headless 可断言）；Gui 层只读令牌，不写魔法数。
2. 交互/布局语义零变更：W7a/W7b 的 MenuBarModel/ShellCommands 契约不动，只换渲染皮；
   能力映射表（灰显占位）语义不变。
3. 每块皮独立可回滚：先 ribbon 条（替换 MenuBar+ToolBar 渲染），再网格观感，再对话框/状态栏，
   最后菜单浮层图标；每步跑全量探针（109/131/228/154/46/288/65 + 新 W9b 探针）。
4. 图标加载失败 → 回退文字标签（不留白块）。