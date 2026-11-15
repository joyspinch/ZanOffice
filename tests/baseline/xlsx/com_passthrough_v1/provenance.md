# com_passthrough_v1 — 未建模部件 pass-through 语料

## 来源

Excel COM 生成（Windows + Microsoft Excel），非手工拼装。文件名 `src.xlsx` 为**原样文件**
（打开→另存为产物，含 COM 写入的全部组件）。

## 文件内含的未建模部件（W10a pass-through 的验证靶）

| 部件 | 大小 | 说明 |
|---|---|---|
| `xl/charts/chart1.xml` | 3350 | 图表定义（引擎未建模图表） |
| `xl/drawings/drawing1.xml` | 2386 | 绘图层 |
| `xl/drawings/_rels/drawing1.xml.rels` | 428 | 绘图层关系（指向图片与图表） |
| `xl/media/image1.png` | 316 | 内嵌图片 |
| `xl/comments1.xml` | 620 | 单元格批注 |
| `xl/drawings/vmlDrawing1.vml` | 1168 | 批注/控件的 VML 形状 |
| `xl/printerSettings/printerSettings1.bin` | 1364 | 打印机设置（二进制） |
| `xl/tables/table1.xml` | 896 | 表（ListObject）定义 |
| `xl/theme/theme1.xml` | 8397 | 主题（含主题色板） |
| `xl/calcChain.xml` | 203 | 计算链 |

建模部件：`xl/workbook.xml`、`xl/worksheets/sheet1.xml`、`sheet2.xml`、`xl/styles.xml`、
`xl/sharedStrings.xml`、`[Content_Types].xml`、`_rels/.rels`、`xl/_rels/workbook.xml.rels`、
`xl/worksheets/_rels/sheet1.xml.rels`、`docProps/app.xml`、`docProps/core.xml`。

> 表格/绘图/批注/VML 这几类在引擎侧**无模型**，读侧只记原文，写侧靠 pass-through 原样回写。

## 验证记录

**编排会话复核（2026-11-16，可复跑）**

```
fp roundtrip: 38 PASS / 0 FAIL      # 含本语料
```

即：读入 → XlsxWriter 透传回写 → 再读入，事实级与本语料 `golden.facts` 全等。

> `golden.facts` 由 `fp.exe <src.xlsx>` 直接生成（W10a 修复了 `styles.xml` 字体
> `val`/`v` 属性读取口径后重生成过一次）。往返比较对象为**源文件读入事实**，
> 因此该闸门同时覆盖"建模部件重写正确"与"未建模部件透传未破坏包结构"。

**W10a 执行方报告（证据目录已被工作区清理，无法复跑）**

- Excel COM 重开矩阵 **37/37 PASS，无修复提示**：ChartObjects / FormatConditions /
  Validation / Comment / Hyperlinks / Shapes / ListObjects / PageSetup 逐项比对相等，
  单元格值与公式一致。
- 部件级字节保真：17 个透传部件往返后字节全等，0 缺失 / 0 差异。

> 诚实边界：上述两项的执行证据位于 `_scratch/w10a/`，该目录在 2026-11-16 00:00
> 被整体清理（`_scratch/` 与 `build/` 同时为空，均不入库、不可恢复）。
> 因此本语料的**当前可复跑证据**只有上面的 fp 38/38；COM 矩阵需在具备 Excel 的
> 机器上按 `provenance` 描述重跑后补记。

## 已知边界（见 packages/Zan.Xlsx/docs/API.md pass-through 契约节）

- 结构级编辑（插删行列）会使工作表 XML 的未知元素拼接点偏移，需重新对齐。
- `calcChain.xml` 透传原样保留；编辑后由 Excel 自行重算，本引擎不重建计算链。
- 主题色仍降级为 None（reader 未建模主题色板），但主题 XML 本身原样透传，
  重新打开时 Excel 仍能正确着色。
