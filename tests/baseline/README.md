# 保真度基准库（tests/baseline/）

保真度是基准库通过率的收敛过程（PLAN §3）：每次引擎/格式层改动后跑差分，
分数只允许单调上升；回归必查。

## 目录约定

```
tests/baseline/<格式>/<用例>/
  src.xlsx        原始文件（Office/WPS 真实产出或 XML 级合成——不经过本仓库 writer，
                  保持独立真值）
  golden.facts    基准语义指纹（tools/baseline_fp 生成，评审后冻结）
  provenance.md   来源说明（生成方式、Office/WPS 版本、日期、覆盖特征）
```

## 工具

| 工具 | 用途 |
|---|---|
| `tools/baseline_fp/fp.zan` | `fp <file> [out]` 提取语义指纹（facts）；`--roundtrip` 模式验证写侧保真 |
| `tools/baseline_diff/diff.zan` | `diff <golden> <current> [report.md]` 分类 Dice 评分（cell 50%/f 15%/style 15%/merge 10%/colw 5%/rowh 5%），100% = PASS |

facts 行格式见 fp.zan 头注释（cell/f/merge/colw/rowh/style/sheet 七类，文本值
JSON 式转义，键全部排序——确定性输出，golden 可 diff 复核）。

## 例行验证（每次引擎改动后）

```bash
# 对全部用例：读→指纹 vs golden 差分（读侧保真）
build/fp.exe tests/baseline/xlsx/<case>/src.xlsx /tmp/cur.facts
build/bdiff.exe tests/baseline/xlsx/<case>/golden.facts /tmp/cur.facts report.md

# 写侧保真（roundtrip 模式 + 与 golden 差分）
build/fp.exe --roundtrip tests/baseline/xlsx/<case>/src.xlsx /tmp/rt.facts
build/bdiff.exe tests/baseline/xlsx/<case>/golden.facts /tmp/rt.facts report.md
```

## 保真度等级对应

- 本目录当前度量 **T1（数据层）+ T2 部分（样式/合并/公式语义）**。
- 视觉级 diff（渲染像素/布局对比，T2 完整口径）在 M1 编辑器落地后接入：
  语料目录预留 `render/` 槽位（Office/WPS 基准渲染图 + 本产品渲染图 + 像素 diff 报告）。
