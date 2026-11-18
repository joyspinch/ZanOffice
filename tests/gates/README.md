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
| `docx_gate.zan` | docx 保真透传（部件字节保真/内容不丢/关系闭合/内容类型覆盖/未建模元素留存）+ 模型往返一致性 |
| `pptx_gate.zan` | pptx 保真透传（同上五条）+ 模型往返一致性 + **编辑流**（删页/加页后保存） |
| `xlsx_gate.zan` | xlsx 基准语料读侧 + roundtrip 事实一致（对照 `tests/baseline/xlsx/*/golden.facts`；含共享公式偏移、theme 色+tint、图案/渐变填充降级语义） |

## 编译与运行

```bash
# docx 闸门
D:/project/zan-lang/build/zanc.exe $(find packages/Zan.Office.Core/src packages/Zan.Docx/src \
    .zan-packages/Zan.IO/src .zan-packages/Zan.Xml/src -name "*.zan") \
    tests/gates/docx_gate.zan --auto-stdlib --no-packages -o build/docx_gate.exe

build/docx_gate.exe passthrough tests/baseline/docx/com_synth_v1/src.docx build/rt.docx
build/docx_gate.exe roundtrip  tests/fixtures/docx/t1_plain.docx

# pptx 闸门
D:/project/zan-lang/build/zanc.exe $(find packages/Zan.Office.Core/src packages/Zan.Pptx/src \
    .zan-packages/Zan.IO/src .zan-packages/Zan.Xml/src -name "*.zan") \
    tests/gates/pptx_gate.zan --auto-stdlib --no-packages -o build/pptx_gate.exe

build/pptx_gate.exe passthrough tests/baseline/pptx/ppt_synth_v1/src.pptx build/rt.pptx
build/pptx_gate.exe roundtrip   tests/baseline/pptx/ppt_synth_v1/src.pptx
build/pptx_gate.exe edit        tests/baseline/pptx/ppt_synth_v1/src.pptx build/rt_edit.pptx
```

> `--no-packages` + 显式枚举 `.zan-packages` 源：编译器自动发现会把 SDK 里其它
> 包一起拉进来，SDK 在途改动一旦破损就会连累本仓构建（见 TASKS.md 的构建环境条目）。

## 语料再生

`tests/baseline/` 下的语料是**提交进仓的二进制**，闸门不需要外部程序即可跑，
也不需要装 Office。再生只有一条路：

- **合成层**：`tools/mkcorpus/mkcorpus.zan` 手工写各部件（不经过本仓 writer，
  保持独立真值），任何机器都能再生：

  ```bash
  D:/project/zan-lang/build/zanc.exe $(find .zan-packages/Zan.IO/src .zan-packages/Zan.Xml/src \
      -name "*.zan") tools/mkcorpus/mkcorpus.zan --auto-stdlib --no-packages -o build/mkcorpus.exe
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
