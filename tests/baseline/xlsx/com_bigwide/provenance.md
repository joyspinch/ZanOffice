com_bigwide

- 来源：Microsoft Office 16 COM 无头生成（_scratch/w6d/gen_com_bigwide.ps1，DisplayAlerts=off）
- 生成日期：2026-11-15
- 独立真值：由 Excel 写出，非本仓库 writer 产物
- 宽表语料（W6d 新增）：静态值/公式/合并/列宽跨越 AA..XFD 列（0 基 26..16383），
  覆盖 A1 列码双射读取面（AA2→26、BA2→52、AAA3→702、XFC1→16382、XFD1→16383）；
  公式 6 条（含公式格位于 AB3/XFD4）；合并 AA5:AB6、XFC6:XFD6；列宽 AA/AB/XFD
- COM 回读定标：r2c27→AA2=70、r2c703→AAA2、r2c16384→XFD2=100（Excel 自身寻址为
  双射 26 进制，与 W6d 修复后读取口径一致）
- golden.facts 提取：W6d 修复后 fp（读取侧双射已修；本轮 36 份既有语料经审计全部
  窄表 ≤Z 列，不受修复影响，证据 _scratch/w6d/audit.facts）
