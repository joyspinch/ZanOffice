# Zan.Workflow.UI

Zan Office 第 5 套件「办公工作流（`.zanflow.json`）」的桌面交互壳层：
- 顶部工程工具栏（预设切换 / 自动排版 / 编组 / 适配 / 撤销重做 / 清缓存 / 运行工作流 / 打开保存）
- 左侧可折叠办公节点库（直连 `OfficeWorkflowPresets.BuildCatalog()`，点击即添加到视口中央）
- 中央原生无限画布（`Gui.Component.Workflow.WorkflowCanvas`）
- 右侧节点参数检视器（支持点击行内联编辑参数、复制/删除节点、实时查看执行预览）
- 完整遵循 `OfficeAppShell` 内嵌标签页宿主协议（`embeddedHost` / `hostTop` / `pendingExit` / `pendingTabCmd` / `FilePickerPanel`）。
