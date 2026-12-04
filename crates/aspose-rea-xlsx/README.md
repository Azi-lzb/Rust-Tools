# ASPOSE RUST XLSX 编辑

本地源码来自报告 597 的 Windows 默认 Release 冻结候选。上游源码清单保存在 `upstream-source.json`，其 SHA-256 为 `bc1f0ebe9e8e2adfb18c5364c8c0ddb4af9ba2c30dfc3b2e847303c5858d7069`。

跨工作簿公式导入同步自 REA 的 `worker-crate-extensions-001/candidate-002` 冻结增量。增量快照清单保存在 `upstream-extension-source.json`，SHA-256 为 `1c37e126511e00f216e6bec0a83a66c48e1f445a53de4a2271704a5571bd1377`。

本项目收录 XLSX 编辑所需源码，省略独立 CLI、BIFF 转换和可选计算后端。直接调用与上游 stdio 共用编辑事务和回执实现。构建依赖由 RustTools workspace 提供。
