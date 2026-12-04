# ASPOSE RUST BIFF8 转换

本地库使用 Windows 优化版报告 475 转换器的冻结源码。对照 CLI 的 SHA-256 为 `48d82caf6348b8c96e2a141a6cb1dbc54f8d4f8fc9c5dd1637c4858bdfa55ac0`。源码清单 `upstream-source.json` 的 SHA-256 为 `65749264f3d31ca1d8e32b254d9399eed0d906f7d90c07efe674ab73ef6ebb9e`。两个优化文件与打包目录的补丁回放逐字节匹配。

RustTools 通过 4-4 的独立试用档调用 `convert_xls_to_xlsx`。宿主负责输入快照、候选读回、VBA 转存、重算和发布。工作区回归通过 RustTools 4-4 的 CLI 与菜单测试覆盖此库，研究项目的独立测试夹具继续留在上游。

转换库固定使用报告 475 的 Calamine 0.37.0 原始读取器，保留该冻结构建的 BIFF 公式引用语义。原始 Cargo 归档 SHA-256 为 `c9ca341b94bc4b29e08970b1a03914fad2dfe177e2ecb67fcd6de9046004aafb`。本地仅为其分配独立的 Cargo 包名，`src/` 保留原字节。
