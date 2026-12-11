# ASPOSE RUST BIFF8 转换

本地库使用 Windows 优化版报告 475 转换器的冻结源码。对照 CLI 的 SHA-256 为 `48d82caf6348b8c96e2a141a6cb1dbc54f8d4f8fc9c5dd1637c4858bdfa55ac0`。源码清单 `upstream-source.json` 的 SHA-256 为 `65749264f3d31ca1d8e32b254d9399eed0d906f7d90c07efe674ab73ef6ebb9e`。两个优化文件与打包目录的补丁回放逐字节匹配。

RustTools 通过 4-4 的独立试用档调用 `convert_xls_to_xlsx`。宿主负责输入快照、候选读回、VBA 转存、重算和发布。工作区回归通过 RustTools 4-4 的 CLI 与菜单测试覆盖此库，研究项目的独立测试夹具继续留在上游。

转换库固定使用报告 475 的 Calamine 0.37.0 原始读取器，保留该冻结构建的 BIFF 公式引用语义。原始 Cargo 归档 SHA-256 为 `c9ca341b94bc4b29e08970b1a03914fad2dfe177e2ecb67fcd6de9046004aafb`。本地仅为其分配独立的 Cargo 包名，`src/` 保留原字节。

RustTools 根据报告 805 的共享公式证据，在本地共享公式读取适配器中识别 BIFF8 隐藏函数选择器。共享调用按 XLSX 规则写出 `IFERROR`、`_xlfn.DAYS`、`WORKDAY.INTL` 和 `NETWORKDAYS.INTL`。转换器来源清单仍指向 475 的冻结基线。本地适配沿用该基线的共享锚点、成员和缓存读写规则。

报告 806 的本地适配覆盖已核对的普通 `IFERROR`、`IFNA`、`SUMIFS`、`COUNTIFS`、`AGGREGATE`、`TEXTJOIN`、`XLOOKUP` 和传统 `ARRAY` 记录中的 `FILTER`。只对源记录能验证的选择器及实参转换，兼容带旧共享标志而实际存完整 RPN 的普通公式。真正的共享绑定继续校验锚点和成员范围。普通 `XLOOKUP` 保留普通公式类型，`FILTER` 保留数组范围和成员缓存。宿主沿用已有的候选校验、无覆盖发布及自动回退顺序。
