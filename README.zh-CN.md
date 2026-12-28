# FoilCast

[English](README.md) · [Українська](README.uk.md) · **简体中文**

> 本中文说明为草稿，需母语者审校。

FoilCast 将四张表——**库存**、**消耗（领用出库）**、**物料目录**以及（可选）**供应商订单**——整合为一份计划报告：
库存还能用多少天、何时采购什么、哪些供应商付款即将到期。报告在 Windows 本机处理，无需 Excel 或服务器。默认在后台
检查公开的 GitHub 更新；不会上传用户文件或报告。

**适用对象：** 从交货期较长（生产 + 海运/陆运）、分期付款（预付款 / 尾款）的供应商处采购铝箔、薄膜、纸张等材料的
企业中的采购、计划和财务人员。

> **状态：0.1.0 候选版本；尚未在 GitHub 发布。** 使用结果前请与您自己的数据核对。

![报告概览（合成数据）](docs/img/report_zh-CN.png)

## 快速开始

0.1.0 的 Windows 便携 ZIP 尚未发布，因此目前无法下载。现在如需试用 FoilCast，请按下方说明从源代码运行。
发布版本后，可从 GitHub Releases 下载并校验便携 ZIP。

没有自己的数据？`demo/` 文件夹中有**合成**示例（铝箔，CNY 和 EUR），见 `demo/*/README.md`。

从源代码运行（Windows 或 Linux，Python 3.12/3.13）：`pip install -r requirements.txt`，然后 `python run_foilcast.py`
（窗口，需要 PySide6）或 `python run_foilcast.py --cli …`（命令见[英文 README](README.md#quick-start)）。

## 视频教程

- [简体中文: 视频教程](https://www.youtube.com/playlist?list=PLd5uvEow9FqA)
- [English: Video tutorials](https://www.youtube.com/playlist?list=PLYvrPc1MUn4A)
- [Українська: Відеоуроки](https://www.youtube.com/playlist?list=PLM0yZ0wYSu0o)

## 输入数据

支持：XLSX/XLSM/XLS、ODS、CSV/TSV/TXT（自动识别编码和分隔符）、JSON、HTML 表格、Excel XML 2003、粘贴的文本。
单位按明确系数换算为千克；每个自动判断都会列在“问题”工作表中。三种语言的模板：**数据 ▸ 下载模板…** 或
`--template 文件夹 --lang zh-CN --format xlsx`。

最少字段（中性格式，表头 = 字段名；完整列表见 [`docs/SCHEMA.md`](docs/SCHEMA.md)，字段名对照见
[`docs/GLOSSARY.md`](docs/GLOSSARY.md)）：

| 表 | 必填字段 | 常用可选字段 |
|---|---|---|
| `items` — 物料目录 | `item_code` | `name`, `group_path`, `price`, `currency` |
| `stock` — 库存 | `item_code`, `qty` | `unit`, `as_of`, `warehouse`, `last_receipt_date` |
| `consumption` — 消耗 | `item_code`, `date`, `qty` | `name`, `group_path` |
| `orders` — 供应商订单（可选） | `item_code`, `request_date`, `qty_planned`, `total_amount` | `currency`, `supplier`, `adv1_paid_date`, `production_date`, `delivery_date` |

示例（`demo/synthetic_cn_cny/stock.csv`，合成数据）：

    item_code,name,group_path,unit,qty,as_of,warehouse
    SYN-F09,SYNTHETIC aluminium foil 9 µm x 1000 mm,Foil,kg,1850.0,2026-11-30,SYN main warehouse

您的业务系统导出的表头不同？使用一次 **数据 ▸ 导入向导…**，它会保存一个输入配置
（[`docs/PROFILES.md`](docs/PROFILES.md)、[`docs/IMPORT.md`](docs/IMPORT.md)）。

## 报告内容

概览（今天要做什么）、按物料组汇总、付款计划和付款清单、财务付款表、采购预测（季节性、趋势、安全库存）、价格、
与上次报告相比的变化、问题（附单元格链接）、处理条件。付款分期、币种、路线、交货期、可选的中间商加价以及材料都是
**配置（profile）**，而非代码（[`docs/BUSINESS.md`](docs/BUSINESS.md)）：示例 `example_cn_cny_sea`（中国，海运，CNY）
和 `example_eu_eur`（欧洲供应商，EUR）。

## 文档

[`docs/README.md`](docs/README.md)——目录：使用指南（[`docs/USER_GUIDE.zh-CN.md`](docs/USER_GUIDE.zh-CN.md)）、数据模型、
配置示例、模板、添加语言、创建配置、更新与安全。

## 常见问题

**需要 Excel 吗？** 不需要。`.xlsx` 可用 Excel 或 LibreOffice 打开，`.html` 可用任意浏览器打开。
**会发送数据吗？** 不会上传用户文件或报告。默认会在后台不使用令牌检查 GitHub 发布信息，也可在设置中关闭
（`docs/UPDATES.md`）。
**汇率？** 在设置中手动输入，不会下载任何内容。不同币种的金额不会被静默相加。
**提示“输入文件日期不一致”？** 文件是在不同日期导出的，请按同一日期重新导出。
**只能用于铝箔吗？** 不是——任何材料均可，在配置中设置单位和名称（`business.materials`）。
**Linux / macOS？** 引擎、命令行和测试可以运行；窗口和便携版面向 Windows。

## 已知限制

- CI 会构建 Windows 便携包并检查其结构和控制台版本，但尚未由人工在 Windows 上测试。GUI 自动测试仅在 Linux offscreen 环境运行；
  Windows GUI 行为尚未验证。
- 未测试 WPS Office。在 LibreOffice 中，折叠批次行的物料合计在展开前可能偏小。
- 中文文本为草稿，等待母语者审校（`tools/zh_review.py`）。
- 使用中性配置时，报告中部分技术列标题（如 `days_since_receipt`）显示为字段名。
- “概览”中的“在途”卡片总是列出海运 / 中转 / 欧洲阶段，即使路线没有中转。
- 扩展订单工作簿（集装箱）仅有乌克兰语版本；CSV/JSON 订单只包含批次数据。
- 更新默认在后台检查；安装必须通过受信任的 Ed25519 签名验证、SHA-256 校验并经用户确认。网络或发布版本不可用时，
  程序不会提示“版本已是最新”（`docs/UPDATES.md`）。

## 校验下载

已发布的签名版本包含 `SHA256SUMS` 和 `SHA256SUMS.sig`（Ed25519）：Windows 上用 `certutil -hashfile 文件 SHA256`，
其他系统用 `sha256sum -c SHA256SUMS`；签名用 `python tools/verify_release.py --dir <文件夹>` 校验。


## 支持

错误与建议请提交 Issues，问题请在 Discussions 中提出；不承诺响应时间；可用乌克兰语或英语，中文来信用英语回复 — 见 [`SUPPORT.md`](SUPPORT.md)。（中文草稿，需母语者审校）

## 许可证

Apache License 2.0（`LICENSE`、`NOTICE`）。第三方组件：`THIRD_PARTY_LICENSES.md`。
