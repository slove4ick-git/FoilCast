# Financial and logistics glossary (uk / en / zh-CN)

This glossary fixes how the key terms of the supply and payment chain are translated, so that the program and the reports use
one wording everywhere. **The Chinese column is a first draft made by Copilot and must be reviewed by a native speaker** (ideally
someone who works with supplier contracts and customs documents). Edit the translations in `foilcast/locales/strings/*.json` and
`foilcast/locales/*.json`; after a change run `python tools/i18n_extract.py --check` and `python tests/i18n_test.py`.

| Українська | English | 中文 (draft) | Note |
|---|---|---|---|
| аванс | advance (payment) | 预付款 | The first parts of the payment before shipment. "1st part" = 第1笔, "2nd part" = 第2笔. |
| частка авансу | advance share | 预付款比例 | % of the order cost per part (20 / 60 / 20). |
| завершальна оплата | final payment | 尾款 | The last part; when there is no 3rd part, the 2nd is the final one. |
| залишок (оплати) | balance (of the payment) | 余款 / 尾款 | "balance" in the payment sense. In the report the third part is "尾款", an unpaid remainder is "余款". |
| залишок (на складі) | stock (balance in the warehouse) | 库存 | Quantity in the warehouse; **not** the same as the payment balance. |
| баланс (суми / оплати) | balance (amount) | 余额 | The "Баланс" column of the orders file: the unpaid amount. |
| вільний залишок | free stock | 可用库存 | Stock minus reserve. |
| резерв | reserve / reserved quantity | 预留 | |
| списання | consumption / write-off (to production) | 消耗 / 领用投产 | "领用" = issue of material to production. |
| довідник | item reference / item master | 物料主数据 | |
| позиція / код ТМЦ | item / item code | 物料 / 物料编码 | ТМЦ = inventory items (товарно-матеріальні цінності). |
| заявка | order (to the supplier) | 订单 | In the data tables "order" is the whole document line. |
| партія | batch | 批次 | One shipment unit of an order. |
| контейнер | container | 集装箱 | |
| постачальник | supplier | 供应商 | |
| посередник | intermediary | 中间商 | Name kept as in the data (phase 6 makes it configurable). |
| націнка | markup | 加价 | |
| виготовлення | production (manufacturing) | 生产 | |
| доставка | delivery | 运输 / 交货 | "运输" = transport leg, "交货" = delivery date. |
| у дорозі | in transit | 在途 | |
| пливе (морем) | by sea | 海运 | |
| їде Європою | by road across Europe | 欧洲陆运 | |
| склад постачальника | supplier warehouse | 供应商仓库 | |
| порт | port | 港口 | "离港" = departure from the port. |
| відправлення з порту | port departure | 离港 | |
| митниця | customs | 海关 | |
| митний код (УКТЗЕД / HS) | customs (HS) code | 海关编码 (HS) | |
| прихід / прийшло | arrival / arrived | 到货 / 已到货 | |
| прострочено | overdue | 逾期 | |
| до оплати | payable / to be paid | 应付 | |
| переплата | overpayment | 多付 | |
| план оплат | payment plan | 付款计划 | |
| для бухгалтерії | for accounting | 财务付款表 | |
| прогноз закупівель | purchase forecast | 采购预测 | |
| страховий запас | safety stock | 安全库存 | |
| запасу вистачить, днів | days of stock | 可用天数 | |
| горизонт прогнозу | forecast horizon | 预测期 | |
| сезонність / тренд | seasonality / trend | 季节性 / 趋势 | |
| валюта | currency | 币种 | |
| одиниця виміру | unit of measure | 计量单位 | |
| кг / т | kg / t | 公斤 / 吨 | |
| дата звіту | report date | 报告日期 | Defaults to the stock date. |
| залишки на дату | balance as of | 库存截止日期 | |
| попередження / зауваження | remark / warning | 问题 / 警告 | In the report "Problems" = 问题 (sheet), "Remarks" = 问题数 (count). |
| критично / перевірити / інфо | critical / check / info | 严重 / 检查 / 信息 | Colour levels 🔴 🟡 ⚪. |
| шаблон | template | 模板 | |
| профіль | profile | 配置 | The input-format profile. |

## Rules
* Column headers of the user's **input files** (for example the legacy orders workbook) are never translated: they are quoted as they are written in the file.
* Codes of problems (`ZOverpaid`, `NameMismatch`, …) and technical identifiers (`import.decimal`, `settings.json`) are not translated.
* Excel sheet names are at most 31 characters and contain none of `[ ] : * ? / \` (checked by `tests/i18n_test.py`).
