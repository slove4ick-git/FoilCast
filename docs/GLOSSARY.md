# Field name glossary (uk / en / zh-CN)

Generated from `foilcast/locales/fields/*.json` by `tools/gen_glossary.py` — edit the JSON catalogs, not this file.

**Chinese (zh-CN) names are a first draft and need review by a native speaker.** Corrections are welcome as pull requests
to `foilcast/locales/fields/zh_CN.json` (the key set must stay identical in all languages; `python tests/phase4_test.py`
checks it). A column header in a data file may use ANY of the three languages or the canonical field name.

## items — Item reference

| Field | Required | Українська | English | 中文 |
|---|---|---|---|---|
| `item_code` | yes | Код | Item code | 物料编码 |
| `group_path` |  | Група (шлях) | Group (path) | 物料分组(路径) |
| `name` |  | Найменування | Item name | 物料名称 |
| `price` |  | Ціна | Price | 单价 |
| `currency` |  | Валюта | Currency | 币种 |
| `days_since_receipt` |  | Днів з останнього приходу | Days since last receipt | 距上次入库天数 |
| `days_since_move` |  | Днів з останнього руху | Days since last movement | 距上次异动天数 |

## stock — Stock balances

| Field | Required | Українська | English | 中文 |
|---|---|---|---|---|
| `item_code` | yes | Код | Item code | 物料编码 |
| `name` |  | Найменування | Item name | 物料名称 |
| `group_path` |  | Група (шлях) | Group (path) | 物料分组(路径) |
| `last_move_date` |  | Дата останнього руху | Last movement date | 最后异动日期 |
| `last_receipt_date` |  | Дата останнього приходу | Last receipt date | 最后入库日期 |
| `unit` |  | Од. виміру | Unit | 计量单位 |
| `qty` | yes | Залишок | Balance | 库存数量 |
| `unit_price` |  | Ціна залишку | Balance unit price | 库存单价 |
| `amount` |  | Вартість залишку | Balance amount | 库存金额 |
| `reserved_qty` |  | Резерв | Reserved quantity | 预留数量 |
| `reserved_amount` |  | Вартість резерву | Reserved amount | 预留金额 |
| `free_qty` |  | Вільний залишок | Free quantity | 可用数量 |
| `free_amount` |  | Вартість вільного залишку | Free amount | 可用金额 |
| `as_of` |  | Залишки на дату | Balance as of | 库存截止日期 |
| `warehouse` |  | Склад | Warehouse | 仓库 |

## consumption — Consumption (write-offs)

| Field | Required | Українська | English | 中文 |
|---|---|---|---|---|
| `item_code` | yes | Код | Item code | 物料编码 |
| `date` | yes | Дата списання | Consumption date | 消耗日期 |
| `qty` | yes | Списано | Written off | 消耗数量 |
| `name` |  | Найменування | Item name | 物料名称 |
| `group_path` |  | Група (шлях) | Group (path) | 物料分组(路径) |

## orders — Orders and payments (optional)

| Field | Required | Українська | English | 中文 |
|---|---|---|---|---|
| `item_code` | yes | Код | Item code | 物料编码 |
| `request_date` | yes | Дата заявки | Order date | 订单日期 |
| `name` |  | Найменування | Item name | 物料名称 |
| `qty_planned` | yes | Кількість планова | Planned quantity | 计划数量 |
| `qty_actual` |  | Кількість фактична | Actual quantity | 实际数量 |
| `total_amount` | yes | Сума замовлення | Order amount | 订单总额 |
| `balance` |  | Баланс (неоплачено) | Balance (unpaid) | 未付余额 |
| `currency` |  | Валюта | Currency | 币种 |
| `unit` |  | Од. виміру | Unit | 计量单位 |
| `supplier` |  | Постачальник | Supplier | 供应商 |
| `adv1_amount` |  | 1-ша частина, сума | 1st part, amount | 第一笔付款金额 |
| `adv1_paid_date` |  | 1-ша частина, дата оплати | 1st part, paid on | 第一笔付款日期(实付) |
| `adv2_amount` |  | 2-га частина, сума | 2nd part, amount | 第二笔付款金额 |
| `adv2_paid_date` |  | 2-га частина, дата оплати | 2nd part, paid on | 第二笔付款日期(实付) |
| `rest_amount` |  | Залишок, сума | Final part, amount | 尾款金额 |
| `rest_planned_date` |  | Залишок, планова дата | Final part, planned date | 尾款计划日期 |
| `rest_paid_date` |  | Залишок, дата оплати | Final part, paid on | 尾款付款日期(实付) |
| `share1_pct` |  | 1-ша частина, % | 1st part, % | 第一笔比例(%) |
| `share2_pct` |  | 2-га частина, % | 2nd part, % | 第二笔比例(%) |
| `share3_pct` |  | Залишок, % | Final part, % | 尾款比例(%) |
| `rest_days_after_port` |  | Оплата залишку від порту, днів | Final payment days after port | 离港后尾款天数 |
| `production_date` |  | Планова дата виготовлення | Planned production date | 计划生产日期 |
| `delivery_date` |  | Планова дата поставки | Planned delivery date | 计划交货日期 |
| `port_ship_date` |  | Дата відправлення з порту | Port departure date | 离港日期 |
| `hub_arrival_plan` |  | Планова дата прибуття в хаб | Hub arrival, planned | 中转仓计划到达日期 |
| `hub_arrival_fact` |  | Фактична дата прибуття в хаб | Hub arrival, actual | 中转仓实际到达日期 |
| `eu_dispatch_date` |  | Дата відправлення з хабу | Dispatch from hub | 中转仓发运日期 |
| `arrived` |  | Прихід | Arrived | 已到货 |
| `hs_code` |  | Код УКТЗЕД / HS | HS code | 海关编码(HS) |
| `order_ref` |  | Внутрішній номер замовлення | Internal order no. | 内部订单号 |
| `supplier_order_ref` |  | Номер замовлення постачальника | Supplier order no. | 供应商订单号 |
| `delivery_terms_1` |  | Умови доставки 1 | Delivery terms 1 | 交货条款 1 |
| `delivery_terms_2` |  | Умови доставки 2 | Delivery terms 2 | 交货条款 2 |
