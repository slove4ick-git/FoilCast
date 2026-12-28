# FoilCast canonical data model

Generated from `foilcast/model/schema.py` by `tools/gen_schema_doc.py` — do not edit by hand.

A table (CSV/XLSX sheet, JSON array of records) has one column per field; the header is the **field name**
(profile `foilcast_native`). `Required` fields must be present; empty optional fields may be omitted.
Entities map to the four engine inputs: `items` = item reference, `stock` = stock balances,
`consumption` = write-offs, `orders` = supplier orders and payments.

## items — Item reference

Engine role: `dovidnyk`.

| Field | Type | Required | Engine id | Notes |
|---|---|---|---|---|
| `item_code` | text (code; leading zeros kept) | yes | `code` | Item code: always text, leading zeros are kept |
| `group_path` | text |  | `group` | Group/folder as a full path; the level separator is set in the profile (hierarchy.separator) |
| `name` | text |  | `name` | Item name |
| `price` | number, price per unit |  | `price` | Price per unit of measure |
| `currency` | currency (ISO 4217) |  | `currency` | Price currency (ISO 4217) |
| `days_since_receipt` | integer |  | `days_in` | Days since last receipt (cross-checked with the date in stock) |
| `days_since_move` | integer |  | `days_move` | Days since last movement (cross-checked with the date in stock) |

## stock — Stock balances

Engine role: `zalyshky`.

| Field | Type | Required | Engine id | Notes |
|---|---|---|---|---|
| `item_code` | text (code; leading zeros kept) | yes | `code` |  |
| `name` | text |  | `name` |  |
| `group_path` | text |  | `group` |  |
| `last_move_date` | date |  | `date_move` |  |
| `last_receipt_date` | date |  | `date_in` |  |
| `unit` | unit of measure |  | `unit` | Unit of the quantities; kg/t/g/lb … are converted to kg with an explicit factor (reported) |
| `qty` | number, quantity (kg) | yes | `ost_qty` | Balance |
| `unit_price` | number, price per unit |  | `ost_price` |  |
| `amount` | number, amount |  | `ost_sum` |  |
| `reserved_qty` | number, quantity (kg) |  | `res_qty` |  |
| `reserved_amount` | number, amount |  | `res_sum` |  |
| `free_qty` | number, quantity (kg) |  | `free_qty` |  |
| `free_amount` | number, amount |  | `free_sum` |  |
| `as_of` | date |  | `as_of` | Balance date (use it when the date is not in a column header as in the legacy profile) |
| `warehouse` | text |  | `warehouse` | Warehouse; several rows of one code are summed |

## consumption — Consumption (write-offs)

Engine role: `spysano`.

| Field | Type | Required | Engine id | Notes |
|---|---|---|---|---|
| `item_code` | text (code; leading zeros kept) | yes | `code` |  |
| `date` | date | yes | `date` | Write-off date |
| `qty` | number, quantity (kg) | yes | `qty` | Written-off quantity |
| `name` | text |  | `name` |  |
| `group_path` | text |  | `group` |  |

## orders — Supplier orders and payments

Engine role: `zayavky`.

| Field | Type | Required | Engine id | Notes |
|---|---|---|---|---|
| `item_code` | text (code; leading zeros kept) | yes | `code` |  |
| `request_date` | date | yes | `date_req` |  |
| `name` | text |  | `name` |  |
| `qty_planned` | number, quantity (kg) | yes | `qty` |  |
| `qty_actual` | number, quantity (kg) |  | `qty_fact` |  |
| `total_amount` | number, amount | yes | `total` |  |
| `balance` | number, amount |  | `balance` |  |
| `currency` | currency (ISO 4217) |  | `currency` |  |
| `unit` | unit of measure |  | `unit` |  |
| `supplier` | text |  | `supplier` |  |
| `adv1_amount` | number, amount |  | `adv1` |  |
| `adv1_paid_date` | date |  | `adv1_date` |  |
| `adv2_amount` | number, amount |  | `adv2` |  |
| `adv2_paid_date` | date |  | `adv2_date` |  |
| `rest_amount` | number, amount |  | `rest_sum` |  |
| `rest_planned_date` | date |  | `rest_date` |  |
| `rest_paid_date` | date |  | `rest_paid_date` |  |
| `share1_pct` | number, % |  | `share1` |  |
| `share2_pct` | number, % |  | `share2` |  |
| `share3_pct` | number, % |  | `share3` |  |
| `rest_days_after_port` | integer |  | `port_days` |  |
| `production_date` | date |  | `prod_date` |  |
| `delivery_date` | date |  | `delivery_date` |  |
| `port_ship_date` | date |  | `port_date` |  |
| `hub_arrival_plan` | date |  | `poland_plan` |  |
| `hub_arrival_fact` | date |  | `poland_fact` |  |
| `eu_dispatch_date` | date |  | `eu_dispatch` |  |
| `arrived` | flag (any non-empty value) |  | `arrived` | Arrived flag: any non-empty value (✔, 1, yes, true, 是); false/0/no = not arrived |
| `hs_code` | text |  | `uktzed` |  |
| `order_ref` | text |  | `order_id1` |  |
| `supplier_order_ref` | text |  | `order_id2` |  |
| `delivery_terms_1` | text |  | `terms_sp` |  |
| `delivery_terms_2` | text |  | `terms_uk` |  |
