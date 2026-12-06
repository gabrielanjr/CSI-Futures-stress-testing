# Templates / 模板

| File | Purpose |
|---|---|
| `quotes_template.csv` | 16 futures quotes, one row per index/tenor. Feed to `import-quotes`; blank price rows are not imported. Contract codes come from the current snapshot. |
| `custom_portfolio_template.csv` | One signed leg per row for `forward --custom-legs`. Columns: `kind,index,tenor,quantity,notional_cny,beta,role`. Futures use `quantity`; spot uses `notional_cny`; `beta` defaults to 1.0. |
| `custom_portfolio_example.json` | JSON form of a three-leg custom portfolio (spot + two futures), also accepted by `--custom-legs`. |
| `history_wide_template.csv` | One row per date; four spot columns and twenty Borrow columns (`borrow_IH_1M` ...). |
| `history_long_template.csv` | One row per date/index/node; easier to append programmatically. |
| `strategy_catalog.csv` | Generated list of 269 templates (explicit + generated). IDs are valid `--strategy` values, except the two `custom_*` placeholders. |

| 文件 | 用途 |
|---|---|
| `quotes_template.csv` | 16 条期货报价，每指数/期限一行。通过 `import-quotes` 导入；空价格行不会被导入。合约代码来自当前快照。 |
| `custom_portfolio_template.csv` | `forward --custom-legs` 的自定义组合，一行一腿。列为 `kind,index,tenor,quantity,notional_cny,beta,role`。期货用 `quantity`，现货用 `notional_cny`，`beta` 默认 1.0。 |
| `custom_portfolio_example.json` | 三腿自定义组合（现货+两腿期货）的 JSON 形式，也可传给 `--custom-legs`。 |
| `history_wide_template.csv` | 每个日期一行；四个现货列与二十个 Borrow 列（`borrow_IH_1M` ...）。 |
| `history_long_template.csv` | 每个日期/指数/节点一行，便于程序追加。 |
| `strategy_catalog.csv` | 269 个模板（显式+生成）的目录。ID 可直接作为 `--strategy` 值，两个 `custom_*` 占位模板除外。 |

Blank templates are UTF-8 with BOM so Excel opens Chinese/English headers correctly. Do not put formulas or thousands separators in numeric cells.

空白模板为 UTF-8 BOM，Excel 可正确打开中英文表头。数值单元格不要放公式或千分位分隔符。
