# Validation record / 验证记录

This file records what was actually run on the delivery machine. It is deliberately separated from `README.md` so that a synthetic demonstration is never mistaken for an observed market result.

本文件记录在交付机器上实际运行的内容，与 `README.md` 分开，避免把合成演示误认为真实市场观察。

## 1. Test system / 测试系统

| Item | Value |
|---|---|
| OS | Windows 11 Home Chinese, version 10.0.26300 |
| CPU | Intel Core i7-8700 @ 3.20 GHz |
| Primary Python | 3.14.6, `C:\Python314\python.exe` |
| Secondary Python | 3.12.10, `C:\Users\Gabriel\AppData\Local\Programs\Python\Python312\python.exe` |
| Python 3.6.10 | **Not installed**; 3.6 execution not verified |
| Excel | Microsoft Excel 16.0 (VBA), Windows COM |
| Project root | `D:\quant\if_futures_stress` |
| Dependencies | Python standard library only |
| Network | Not used at run time |

| 项目 | 值 |
|---|---|
| 操作系统 | Windows 11 家庭版中文版 10.0.26300 |
| CPU | Intel Core i7-8700 @ 3.20 GHz |
| 主 Python | 3.14.6，`C:\Python314\python.exe` |
| 辅助 Python | 3.12.10 |
| Python 3.6.10 | **未安装**；未在 3.6 运行时验证 |
| Excel | Microsoft Excel 16.0（VBA），Windows COM |
| 项目根目录 | `D:\quant\if_futures_stress` |
| 依赖 | 仅 Python 标准库 |
| 网络 | 运行时未使用 |

The source avoids f-strings, dataclasses, `datetime.fromisoformat`, `pathlib`, and typing-only syntax so that it is expected to parse on 3.6. All 14 source/test files also parse under Python 3.14's `ast.parse(..., feature_version=(3, 6))` with zero syntax errors. That is a compatibility review, not a runtime proof.

源码避免 f-string、dataclass、`datetime.fromisoformat`、`pathlib` 和仅类型标注语法，因此预期可在 3.6 解析。14 个源码/测试文件在 Python 3.14 的 `ast.parse(..., feature_version=(3, 6))` 下均为零语法错误。这是兼容性审查，不是运行时证明。

## 2. Automated tests / 自动测试

Command / 命令:

```powershell
python -m unittest discover -v
```

Observed / 实际结果:

```text
Ran 26 tests in 1.129s   # saved log outputs\validation\unittest_py314.log
OK
```

The same suite under Python 3.12.10: `Ran 26 tests in 1.189s`, `OK`. Exit code 0.

同一套测试在 Python 3.12.10 下：`Ran 26 tests in 1.189s`，`OK`，退出码 0。

Coverage / 覆盖范围:

| # | Test | Acceptance point |
|---|---|---|
| 1 | `test_zero_shock_every_leg_is_zero` | Zero shock, every leg, zero P&L |
| 2 | `test_usd_cny_converted_once` | USD/CNY conversion once |
| 3 | `test_borrow_up_lowers_simplified_futures` | Isolated Borrow up lowers F |
| 4 | `test_multiplier_300` | IF multiplier 300 |
| 5 | `test_negative_butterfly_direct_points_loss` | CNY 3,600,000 exact loss |
| 6 | `test_independent_forty_point_box` | CNY 4,800,000 analytic box |
| 7 | `test_dividend_migration_q1_to_q2` | 15-point migration, −CNY 450,000 |
| 8 | `test_core_count_is_13431` | Exactly 13,431 core scenarios |
| 9 | `test_top_ten_order_and_ties` | Top-10 ordering and ties |
| 10 | `test_delta_b_direction` | Positive Δb lowers long futures |
| 11 | `test_interpolation_and_missing_node_skip` | Linear interpolation, flat extension, missing-node skip |
| 12 | `test_expiry_crossing_and_no_negative_dte` | Expiry crossing rejected |
| 13 | `test_roll_roles_are_old_and_target` | Roll old/target roles; no realized roll P&L |
| 14 | `test_integer_sizing_never_exceeds_limit` | Integer size never over limit |
| 15 | `test_empty_portfolio_and_zero_loss` | Empty portfolio error; zero-loss boundary |
| 16 | `test_every_non_custom_template_builds` | 269-template catalog builds |
| 17 | `test_custom_spot_beta_scales_spot_pnl` | Custom spot β scaling |
| 18 | `test_act365_tau` | ACT/365 and expired-contract error |
| 19 | `test_spot_loss_does_not_create_futures_margin_gap` | Spot unrealized loss is not futures-account cash |
| 20 | `test_absolute_group_count_is_195` | Exactly 195 absolute Borrow/basis scenarios |
| 21 | `test_borrow_bpv_formula` | BPV = −signed MV/10000 × DTE/365 |
| 22 | `test_zero_absolute_shock_is_zero` | Zero absolute shock is exactly zero |
| 23 | `test_absolute_borrow_50bp_matches_bpv` | +50 bp revaluation vs BPV |
| 24 | `test_relative_borrow_minus_10pct_is_minus_10pct_of_b` | 1M −10% = −10% of its own b |
| 25 | `test_basis_spot_bp_is_converted_by_tau` | q bp of spot → −q/tau Borrow |
| 26 | `test_spot_shock_in_absolute_set_is_relative` | Spot is a relative return |

Saved evidence / 保存证据: `outputs/validation/unittest_py314.log`, `outputs/validation/unittest_py312.log`, `outputs/validation/environment.txt`, `outputs/validation/scenario_counts.txt`.

HTML dashboard validation / HTML 面板验证: `node tests\dashboard_smoke.js` → **10/10 passed** (Node 24.18.0). The dashboard was also opened in Microsoft Edge and switched through Relative / Absolute / Basis tabs with no JavaScript errors. These are separate front-end model tests; they do not change the Python test count.

HTML 面板验证：`node tests\dashboard_smoke.js` → **10/10 通过**（Node 24.18.0）。另在 Microsoft Edge 中打开并切换相对 / 绝对 / 基差三个标签，无 JavaScript 错误。这是独立的前端模型测试，不计入 Python 测试数。


## 3. Scenario counts actually generated / 实际生成的情景数

```text
core only:           13,431
core + extensions:   13,501
+ 120 pairs x 2 x 3: 14,221
+ two 5^4 grids:     14,751
all:                 15,471
absolute group:        195 (separate, opt-in)
```

A run with `--groups extensions --include-pairs --include-grids` produced 2,040 scenario rows with no duplicate-id error. The duplicate grid id found during testing was fixed by naming each grid combination `term_<combo>` / `spot_<combo>`.

使用 `--groups extensions --include-pairs --include-grids` 实际运行 2,040 条情景，无重复 ID 报错。测试中发现的网格重复 ID 已通过 `term_<combo>` / `spot_<combo>` 命名修复。

## 4. Core examples plus absolute-shock example / 核心示例与绝对冲击示例

All six result directories below (five examples plus the absolute reverse validation) contain `screen_summary.txt` and CSV artifacts (reverse also has HTML). Every price is from the synthetic snapshot `SYN-2026-12-04-1500`; FX is 6.7000. None is an observed history.

以下六个结果目录（五套示例 + 绝对反向验证）均含 `screen_summary.txt` 与 CSV/HTML 产物。所有价格来自合成快照 `SYN-2026-12-04-1500`，FX 为 6.7000。没有任何一套是真实历史观察。

### 4.1 Hypothetical forward / 假设正向

```powershell
python -m ifstress.cli forward `
  --strategy calendar_IF_M1_M2_long `
  --notional-usd 10000000 --integer `
  --groups core `
  --out-dir outputs\example_hypothetical_forward
```

| Metric | Value |
|---|---|
| Scenarios | 13,431 core |
| Position | Long 29 IF M1 / short 29 IF M2 |
| Gross notional | USD 9,831,183 / CNY 65,868,927 |
| Net P&L at worst | USD −152,129 |
| Stress loss | USD 152,129 / CNY 1,019,262 |
| Worst scenario | `core:large_led_up:extreme_up:near_roll_reverse:large_amp` |
| Fees (not deducted) | USD 197 |
| Margin required / gap | CNY 7,904,271 / CNY 8,923,534 |
| Worst attribution | spot +1.27%; basis −29.86%; term −62.20%; interaction −9.21% |

Interpretation: the worst case is not a spot crash. It is a large-cap-led rally combined with an extreme basis level shift, a near-month roll reverse, and a large-cap cross-index amplitude. A short M1 / long M2 calendar loses when the near leg strengthens relative to the far leg. The stress loss is about 1.55% of gross notional. Fees are displayed but not deducted because `config/market.json` has `costs.apply_in_stress=false`.

解读：最坏情景不是现货崩盘，而是大盘主导上涨叠加极端基差水平、近月换月反向和跨指数大盘放大。空 M1／多 M2 的日历价差在近端相对走强时亏损。压力损失约为总名义的 1.55%。费用仅展示、未扣减，因为 `config/market.json` 设置 `costs.apply_in_stress=false`。

### 4.2 Synthetic historical forward / 合成历史正向

```powershell
python -m ifstress.cli history-import `
  --synthetic-out data\synthetic_history.csv `
  --synthetic-start 2015-01-05 --synthetic-end 2024-12-31 --seed 42

python -m ifstress.cli forward `
  --scenario-set historical `
  --history-csv data\synthetic_history.csv `
  --strategy spot_long_hedge_IF_M1 `
  --notional-usd 10000000 --integer `
  --windows 1,5,10 --max-history-windows 30 `
  --out-dir outputs\example_historical_forward
```

| Metric | Value |
|---|---|
| Scenarios | 95 historical windows |
| Skipped | 0 |
| Mapping | 75% interpolated, 25% flat extrapolation |
| Position | Long USD 10,000,000 (CNY 67,000,000) IF spot / short 59 IF M1 |
| Gross notional | USD 20,020,324 |
| Stress loss | USD 705,614 / CNY 4,727,615 |
| Worst window | Synthetic 10 trading days ending 2015-02-11 |
| Worst attribution | spot −99.10%; basis −0.84% |
| Fees (not deducted) | USD 400 |
| Margin required / gap | CNY 8,056,340 / CNY 12,783,956 |

Interpretation: this is a **synthetic** series, not CSI 300 history. The loss comes almost entirely from the spot leg; the short IF hedge offsets part of the fall. The 2015 windows dominate because the generator gives that period larger moves, not because 2015 is being claimed as an observed replay. There are 95 windows rather than all possible windows because `--max-history-windows 30` caps each of the 1/5/10-day families for runtime.

解读：这是**合成**序列，不是沪深 300 历史。损失几乎全部来自现货腿，空 IF 对冲抵消了一部分下跌。2015 年窗口占优是生成器给该阶段更大波动，并非声称回放了真实 2015 年。因 `--max-history-windows 30` 限制每类窗口数量，实际为 95 个窗口，而非全部可能窗口。

### 4.3 Hypothetical reverse / 假设反向

```powershell
python -m ifstress.cli reverse `
  --strategy spot_long_hedge_IF_M1 `
  --limit-usd 1000000 `
  --groups core `
  --out-dir outputs\example_hypothetical_reverse
```

| Metric | Value |
|---|---|
| Scenarios | 13,431 core |
| Worst loss per pack | USD 10,356.0523 |
| Continuous scale | 96.561891 packs / USD 193,123,782.6 gross |
| Verified integer scale | 96 packs |
| Spot notional | CNY 643,200,000 / USD 96,000,000 |
| Futures | Short 565 IF M1 lots |
| Gross notional | USD 191,957,340 |
| Verified worst loss | USD 989,473.2353 / CNY 6,629,470.68 |
| Remaining budget | USD 10,526.7647 |
| Next scale 97 | Fails at USD 1,001,927.82 |
| Actual Delta Bias | −0.139925% (target 0.000000%) |
| Margin required / gap | CNY 77,149,701 / CNY 148,099,172 |

Interpretation: the loss limit binds before the continuous solution because 96 packs is the largest integer that passes. The remaining USD 10,527 cannot absorb another full pack; 97 packs jump to USD 1,001,927.82. This is a **risk-limit** size, not a capacity estimate: it assumes the spot and 565 futures lots can be executed and financed. No ADV, margin budget, tenor concentration or Delta tolerance was supplied, so none was applied. The small Delta Bias deviation is integer-lot rounding. The margin gap is CNY 148.1m, not CNY 77.1m, because the short futures loss is a futures-account cash need while the offsetting spot unrealized gain is not counted as cash.

解读：损失限额在连续解之前先约束整数包，96 包是可通过的最大整数。剩余 USD 10,527 不足以吸收下一个完整包；97 包跳到 USD 1,001,927.82。这是**风险限额**规模，不是容量估计：它假设现货与 565 手期货可成交并可融资。未输入 ADV、保证金预算、期限集中度或 Delta 容忍度，因此均未纳入。很小的 Delta Bias 偏差来自整数手取整。保证金缺口为 CNY 148.1m 而非 CNY 77.1m，因为空头期货亏损是期货账户现金需求，而对应的现货未实现盈利不计为现金。

### 4.4 Combined historical + hypothetical reverse / 历史与假设合并反向

```powershell
python -m ifstress.cli reverse `
  --strategy calendar_IF_M1_M2_long `
  --limit-usd 1000000 `
  --scenario-set combined `
  --history-csv data\synthetic_history.csv `
  --windows 1,5,10 --max-history-windows 30 `
  --out-dir outputs\example_combined_reverse
```

| Metric | Value |
|---|---|
| Scenarios | 13,596 (13,501 hypothetical + 95 historical) |
| Worst loss per pack | USD 6,805.9701 |
| Continuous scale | 146.929825 packs / USD 49,810,138.16 gross |
| Verified integer scale | 146 packs |
| Position | Long 146 IF M1 / short 146 IF M2 |
| Gross notional | USD 49,494,921.76 |
| Verified worst loss | USD 993,671.6418 / CNY 6,657,600.03 |
| Remaining budget | USD 6,328.3582 |
| Next scale 147 | Fails at USD 1,000,477.61 |
| Binding scenario | `ext:direct_points:roll_crowding_reverse` |
| Margin required / gap | CNY 39,793,917 / CNY 46,451,517 |

Interpretation: adding 95 synthetic historical windows does not change the size because a direct roll-crowding extension is worse. The worst shock is a direct futures-points shock `−[80, −80, 0, 0]`, scaled by each index's spot, applied to M1/M2. This demonstrates why the scenario set, not just the 13,431 core grid, must be named in a reverse-sizing answer. The result is a verified integer size under the stated set, not a proof of global optimality.

解读：加入 95 个合成历史窗口后规模不变，因为换月拥挤直接点数扩展更坏。最坏冲击是按各指数现货缩放、施加于 M1/M2 的直接期货点数冲击 `−[80, −80, 0, 0]`。这说明反向规模答案必须标明所用情景集，而不只是 13,431 核心网格。结果是给定情景集下的已验证整数规模，不是全局最优证明。

### 4.5 Absolute Borrow/basis forward / 绝对 Borrow/基差正向

```powershell
python -m ifstress.cli forward `
  --strategy spot_long_hedge_IF_M1 `
  --notional-usd 10000000 --integer `
  --scenario-set absolute `
  --out-dir outputs\example_absolute_borrow
```

| Metric | Value |
|---|---|
| Scenarios | 195 absolute (separate from 13,431 core) |
| Position | Long USD 10,000,000 IF spot / short 59 IF M1 |
| Gross / net | USD 20,020,324 / USD −20,324 |
| Worst loss | USD 222,886 / CNY 1,493,337 |
| Worst scenario | `abs:basis:up_200:up_10` |
| Shock | spot +10% relative; basis +200 bp of spot → Δb −5,214.3 bp |
| Futures BPV | USD +38 per +1 bp (short futures) |
| Borrow P&L | full reval USD −200,776; BPV approx USD −200,406; residual USD −370 |
| Attribution | spot −2,032; borrow −200,776; interaction −20,078 USD |
| Margin required / gap | CNY 8,056,340 / CNY 16,249,678 |

Interpretation: this is an absolute-Borrow test, not a 200 bp Borrow test. A +200 bp *spot-relative* basis move on a 14-day contract converts to a −5,214 bp annualised Borrow change via `−q/tau`. The short futures hedge loses as futures richen; the long spot gains, but the net is still a loss because the hedge notional is slightly larger than the spot delta. The BPV line explains 99.8% of the Borrow revaluation; the residual is convexity and quote anchoring. The 195-scenario group is focused and should be used alongside, not instead of, the core grid and the underlying-factor extensions.

解读：这是绝对 Borrow 测试，不是“Borrow 只动 200 bp”的测试。14 天合约上“现货相对基差 +200 bp”按 `−q/tau` 换算为年化 Borrow −5,214 bp。期货走强使空头套保亏损；现货多头盈利，但套保名义略大于现货 delta，净额仍亏。BPV 解释了约 99.8% 的 Borrow 重估，残差来自凸性与报价锚定。195 条是聚焦组，应与核心网格及底层因子扩展并用，而不是替代它们。

### 4.6 Absolute Borrow/basis reverse / 绝对 Borrow/基差反向

```powershell
python -m ifstress.cli reverse --strategy spot_long_hedge_IF_M1 `
  --limit-usd 1000000 --scenario-set absolute `
  --out-dir outputs\absolute_reverse
```

At the verified 45-pack size: gross USD 90,006,540; worst loss USD 992,624 / CNY 6,650,582; remaining budget USD 7,376; next pack 46 fails at USD 1,016,985.45. Signed futures MV USD −45,006,540; BPV USD 172.63 per +1 bp. This is a supporting validation on the focused 195-scenario set, not a substitute for sizing on the core plus extension grid.

验证的 45 包规模：gross USD 90,006,540；最坏损失 USD 992,624 / CNY 6,650,582；剩余预算 USD 7,376；第 46 包失败于 USD 1,016,985.45。期货 signed MV 为 USD −45,006,540，BPV 为每 +1 bp USD 172.63。这是 195 条聚焦情景上的辅助验证，不能替代核心加扩展情景的定规模。

### 4.7 Excel VBA dashboard / Excel VBA 面板

```powershell
start excel\CSI_Futures_Stress_Dashboard.xlsm
```

The workbook was rebuilt, saved and reopened several times with Excel 16.0 COM. It contains 6 sheets (`ReadMe`, `Inputs`, `Dashboard`, `Scenarios`, `LegDetail`, `CurveData`) and the dashboard `Worksheet_SelectionChange` event for click drill-down. Positions are entered as signed **USDm stock inventory + USDm futures notional**; the workbook derives net delta and applies spot shocks to net delta. Validation actually run:

| Check | Result |
|---|---|
| Relative grid | 561 rows; top `relative:crash:m100:large_amp`, P&L USD −225,164 (spot −180,000, Borrow −45,164) |
| Absolute grid | 781 rows; top `absolute:crash:m800:large_amp`, P&L USD −252,877 |
| Basis grid | 451 rows; top `basis:crash:qp400:large_amp`, P&L USD −630,000 |
| Manual zero shock | 1 row; P&L 0, loss 0 |
| Manual IF +50 bp | 1 row; P&L USD +3,644; BPV USD 72.88 (net futures short) |
| Net delta table | IF stock 10.00 + futures −9.00 = net +1.00 USDm; bias 10.00% |
| Worst-10 drill-down | rank 5 selection updates the selected scenario |
| Export | `scenarios_export.csv`, 562 lines including header |
| Reset | rebuilds 561 relative scenarios |

The workbook uses model prices `F=S(1−bτ)` and USDm stock/futures notionals; spot P&L uses net delta, Borrow P&L uses futures notional, and the lots table is reference-only. It does not include the quote bridge, fees, margin, historical replay, dividends or reverse sizing. It is a manual what-if and communication tool, not the authoritative risk engine.

工作簿用 Excel 16.0 COM 多次重建、保存、重开；包含 6 张表与 Dashboard 点击下钻事件。持仓以 USDm 股票库存与期货名义输入，现货损益按净 Delta 计算，Borrow 损益按期货名义计算，手数表只读。上表为实际验证结果。工作簿使用模型价 `F=S(1−bτ)`，不含报价桥接、费用、保证金、历史回放、股息与反向规模；它是手动 what-if 与沟通工具，不是权威风险引擎。


## 5. Additional checks actually run / 其他实际运行检查

| Check | Command | Result |
|---|---|---|
| Module entry | `python -m ifstress --version` | `ifstress 1.0.0` |
| CLI entry | `python -m ifstress.cli --version` | `ifstress 1.0.0` |
| Full extension grid | `forward --groups extensions --include-pairs --include-grids` | 2,040 rows, no duplicate id |
| All-template reverse | `reverse --strategy all --groups extensions` | 267 templates sized, all `verified_max`; 2 custom placeholders excluded |
| Quote import | 16-row CSV via `import-quotes` | 16 quotes updated; forward exits 0 |
| History validation | `history-import --csv data\synthetic_history.csv` | 2,607 dates, all four indices, all five nodes |
| Custom JSON | `--custom-legs templates\custom_portfolio_example.json` | Runs |
| Custom CSV | `--custom-legs templates\custom_portfolio_template.csv` with data row | Runs |

The 267-template check used only 70 extension scenarios to keep runtime short. It verifies construction and sizing mechanics, not that every template is economically appropriate.

267 个模板检查只使用 70 个扩展情景以控制运行时间，验证的是构建与定规模机制，不表示每个模板在经济上都适用。

## 6. What was not run / 未运行与未验证

| Item | Status | Consequence |
|---|---|---|
| Real historical CSI/SSE data | Not run | Historical outputs are synthetic only |
| Live or vendor quotes | Not run | Prices are synthetic; quote import is tested with a synthetic CSV |
| Python 3.6.10 runtime | Not available | 3.6 compatibility is by source review, not execution |
| Intraday stress replay | Not implemented | Daily inputs only; no intraday claims |
| Time-decay / daily funding path | Not exposed in CLI | `time_decay_crossing` helper exists; results here freeze DTE |
| 16-leg bounded worst CLI | Not exposed | Analytic `independent_box_worst` exists and is tested on the 4-leg acceptance box |
| Real margin schedule / margin call path | Not run | `initial_rate` is a synthetic flat assumption; gap is not a margin call forecast |
| ADV, market impact, liquidation horizon | Not run in examples | CLI supports `--adv-contracts` and `--liquidation-days`, but no data was supplied |
| Exact roll execution / fill | Not run | Roll templates model old/target legs; no realized roll P&L |
| Cross-index spot hedge β | Proxy only | No β/exposure input in examples; proxy is labelled |
| GUI | Not delivered | CLI is the required interface |

| 项目 | 状态 | 影响 |
|---|---|---|
| 真实历史数据 | 未运行 | 历史输出仅为合成 |
| 实时/供应商报价 | 未运行 | 价格为合成；报价导入仅用合成 CSV 测试 |
| Python 3.6.10 运行时 | 无 | 3.6 兼容性仅靠源码审查，未执行 |
| 盘中压力回放 | 未实现 | 仅日频输入，不作盘中声明 |
| 时间衰减／逐日资金路径 | CLI 未暴露 | 有 `time_decay_crossing` 辅助函数；本报告冻结 DTE |
| 16 腿有界最坏 CLI | 未暴露 | 有解析 `independent_box_worst`，仅在 4 腿验收盒子上测试 |
| 真实保证金表／追保路径 | 未运行 | `initial_rate` 为合成平坦假设；缺口不是追保预测 |
| ADV、市场冲击、平仓期限 | 示例未运行 | CLI 支持参数，但未提供数据 |
| 换月实际成交／成交价 | 未运行 | 换月模板只建模原仓/目标仓，不计已实现换月损益 |
| 跨指数现货对冲 β | 仅代理 | 示例未输入 β/暴露；已标注代理 |
| GUI | 未交付 | CLI 是要求的主界面 |

## 7. Reproduction order / 复现顺序

```powershell
cd D:\quant\if_futures_stress

# 1. Tests
python -m unittest discover -v

# 2. Forward, hypothetical
python -m ifstress.cli forward --strategy calendar_IF_M1_M2_long --notional-usd 10000000 --integer --groups core --out-dir outputs\example_hypothetical_forward

# 3. Synthetic history, then historical forward
python -m ifstress.cli history-import --synthetic-out data\synthetic_history.csv --synthetic-start 2015-01-05 --synthetic-end 2024-12-31 --seed 42
python -m ifstress.cli forward --scenario-set historical --history-csv data\synthetic_history.csv --strategy spot_long_hedge_IF_M1 --notional-usd 10000000 --integer --windows 1,5,10 --max-history-windows 30 --out-dir outputs\example_historical_forward

# 4. Reverse, hypothetical
python -m ifstress.cli reverse --strategy spot_long_hedge_IF_M1 --limit-usd 1000000 --groups core --out-dir outputs\example_hypothetical_reverse

# 5. Reverse, combined
python -m ifstress.cli reverse --strategy calendar_IF_M1_M2_long --limit-usd 1000000 --scenario-set combined --history-csv data\synthetic_history.csv --windows 1,5,10 --max-history-windows 30 --out-dir outputs\example_combined_reverse
```

## 8. Reading the numbers / 数字口径

- `USD` and `CNY` are absolute currency amounts; every summary row also labels the unit.
- `%` is a relative return or a share of gross loss; `pp` is a percentage-point change in an annualized rate; `bp` is 0.0001; `points` is an index or futures price point.
- `stress_loss = max(0, −net P&L)`. A positive P&L has zero stress loss.
- Fees are informational because `costs.apply_in_stress=false`. Change it to `true` to deduct the configured gross fee in the stress scenario.
- `margin required` is `initial_rate × futures gross notional`; `gap = max(0, margin required + max(0, −futures P&L) − available_margin)`. Futures P&L only, because spot unrealized P&L is not futures-account cash. `available_margin_cny` is 0 in the synthetic snapshot, so the gap is large. It is a funding metric, not a market loss, and it is not added to stress loss.
- `continuous_scale` is the algebraic `limit / worst_loss_per_pack`; `verified_scale` is the largest integer candidate that passed a full scenario revaluation and all supplied constraints.

- `USD` 与 `CNY` 为绝对金额，所有摘要行均标注单位。
- `%` 为相对收益或占总损失比例；`pp` 为年化利率的百分点变化；`bp` 为 0.0001；`points` 为指数或期货价格点。
- `stress_loss = max(0, −net P&L)`；正损益的压力损失为零。
- 因 `costs.apply_in_stress=false`，费用仅展示；改为 `true` 可在压力情景中扣减配置的费用。
- `margin required` 为 `initial_rate × 期货总名义`；`gap = max(0, 保证金 + max(0, −期货损益) − 可用保证金)`。只计期货损益，因为现货未实现损益不是期货账户现金。合成快照的 `available_margin_cny` 为 0，因此缺口很大。它是资金指标，不是市场损失，也不加入压力损失。
- `continuous_scale` 是代数解 `限额 / 每包最坏损失`；`verified_scale` 是通过全量情景重估及所有已输入约束的最大整数候选。
