# A-share Index Futures Stress Lab

A local, standard-library Python toolkit for forward stress-testing and reverse sizing of A-share index-futures portfolios. It covers IH (SSE 50), IF (CSI 300), IC (CSI 500) and IM (CSI 1000), four tenor buckets per index (M1/M2/Q1/Q2), spot hedges, calendar and cross-index spreads, butterflies, rolls and custom 16-leg portfolios. It is analytics software only: it does not connect to a broker, route orders or produce trading instructions.

一个可在 Windows 本地独立运行的 A 股股指期货压力测试与反向规模测算工具，覆盖 IH（上证 50）、IF（沪深 300）、IC（中证 500）、IM（中证 1000），每个品种四个期限桶（M1/M2/Q1/Q2），以及现货套保、跨期、跨品种、蝶式、换月和自定义 16 腿组合。项目只做分析与风险测算，不连接经纪商、不发送订单、不构成交易建议。

## 1. What it does / 功能

- **Forward stress:** given a template or exact signed legs, revalue every leg under hypothetical or historical scenarios, report the worst loss, Top 10, factor/leg attribution and margin/execution stress.
- **Reverse sizing:** given a USD stress-loss limit and a strategy template, find the largest verified integer position under the same scenario set, with the continuous benchmark, actual worst loss, remaining budget and the next failed size.
- **Historical replay:** load a wide or long CSV of index spots and 1M/2M/3M/6M/9M implied Borrow, apply joint historical windows to today's frozen portfolio, and never backfill products that did not exist.
- **Audit trail:** every run saves the effective configuration, a SHA-256 manifest of inputs, scenario results, Top 10, leg and factor attribution, and a screen summary.

- **正向压力测试：** 给定模板或精确带方向手数，在假设或历史情景下逐腿重估，输出最坏损失、Top 10、因子/逐腿归因，以及保证金与执行压力。
- **反向规模测算：** 给定 USD 压力损失上限和策略模板，在同一套情景下寻找通过全部约束的最大已验证整数仓位，并给出连续理论上限、实际最坏损失、剩余预算和下一档失败原因。
- **历史回放：** 读取宽表或长表 CSV（四个指数现货、每个指数 1M/2M/3M/6M/9M 隐含 Borrow），把同一历史窗口的联合冲击施加到今天冻结的组合，不为历史上不存在的品种回填数据。
- **审计留痕：** 每次运行都保存实际生效配置、输入文件 SHA-256 摘要、全部情景结果、Top 10、逐腿与因子归因，以及屏幕摘要。

## 2. Quick start (Windows PowerShell) / 快速开始（Windows PowerShell）

```powershell
cd D:\quant\if_futures_stress

# Check the CLI and Python version; the project targets Python 3.6.10+ stdlib.
python --version
python -m ifstress.cli --version
python -m ifstress.cli list-strategies --out outputs\strategy_catalog.csv

# Write empty CSV templates and a strategy catalog.
python -m ifstress.cli init --out-dir outputs\init

# Run the unit tests.
python -m unittest discover -v
```

```powershell
# 检查 CLI 与 Python 版本；项目目标为 Python 3.6.10+ 标准库。
python --version
python -m ifstress.cli --version
python -m ifstress.cli list-strategies --out outputs\strategy_catalog.csv

# 生成空 CSV 模板与策略目录。
python -m ifstress.cli init --out-dir outputs\init

# 运行单元测试。
python -m unittest discover -v
```

No `pip install` is required. `pandas`, `numpy`, `scipy`, Streamlit and CVXPY are not used. CSV files are UTF-8 with BOM (`utf-8-sig`) so Excel opens Chinese text and headers correctly.

无需 `pip install`，不依赖 `pandas`、`numpy`、`scipy`、Streamlit 或 CVXPY。CSV 使用带 BOM 的 UTF-8（`utf-8-sig`），Excel 可直接打开中文与表头。

### Optional HTML dashboard / 可选 HTML 面板

```powershell
start dashboard\index.html
# Optional: open a specific tab with a full file URL (adjust the path if moved).
start msedge "file:///D:/quant/if_futures_stress/dashboard/index.html?mode=absolute"
```

![Dashboard preview](dashboard/screenshot.png)

The dashboard is a single self-contained HTML file for manual what-if work: edit spots, expiries, all 16 Borrow inputs and 16 lot positions; switch between relative Borrow, absolute Borrow and basis-bp-to-Borrow; inspect the worst 10, the P&L matrix, Borrow curves, attribution and leg detail; export all evaluated scenarios to CSV. It needs no server and no Python process. See [dashboard/README.md](dashboard/README.md) for formulas and caveats. It uses model prices `F=S(1−bτ)` and deliberately excludes fees, margin, historical replay and reverse sizing; use the CLI for those.

面板是单文件、完全离线的 HTML，用于手动 what-if：修改现货、到期日、16 个 Borrow 与 16 个手数；在相对 Borrow、绝对 Borrow、基差 bp→Borrow 三种模式间切换；查看最差 10 个情景、损益矩阵、Borrow 曲线、归因与逐腿明细；导出全部情景 CSV。无需服务器，也无需启动 Python。公式与限制见 [dashboard/README.md](dashboard/README.md)。面板使用模型价 `F=S(1−bτ)`，不含费用、保证金、历史回放和反向规模；这些请用 CLI。

### Optional Excel VBA dashboard / 可选 Excel VBA 面板

Open [`excel/CSI_Futures_Stress_Dashboard.xlsm`](excel/CSI_Futures_Stress_Dashboard.xlsm), click **Enable Content**, go to **Dashboard**, choose a mode and click **Run stress**. It is a self-contained model-price workbook: no Python, server or data feed. Positions are entered as signed **USDm stock inventory** and **USDm index-futures notional**; the workbook derives net delta and applies spot shocks to that net delta. It covers relative Borrow (561 scenarios), absolute Borrow (781), basis-bp-to-Borrow (451) and a manual single scenario, with worst-10 drill-down, P&L matrix, Borrow curves, attribution, BPV, a reference-only lots table and a 20-leg detail sheet (4 stock + 16 futures).

![Excel dashboard](excel/screenshot.png)

The Excel workbook deliberately excludes the quote bridge, historical replay, fees, margin, dividends and reverse sizing; use the CLI for those. See [excel/README.md](excel/README.md) for inputs, formulas, validation and macro-security notes.

打开 [`excel/CSI_Futures_Stress_Dashboard.xlsm`](excel/CSI_Futures_Stress_Dashboard.xlsm)，点击 **启用内容**，进入 **Dashboard**，选择模式后点击 **Run stress**。它是自包含的模型价工作簿，不需要 Python、服务器或行情源。持仓以带符号的 **USDm 股票库存**与 **USDm 股指期货名义本金**输入，工作簿自动计算净 Delta，并把现货冲击施加在净 Delta 上；覆盖相对 Borrow（561 条）、绝对 Borrow（781 条）、基差 bp→Borrow（451 条）与手动单情景，含最差 10 下钻、损益矩阵、Borrow 曲线、归因、BPV、只读手数换算表与 20 腿明细（4 条股票 + 16 条期货）。

Excel 工作簿刻意不含报价桥接、历史回放、费用、保证金、股息与反向规模；这些请用 CLI。输入、公式、验证与宏安全说明见 [excel/README.md](excel/README.md)。

## 3. Commands / 命令

| Command | Purpose | 用途 |
|---|---|---|
| `forward` | Stress an existing portfolio | 对已有组合做正向压力测试 |
| `reverse` | Largest verified size under a loss limit | 给定损失上限求最大已验证规模 |
| `history-import` | Validate/import history; generate labelled synthetic data | 校验/导入历史；生成带标记的合成数据 |
| `import-quotes` | Batch update the 16 futures quotes | 批量更新 16 个期货报价 |
| `list-strategies` | List explicit and generated templates | 列出显式与生成的策略模板 |
| `init` | Write CSV templates and catalog | 写出 CSV 模板与策略目录 |

Common options: `--valuation-date YYYY-MM-DD`, `--fx 6.7`, repeatable `--expiries M1=2026-12-18` or `IH:M1=...`, repeatable `--spot IH=2600`, repeatable `--borrow IH=4.0,4.1,4.3,4.5,4.6`, `--scenario-set hypothetical|historical|combined|absolute`, `--groups core,extensions,absolute`, `--severity 0.5|1|1.5|2|3`, `--include-pairs`, `--include-grids`, `--strict`, `--debug`, `--quiet`.

通用选项：`--valuation-date YYYY-MM-DD`、`--fx 6.7`、可重复的 `--expiries M1=2026-12-18` 或 `IH:M1=...`、可重复的 `--spot IH=2600`、可重复的 `--borrow IH=4.0,4.1,4.3,4.5,4.6`、`--scenario-set hypothetical|historical|combined|absolute`、`--groups core,extensions,absolute`、`--severity 0.5|1|1.5|2|3`、`--include-pairs`、`--include-grids`、`--strict`、`--debug`、`--quiet`。

### Forward / 正向

```powershell
python -m ifstress.cli forward `
  --strategy calendar_IF_M1_M2_long `
  --notional-usd 10000000 --integer `
  --groups core `
  --out-dir outputs\example_hypothetical_forward
```

`--scale` means template packs; `--notional-usd` converts a target USD notional into packs (gross for futures templates, spot leg for spot templates). Use exactly one of them. `--integer` rounds futures lots after scaling. To enter actual signed lots directly, use `--custom-legs templates\custom_portfolio_template.csv` (or the JSON example); each row is one leg with `kind,index,tenor,quantity,notional_cny,beta,role`.

`--scale` 表示模板包数；`--notional-usd` 把目标 USD 名义本金换算为包数（纯期货按 gross，现货模板按现货腿）。二者只能选一个；`--integer` 在缩放后把期货手数取整。若要直接输入各腿实际手数，使用 `--custom-legs templates\custom_portfolio_template.csv`（或 JSON 示例）；每行一腿，列为 `kind,index,tenor,quantity,notional_cny,beta,role`。

### Reverse / 反向

```powershell
python -m ifstress.cli reverse `
  --strategy spot_long_hedge_IF_M1 `
  --limit-usd 1000000 `
  --groups core `
  --out-dir outputs\example_hypothetical_reverse
```

`--strategy all` sizes every template; `--limit-usd` is the only required portfolio input. Supplied constraints are applied independently; omitted constraints are listed as not applied. No constraint is silently assumed.

`--strategy all` 会对全部模板逐一测算；`--limit-usd` 是唯一必需组合输入。已提供的约束会独立生效；未提供的约束会在结果中明确列为“未纳入”，不会静默假设。

### Historical / 历史

```powershell
# Generate clearly labelled synthetic history (not observed market data).
python -m ifstress.cli history-import `
  --synthetic-out data\synthetic_history.csv `
  --synthetic-start 2015-01-05 --synthetic-end 2024-12-31 --seed 42 `
  --out-dir outputs\history_import

python -m ifstress.cli forward `
  --scenario-set historical `
  --history-csv data\synthetic_history.csv `
  --strategy spot_long_hedge_IF_M1 `
  --notional-usd 10000000 --integer `
  --windows 1,5,10 --max-history-windows 30 `
  --out-dir outputs\example_historical_forward
```

`--scenario-set combined` merges hypothetical and historical scenarios; `--windows` controls 1/5/10-trading-day windows; `--events` selects named event windows; `--max-history-windows` caps each length for a quick run. Missing required nodes skip the window and are counted, never filled with zero.

`--scenario-set combined` 合并假设与历史情景；`--windows` 控制 1/5/10 个交易日窗口；`--events` 选择命名事件窗口；`--max-history-windows` 限制每种窗口数量以便快速运行。缺少必要节点的窗口会被跳过并计数，绝不用零填充。

### Quote import / 报价导入

```powershell
python -m ifstress.cli import-quotes `
  --quotes-csv templates\quotes_template.csv `
  --snapshot-date 2026-12-04 --snapshot-id SNAP-2026-12-04-1500 `
  --out config\market_updated.json
```

The CSV has 16 rows (`index,tenor,contract,price,quote_time,price_type,source`). `--in-place` writes back to `market.json` after an atomic replace; the default writes a new file.

CSV 共 16 行（`index,tenor,contract,price,quote_time,price_type,source`）。`--in-place` 会原子替换写回 `market.json`；默认写出新文件。

## 4. Four core examples plus the absolute-shock example / 四套核心示例与绝对冲击示例

All examples use the synthetic snapshot `SYN-2026-12-04-1500`, FX 6.7000, valuation date 2026-12-04. They demonstrate the mechanics; they are **not** market observations, historical calibration or capacity estimates. Exact commands and artifacts are in `RESULTS.md` and each `outputs/example_*` directory.

所有示例均使用合成快照 `SYN-2026-12-04-1500`、FX 6.7000、估值日 2026-12-04。它们只演示计算机制，**不是**市场观察、历史校准或容量估计。完整命令与产物见 `RESULTS.md` 及各自 `outputs/example_*` 目录。

| Example | Command result | 结果 |
|---|---|---|
| Hypothetical forward | 13,431 core scenarios; USD 10m notional calendar; worst loss USD 152,129 | 13,431 个核心情景；USD 1,000 万名义跨期；最坏损失 USD 152,129 |
| Synthetic historical forward | 95 historical windows; spot hedge; worst loss USD 705,614 | 95 个历史窗口；现货套保；最坏损失 USD 705,614 |
| Hypothetical reverse | 96 packs; USD 1m limit; verified worst loss USD 989,473 | 96 包；USD 100 万限额；已验证最坏损失 USD 989,473 |
| Combined reverse | 13,596 scenarios; 146 packs; worst loss USD 993,672 | 13,596 个情景；146 包；最坏损失 USD 993,672 |
| Absolute borrow/basis | 195 absolute scenarios; 10-pack spot hedge; worst loss USD 222,886; BPV USD 38/bp | 195 个绝对情景；10 包现货套保；最坏损失 USD 222,886；BPV 每 bp USD 38 |

Run them:

```powershell
python -m ifstress.cli forward --strategy calendar_IF_M1_M2_long --notional-usd 10000000 --integer --groups core --out-dir outputs\example_hypothetical_forward

python -m ifstress.cli forward --scenario-set historical --history-csv data\synthetic_history.csv --strategy spot_long_hedge_IF_M1 --notional-usd 10000000 --integer --windows 1,5,10 --max-history-windows 30 --out-dir outputs\example_historical_forward

python -m ifstress.cli reverse --strategy spot_long_hedge_IF_M1 --limit-usd 1000000 --groups core --out-dir outputs\example_hypothetical_reverse

python -m ifstress.cli reverse --strategy calendar_IF_M1_M2_long --limit-usd 1000000 --scenario-set combined --history-csv data\synthetic_history.csv --windows 1,5,10 --max-history-windows 30 --out-dir outputs\example_combined_reverse

python -m ifstress.cli forward --strategy spot_long_hedge_IF_M1 --notional-usd 10000000 --integer --scenario-set absolute --out-dir outputs\example_absolute_borrow
```

The last command is the opt-in absolute-shock set. It is separate from the 13,431 core grid; see `ABSOLUTE_SHOCKS.md` for the formulas and design.

最后一条命令是显式开启的绝对冲击集，独立于 13,431 核心网格；公式与设计见 `ABSOLUTE_SHOCKS.md`。

## 5. Inputs, units and conventions / 输入、单位与口径

- **Valuation date:** `YYYY-MM-DD`; every expiry must be after it. `tau = calendar days / 365` (ACT/365). Expired contracts raise an error or are excluded from valuation, never assigned a negative DTE.
- **Spots:** index points. **Futures quotes:** index points per contract. **Multipliers:** IH/IF 300 CNY/point; IC/IM 200 CNY/point. Verify the real contract multiplier, last trading day and settlement convention before live use.
- **FX:** USDCNY, default 6.7. All P&L is computed in CNY first and divided by FX once. FX is fixed inside each scenario.
- **Lots:** long positive, short negative; loss is negative P&L; stress loss = max(0, −P&L). Futures lot conversion uses the futures base price × multiplier, never the spot index.
- **Basis:** annualized relative basis `a = (F/S − 1)/tau`; implied Borrow `b = −a`; simplified model `F = S × (1 − b × tau)`. Positive b means a discount (期货贴水); a rise in b lowers the model futures price. This is not the actual stock-borrow fee and must not be used as the cash cost of shorting spot.
- **Delta Bias:** default definition is `target net USD Delta / absolute USD notional of the spot leg`. +5% keeps 5% of the spot-leg notional as net long. A fixed USD Delta is an alternative mode and cannot be combined with the percentage in one run. Cross-index or non-replicating baskets need user-supplied index exposure or beta; otherwise results are labelled proxy.
- **Units:** CSV columns end in `_usd`, `_cny`, `_pct`, `_bp`, `_points`; the screen labels USD/CNY explicitly. 1 bp = 0.0001. Percent, percentage point, bp and index point are never mixed without a unit suffix.

- **估值日：** `YYYY-MM-DD`；所有到期日必须晚于估值日。`tau = 日历天数 / 365`（ACT/365）。已到期合约报错或从估值中排除，绝不赋予负 DTE。
- **现货：** 指数点。**期货报价：** 每张合约指数点。**乘数：** IH/IF 300 元/点；IC/IM 200 元/点。实盘前必须核验真实合约乘数、最后交易日与交割口径。
- **汇率：** USDCNY，默认 6.7。所有损益先以 CNY 计算，再只除一次 FX。每个情景内 FX 固定。
- **手数：** 多正空负；亏损为负 P&L；压力损失 = max(0, −P&L)。期货手数换算使用期货基准价 × 乘数，绝不用现货点位代替。
- **基差：** 年化相对基差 `a = (F/S − 1)/tau`；隐含 Borrow `b = −a`；简化模型 `F = S × (1 − b × tau)`。b 为正表示贴水；b 上升会压低模型期货价。这不是实际借券费，不能用来计算现货融券现金成本。
- **Delta Bias：** 默认定义为“目标净 USD Delta / 现货腿绝对 USD 名义本金”。+5% 表示保留现货腿名义的 5% 净多头。固定 USD Delta 是另一模式，不能与百分比同时使用。跨指数或非复制股票篮子需要用户提供指数暴露或 β，否则结果标记为代理。
- **单位：** CSV 列名以 `_usd`、`_cny`、`_pct`、`_bp`、`_points` 结尾；屏幕明确标注 USD/CNY。1 bp = 0.0001。百分比、百分点、bp、指数点均带单位后缀，不混用。

## 6. Pricing, revaluation and attribution / 定价、重估与归因

With a same-snapshot market quote, the stress price is bridged from the observed base:

```
F_stress = F_market + [F_model(S_stress, b_stress, tau) − F_model(S_base, b_base, tau)]
```

This guarantees exactly zero P&L on every leg under a zero shock. Without a quote, the model price is the base and is labelled `MODEL`. The tool checks positive base and stressed prices; an impossible shock is an error or an explicit not-run record, never a silent floor.

同快照有市场报价时，受压价格以观察基准桥接：

```
F_stress = F_market + [F_model(S_stress, b_stress, tau) − F_model(S_base, b_base, tau)]
```

这保证零冲击下每条腿损益严格为零。没有报价时以模型价为基准并标记 `MODEL`。工具检查基准价与受压价为正；不合理冲击会报错或进入未运行清单，绝不静默截断。

Factor channels are kept separate: spot return, basis level (annualized pp), spot-relative basis (bp), absolute/relative Borrow (bp or % of b), term structure (annualized pp), financing (bp), securities-lending adjustment (bp), dividends, residual basis (points), direct futures points and convergence. A full revaluation is authoritative; single-factor attribution plus an explicit interaction term reconciles to the full P&L. Direct futures shocks, composite basis shocks and underlying-factor shocks are never summed without de-overlapping.

因子通道独立呈现：现货收益、基差水平（年化百分点）、相对现货基差（bp）、绝对/相对 Borrow（bp 或 b 的百分比）、期限结构（年化百分点）、融资利率（bp）、融券调整（bp）、股息、剩余基差（点）、直接期货点数和收敛。全量重估为准；单因子归因加显式交互项与总损益对账。直接期货冲击、综合基差冲击与底层因子冲击未经脱重不相加。

## 7. Scenario library / 情景库

`config/scenarios.json` is editable without code changes.

- **Core 16-contract grid:** 11 spot shapes × 11 basis shapes × (1 zero curve + 22 term shapes × 5 cross-index patterns) = **13,431** scenarios. Shapes include neutral, parallel ±10%, small-cap-led, large-cap-led, rotations, crash, squeeze, isolated index moves, basis level, term steepeners/flatteners, butterflies, roll crowding, quarter mismatch, local tenor moves and cross-index amplification/divergence.
- **Opt-in absolute borrow group:** **195** scenarios, selected with `--scenario-set absolute`. Spot is a relative % return; Borrow is an absolute annualised bp change. Components: 8 spot shapes × 12 parallel Borrow shocks = 96; 6 relative-Borrow shocks × 3 focus spots = 18; 8 tenor-shaped Borrow shocks × 3 = 24; 11 index-specific Borrow shocks × 3 = 33; 8 spot-relative basis shocks × 3 = 24. This group does not change the 13,431 core count.
- **Extensions:** isolated index shocks, spot-relative basis bp families, direct futures point shocks (with optional spot scaling), financing, short-adjustment, dividend changes/migrations, residual basis, M1 convergence, joint stress packages, 120 two-leg spread pairs (both directions, three intensities), and two 5^4 five-state grids.
- **Counts:** 13,431 core; 70 default extensions → 13,501; +720 pairs → 14,221; +1,250 grids → 14,751; everything → 15,471. `--include-pairs` and `--include-grids` opt in to the larger sets. No 5^16 enumeration is attempted.
- **Strength:** default 1×; `--severity` supports 0.5/1/1.5/2/3. Manual and single-leg overrides live in `manual` scenarios and custom legs.

`config/scenarios.json` 可直接编辑，无需改代码。

- **核心 16 合约网格：** 11 个 Spot 形状 × 11 个 Basis 形状 ×（1 条零曲线 + 22 个期限形状 × 5 个跨指数模式）= **13,431** 个情景。形状包括中性、平行 ±10%、小盘主导、大盘主导、轮动、崩盘、逼空、单指数冲击、基差水平、期限陡峭/平坦、蝶式、换月拥挤、季月错位、单期限局部冲击，以及跨指数放大/分化。
- **可选绝对 Borrow 组：** 共 **195** 个情景，用 `--scenario-set absolute` 开启。Spot 用相对百分比；Borrow 用绝对年化 bp 变化。组成：8 个 Spot × 12 个平行 Borrow = 96；6 个相对 Borrow × 3 个焦点 Spot = 18；8 个期限型 Borrow × 3 = 24；11 个单指数 Borrow × 3 = 33；8 个相对现货基差 × 3 = 24。该组不改变核心 13,431。
- **扩展：** 单指数冲击、相对现货 bp 基差族、直接期货点数冲击（可选按现货比例缩放）、融资、融券调整、股息变化/迁移、剩余基差、M1 收敛、联合压力包、120 个两腿价差对（双向、三档强度），以及两个 5^4 五状态网格。
- **数量：** 核心 13,431；默认扩展 70 → 13,501；加价差对 720 → 14,221；加网格 1,250 → 14,751；全开 → 15,471。`--include-pairs` 与 `--include-grids` 显式开启更大集合。不做 5^16 暴力枚举。
- **强度：** 默认 1×；`--severity` 支持 0.5/1/1.5/2/3。手动组合与单腿覆盖放在 `manual` 情景和自定义腿中。

## 8. Reverse sizing / 反向规模

For a fixed-ratio futures template, P&L is linear in packs, so the continuous benchmark is `limit / worst_loss_per_pack`. The tool then verifies the floor and nearby integer packs by full revaluation on the original scenario set; each candidate must pass the loss limit and every supplied constraint. Spot hedges and dollar-neutral templates round futures lots, which can break monotonicity, so they use a bounded scan around the continuous point rather than binary search.

Given a limit, the result reports: continuous theoretical scale and gross, verified integer packs, all leg lots, actual worst loss and remaining budget, the binding scenario, the next failed size and its reason, and every constraint that was not supplied. If worst loss per pack is zero, the answer is “not binding under this scenario set”, not infinite size. If no positive candidate passes, the answer is “no feasible size”.

对固定比例期货模板，损益对包数线性，连续理论上限 = `限额 / 每包最坏损失`。工具随后用原始全量情景重估向下取整及邻近整数包，每个候选都必须通过损失限额与全部已提供约束。现货套保和美元中性模板会取整期货手数，可能破坏单调性，因此在连续点附近做有界扫描，不使用二分。

给定限额，结果报告：连续理论规模与 gross、已验证整数包数、各腿手数、实际最坏损失与剩余预算、约束情景、下一档失败规模及原因，以及所有未提供的约束。若每包最坏损失为零，回答是“本情景集下风险限额未约束”，而不是无限规模；若没有正数候选通过，回答是“无法判断/无可行规模”。

## 9. Historical replay / 历史回放

Input can be wide (`date,spot_IH..spot_IM,borrow_IH_1M..borrow_IM_9M,...`) or long (`date,index,node,spot,borrow,...`). Each date has one valuation time. Node columns are 30/60/90/180/270 calendar days, labelled 1M/2M/3M/6M/9M. Sources, price type, units and interpolation flags are preserved.

The main replay uses one joint window per start/end: `SpotReturn = S_end/S_start − 1` for all four indices and `Δb = b_end − b_start` for all tenors. Fixed-node Δb is mapped to today's actual DTE by linear interpolation under the configured day convention; outside coverage the default is no extrapolation, and flat/nearest extrapolation must be explicitly selected and is reported separately. Missing required nodes skip the window with a reason; no zero fill and no synthetic front-month continuation.

Default windows are 1/5/10 trading days, plus named events (2015 volatility, 2016 circuit breaker, 2020 pandemic, 2022 drawdown, early-2024 microcap stress). Current DTE, positions and FX are frozen. If a path crosses expiry and no roll/delivery rule is supplied, the cross-expiry path is not computed. The output ranks the worst 1–10 windows by USD loss, with run/skip counts, dates, mapping ratio and main loss leg.

输入支持宽表（`date,spot_IH..spot_IM,borrow_IH_1M..borrow_IM_9M,...`）或长表（`date,index,node,spot,borrow,...`）。每个日期对应一个估值时点。节点列为 30/60/90/180/270 日历天，标记 1M/2M/3M/6M/9M。来源、价格类型、单位与插值标记均保留。

主回放对每个起止日使用同一联合窗口：四个指数 `SpotReturn = S_end/S_start − 1`，各期限 `Δb = b_end − b_start`。固定节点 Δb 按配置的天数约定线性插值映射到今天实际 DTE；超出覆盖默认不外推，平坦/最近点外推必须显式选择并单独报告。缺少必要节点的窗口带原因跳过；不填零、不用主力连续合约补造。

默认 1/5/10 个交易日窗口，并支持命名事件（2015 异常波动、2016 熔断、2020 疫情、2022 下跌、2024 年初小微盘压力）。当前 DTE、持仓与 FX 冻结。若路径跨到期且没有换月/交割规则，不计算跨期损益。输出按 USD 损失排序最差 1–10 个窗口，并报告运行/跳过数量、日期、映射比例与主损失腿。

## 10. Outputs / 输出

Forward artifacts:

- `summary.csv` — one-row headline: snapshot, worst loss, margin, fees, cost/execution stress.
- `scenario_results.csv` — every scenario's P&L, loss, factor totals.
- `top10.csv` — worst ten, deterministic tie-break by scenario id.
- `legs_worst.csv`, `legs_top10.csv` — per-leg base/stress prices, quantity, P&L.
- `attribution_worst.csv`, `attribution_legs_worst.csv` — factor and leg attribution.
- `config_used.json`, `config_digest.json`, `inputs_manifest.json` — effective config and SHA-256 audit trail.
- `history_summary.csv` — historical windows used/skipped.
- `screen_summary.txt` — human-readable English screen summary.

Reverse artifacts: `sizing.csv` (including `borrow_mv_usd`, `borrow_bpv_usd_per_bp`, `worst_borrow_reval_usd`, `worst_borrow_approx_usd`), `sizing_candidates.csv`, `sizing_config_used.json`, `sizing.html`, `screen_summary.txt`.

正向产物：`summary.csv`（快照、最坏损失、保证金、费用、成本/执行压力）、`scenario_results.csv`（全部情景损益）、`top10.csv`（最差十个，情景 ID 确定性排序）、`legs_worst.csv`/`legs_top10.csv`（逐腿基准/受压价、手数、损益）、`attribution_worst.csv`/`attribution_legs_worst.csv`（因子与逐腿归因）、`config_used.json`/`config_digest.json`/`inputs_manifest.json`（生效配置与 SHA-256 审计）、`history_summary.csv`（历史窗口使用/跳过）、`screen_summary.txt`（英文屏幕摘要）。

反向产物：`sizing.csv`（含 `borrow_mv_usd`、`borrow_bpv_usd_per_bp`、`worst_borrow_reval_usd`、`worst_borrow_approx_usd`）、`sizing_candidates.csv`、`sizing_config_used.json`、`sizing.html`、`screen_summary.txt`。

## 11. Configuration files / 配置文件

- `config/market.json` — default snapshot, actual expiries, spots, 16 futures quotes, Borrow curves, multipliers, costs, margin, execution assumptions, fundamental factors.
- `config/strategies.json` — explicit templates and generator rules.
- `config/scenarios.json` — spot/basis/term/cross shapes, extensions, historical settings, sizing limits.
- `templates/` — blank history/quote/custom CSV templates and a strategy catalog.
- `data/synthetic_history.csv` — labelled synthetic history used only for demonstration.

- `config/market.json` — 默认快照、实际到期日、现货、16 个期货报价、Borrow 曲线、乘数、费用、保证金、执行假设、底层因子。
- `config/strategies.json` — 显式模板与生成规则。
- `config/scenarios.json` — Spot/Basis/Term/跨指数形状、扩展、历史设置、规模限制。
- `templates/` — 空历史/报价/自定义 CSV 模板与策略目录。
- `data/synthetic_history.csv` — 仅用于演示的带标记合成历史。

## 12. Tests and validation / 测试与验证

The suite is standard-library `unittest` only:

```powershell
python -m unittest discover -v
node tests\dashboard_smoke.js
```

The Python suite covers: zero shock zero P&L on every leg; one-time USD/CNY conversion; Borrow increase lowering the model futures price; ACT/365 and expired contracts; the IF multiplier-300 negative-butterfly case with CNY 3,600,000 loss; the independent ±40-point box with CNY 4,800,000 loss; the 15-point Q1→Q2 dividend migration with −CNY 450,000 P&L; exactly 13,431 core scenarios; the 195 absolute Borrow/basis scenarios; BPV sign and relative-Borrow conversion; Top-10 ordering/ties; Δb direction; interpolation, missing-node skip and no-extrapolation; expiry crossing; roll old/target roles; integer sizing never over the limit; empty portfolio and zero-loss boundary; and all non-custom templates building.

测试分两部分：Python 用标准库 `unittest`，HTML 面板模型用 `node tests\dashboard_smoke.js`（10 项）。Python 覆盖：零冲击逐腿零损益；USD/CNY 只转换一次；Borrow 上升压低简化期货价；ACT/365 与到期合约；IF 乘数 300、负蝶式点差损失 CNY 3,600,000；±40 点独立盒子损失 CNY 4,800,000；15 点股息从 Q1 移至 Q2 损益 −CNY 450,000；核心情景恰为 13,431；195 个绝对 Borrow/基差情景；BPV 符号与相对 Borrow 换算；Top 10 排序与并列；Δb 方向；插值、缺档跳过与不外推；到期跨越；换月原仓/目标仓角色；整数规模不越限；空组合与零损失边界；全部非自定义模板可构建；自定义现货 β 放大损益；现货亏损不产生期货保证金缺口。

Validation record (this machine): Windows 11, Intel i7-8700, Python 3.14.6, **26 tests passed in 1.129 s**; the same 26 tests also pass under Python 3.12 (1.189 s). No Python 3.6 interpreter is installed on this machine; the source avoids 3.7+ syntax and library features, but execution under an actual 3.6.10 runtime is **not verified here**. See `RESULTS.md` for commands, exact numbers and unverified limits.

本机验证记录：Windows 11、Intel i7-8700、Python 3.14.6，**26 个测试全部通过，用时 1.129 秒**；同一套 26 个测试在 Python 3.12 下也通过（1.189 秒）。本机未安装 Python 3.6 解释器；源码避免 3.7+ 语法与库特性，但**未在真实 3.6.10 运行时验证**。完整命令、精确数字与未验证限制见 `RESULTS.md`。

## 13. Limitations / 限制

- All shipped prices, Borrow curves, quotes and historical data are synthetic. Synthetic is not historical observation and must not be presented as market data.
- The model is a simplified carry/basis model, not a full term-structure or funding model. It does not model stock-borrow recall, intraday liquidity, delivery failure, exchange rule changes, taxes or financing cash flows beyond the configured fields.
- Margin gap uses configured initial margin, futures P&L only and available margin. Spot unrealized P&L is not treated as futures-account cash; the default available margin is zero, so the gap is an upper-bound liquidity indicator, not a broker statement. Fees are reported but not deducted when `costs.apply_in_stress` is false.
- Cross-index hedges are proxies unless the user supplies per-leg beta/index exposure. A small cross-index basis difference can make the reported Delta Bias deviation large.
- Reverse sizing is a risk-limit feasibility result, not executable capacity. It ignores market impact/ADV unless `--adv-contracts` and `--liquidation-days` are supplied, and ignores broker position limits unless configured.
- Historical results depend on the input coverage. Windows with missing nodes are skipped; flat extrapolation is an assumption, not data. The default current M1 has DTE 14, below the 30-day first node, so some mapping is explicitly extrapolated.
- No intraday replay, no order routing, no P&L attribution to actual execution, no tax/accounting treatment.
- `time_decay_crossing` exists as a helper but no CLI time-decay path is exposed; cross-expiry historical paths without roll rules are not computed.
- The optional `--include-grids`/`--include-pairs` sets are enumeration/box results, not proofs of a global worst case. The analytic 16-leg independent box is exact only for linear pure-futures P&L.

- 所有随附价格、Borrow 曲线、报价与历史数据均为合成数据。合成不等于历史观察，不得当作市场数据展示。
- 模型是简化的 carry/基差模型，不是完整期限结构或融资模型。除配置字段外，不建模融券召回、盘中流动性、交割失败、交易所规则变化、税费或融资现金流。
- 保证金缺口使用配置初始保证金、**仅期货损益**与可用保证金。现货未实现损益不被当作期货账户现金；默认可用保证金为零，因此缺口是流动性上界指标，不是经纪商账单。`costs.apply_in_stress` 为 false 时费用只展示、不扣减。
- 跨指数套保在用户未提供逐腿 beta/指数暴露时为代理。较小的跨指数基差差异可能使报告的 Delta Bias 偏差显得很大。
- 反向规模是风险限额可行性结果，不是可成交容量。未提供 `--adv-contracts` 与 `--liquidation-days` 时忽略市场冲击/ADV，未配置时不考虑经纪商持仓限额。
- 历史结果取决于输入覆盖。缺节点的窗口跳过；平坦外推是假设而非数据。默认当前 M1 的 DTE 为 14，低于 30 天首节点，因此部分映射为显式外推。
- 不做盘中回放、不发送订单、不把损益归因到实际执行，也不处理税务/会计口径。
- `time_decay_crossing` 仅作为辅助函数存在，未暴露 CLI 时间衰减路径；没有换月规则时不计算跨到期历史路径。
- `--include-grids`/`--include-pairs` 是枚举/盒子结果，不是全局最坏证明。16 腿独立盒子解析上界仅对线性纯期货损益精确。

## 14. File map / 文件结构

```
if_futures_stress/
  ifstress/
    __init__.py  __main__.py  cli.py  config.py
    pricing.py  scenarios.py  valuation.py  strategies.py
    historical.py  sizing.py  report.py  utils.py
  config/
    market.json  strategies.json  scenarios.json
  templates/
    README.md  history_wide_template.csv  history_long_template.csv
    quotes_template.csv  custom_portfolio_template.csv
    custom_portfolio_example.json  strategy_catalog.csv
  data/
    README.md  synthetic_history.csv
  examples/
    README.md
  dashboard/
    index.html  README.md  screenshot.png
  excel/
    CSI_Futures_Stress_Dashboard.xlsm  README.md  screenshot.png
    part1.bas  part2.bas  part3.bas  StressDashboard.bas
    StressDashboard_run.bas  dashboard.pdf  inputs.pdf  scenarios_export.csv
  tests/
    __init__.py  test_acceptance.py  dashboard_smoke.js
  outputs/
    example_hypothetical_forward/  example_historical_forward/
    example_hypothetical_reverse/  example_combined_reverse/
    validation/
  README.md  RESULTS.md  CODE_SUMMARY.md  python_source_bundle.txt
  MOVE_TO_ANOTHER_PC.md  ABSOLUTE_SHOCKS.md
```

## 15. Compliance / 合规说明

This is a research and risk-analysis tool. It does not provide investment advice, does not guarantee future results and does not constitute an offer or solicitation. Users are responsible for verifying contract specifications, market data licenses, exchange rules and their own risk limits before any live use.

本项目是研究与风险分析工具，不提供投资建议，不保证未来结果，不构成要约或招揽。任何实盘使用前，用户有责任核验合约规格、行情数据授权、交易所规则及自身风险限额。
