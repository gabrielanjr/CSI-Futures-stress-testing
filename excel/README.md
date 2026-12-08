# CSI Futures Stress Lab — Excel VBA Dashboard / Excel VBA 面板

**English** — A self-contained Excel workbook for manual what-if stress testing of A-share index futures. Positions are entered as **USD notional**, not lots; the workbook computes **stock + futures net delta** and applies spot shocks to that net delta. It mirrors the model-price logic of the Python CLI and the standalone HTML dashboard, but runs entirely inside Excel with VBA. No Python, server, internet connection or external data feed is required.

**中文** — 一个自包含的 Excel 工作簿，用于 A 股股指期货的手动 what-if 压力测试。持仓以 **USD 名义本金**输入，不输入手数；工作簿自动计算 **股票 + 期货的净 Delta**，并把现货冲击施加在净 Delta 上。它复刻 Python CLI 与独立 HTML 面板的模型价逻辑，但完全在 Excel + VBA 内运行，不需要 Python、服务器、网络或外部行情源。

![Excel dashboard](screenshot.png)

---

## 1. Quick start / 快速开始

**English**

1. Open `CSI_Futures_Stress_Dashboard.xlsm` in Microsoft Excel with VBA support.
2. If Excel shows a yellow security bar, click **Enable Content**. Macros are used only for the workbook's own buttons; there are no network calls.
3. Go to the **Inputs** sheet and edit the yellow cells: valuation date, expiries, spots, Borrow, **stock inventory (USDm)** and **index futures notional (USDm)**.
4. Go to the **Dashboard** sheet, choose **Mode**, **Preset**, **Cross** and **Severity**, then click **Run stress**.
5. Click any row in the **Worst 10** table to show that scenario in the selected panel, matrix, leg detail and curves.
6. **Export CSV** writes `scenarios_export.csv` next to the workbook.

If the file was downloaded from the internet and Windows blocks it, right-click the file → **Properties** → **Unblock**, or run:

```powershell
Unblock-File .\CSI_Futures_Stress_Dashboard.xlsm
```

**中文**

1. 用支持 VBA 的 Microsoft Excel 打开 `CSI_Futures_Stress_Dashboard.xlsm`。
2. 如出现黄色安全提示，点击 **启用内容 / Enable Content**。宏只用于本工作簿按钮，不访问网络。
3. 进入 **Inputs** 表，修改黄色单元格：估值日、到期日、现货、Borrow、**股票库存（USDm）**、**股指期货名义本金（USDm）**。
4. 进入 **Dashboard** 表，选择 **Mode**、**Preset**、**Cross**、**Severity**，点击 **Run stress**。
5. 点击 **Worst 10** 中任意一行，右侧选中情景、损益矩阵、腿明细与曲线同步更新。
6. **Export CSV** 会在工作簿同目录写出 `scenarios_export.csv`。

如果文件来自网络并被 Windows 锁定：右键文件 → **属性** → 勾选 **解除锁定**，或运行上面的 `Unblock-File`。

---

## 2. Inputs / 输入

### 2.1 What you type / 手动输入

Edit the yellow cells on **Inputs**. All positions are signed USD notional in millions.

在 **Inputs** 表修改黄色单元格。所有持仓都是带符号的 USD 名义本金，单位百万美元。

| Field | Cell / area | Unit | Meaning |
|---|---|---|---|
| Valuation date | `C3` | date | Today; ACT/365 |
| FX USD/CNY | `C4` | CNY per USD | Fixed in all scenarios |
| Stress loss limit | `C5` | USD | Used for limit utilisation |
| Expiries M1/M2/Q1/Q2 | `B9:E9` | date | Actual contract maturity |
| Spots IH/IF/IC/IM | `B10:E10` | index points | Current spot |
| Borrow 4×4 | `B14:E17` | % per annum | Positive = futures discount; `b = −annualised basis` |
| Stock inventory | `B21:B24` | USDm | Signed: long +, short − |
| Index futures notional | `B28:E31` | USDm | Signed: long +, short −; rows IH/IF/IC/IM, columns M1/M2/Q1/Q2 |
| Manual spot shocks | `B60:E60` | % | Per-index relative return; only in `Manual` mode |
| Manual Borrow shocks | `B61:E61` | bp | Per-index annualised Δb, applied across the four tenors; only in `Manual` mode |

**Do not type lots.** Lots are a reference calculation only. The fixed multipliers are IH/IF 300 CNY/point and IC/IM 200 CNY/point. Contract months are **not guessed** from the valuation date; enter actual expiries.

**不要输入手数。** 手数只是参考换算，不进入引擎。乘数固定：IH/IF 300 CNY/点，IC/IM 200 CNY/点。合约月份不按估值日猜测，必须输入实际到期日。

### 2.2 Automatic net delta / 自动净 Delta

| Field | Area | Formula |
|---|---|---|
| Futures total per index | `F28:F31` | `SUM(B28:E31)` |
| Net delta USDm | `D35:D38` | `stock inventory + futures notional` |
| Net delta bias | `E35:E38` | `net delta / ABS(stock inventory)`; `0` if stock is zero |
| Net delta USD (total) | Dashboard `I9` | sum of the four net deltas |
| Net bias (total) | Dashboard `K9` | total net delta / total absolute stock inventory |

For example, IF stock inventory `+10.00` USDm and IF futures notional `M1 −4.00`, `M2 −5.00` gives net delta `+1.00` USDm and net bias `+10.0%`. Spot P&L is then `+1.00m × spot return`, not `10.00m × spot return`.

例如 IF 股票库存 `+10.00` USDm，IF 期货 M1 `−4.00`、M2 `−5.00`，则净 Delta 为 `+1.00` USDm，净 Bias 为 `+10.0%`。现货损益按 `+1.00m × 现货收益` 计算，而不是按 `10.00m` 计算。

### 2.3 Lots table / 手数换算表

`A41:F57` is a **reference-only** table:

`exact lots = futures notional USDm × 1,000,000 / (multiplier × base futures price)`

It shows index, tenor, base futures price, multiplier, exact lots and rounded lots. It is **not an input** and the engine does not use it.

`A41:F57` 是**只读参考表**：

`精确手数 = 期货名义 USDm × 1,000,000 / (乘数 × 基准期货价)`

表内显示指数、期限、基准期货价、乘数、精确手数与四舍五入手数。它**不是输入**，引擎不读这张表。

---

## 3. Dashboard controls / 面板控制

**English**

- **Mode**
  - `Relative`: `Δb = b0 × relative shock × cross × severity`. `−100%` halves Borrow; `+100%` doubles it.
  - `Absolute`: `Δb = absolute bp / 10,000 × cross × severity`. Example `+50 bp` raises Borrow by 50 bp.
  - `Basis`: shock is a **spot-relative futures basis** `q` in bp; per leg `Δb = −q / 10,000 / τ`, so the same `q` produces a larger annualised Borrow move on a short-dated contract.
  - `Manual`: one scenario using the manual spot % and manual Borrow bp rows.
- **Preset**: `ALL` or one named shock.
- **Cross**: same direction, small-cap amplified, large-cap amplified, large/small divergence, IM-only.
- **Severity**: 0.5×, 1×, 1.5×, 2×, 3×.
- **Run stress**, **Reset**, **Export CSV**.
- **Worst 10**: ranked by full P&L, ascending; click a row to drill down.
- **Selected scenario**: P&L, loss, BPV, spot factor, Borrow factor, interaction, residual, worst Δb.
- **P&L matrix**: index × tenor, plus a **Stock** column and a total column.
- **Borrow curves**: base vs stressed annualised Borrow for all four indices.
- **LegDetail** sheet: 20 rows (4 stock + 16 futures), base/stress price, Δb, notional, BPV, P&L and factor split.

**中文**

- **Mode**
  - `Relative`：`Δb = b0 × 相对冲击 × cross × severity`。`−100%` 表示 Borrow 减半，`+100%` 表示翻倍。
  - `Absolute`：`Δb = 绝对 bp / 10,000 × cross × severity`。例如 `+50 bp` 表示 Borrow 上升 50 bp。
  - `Basis`：冲击是**现货相对期货基差** `q`（bp）；逐腿 `Δb = −q / 10,000 / τ`，因此同一个 `q` 在近月合约上折算出的年化 Borrow 变动更大。
  - `Manual`：用手动现货 % 与手动 Borrow bp 生成一条情景。
- **Preset**：`ALL` 或单个冲击名。
- **Cross**：同向、小盘放大、大盘放大、大小盘分化、仅 IM。
- **Severity**：0.5×、1×、1.5×、2×、3×。
- **Run stress**、**Reset**、**Export CSV**。
- **Worst 10**：按全量 P&L 升序排名；点击行可下钻。
- **Selected scenario**：P&L、损失、BPV、现货因子、Borrow 因子、交互项、残差、最坏 Δb。
- **P&L matrix**：指数 × 期限，另有 **Stock** 列与合计列。
- **Borrow curves**：四个指数的基准与受压年化 Borrow 曲线。
- **LegDetail**：20 行（4 行股票 + 16 行期货），基准/受压价、Δb、名义本金、BPV、P&L 与因子拆分。

---

## 4. Scenario counts / 情景数量

| Mode | Grid | Count |
|---|---|---:|
| Relative Borrow | 11 spot × (1 zero + 10 relative × 5 cross) | 561 |
| Absolute Borrow | 11 spot × (1 zero + 14 absolute × 5 cross) | 781 |
| Basis bp → Borrow | 11 spot × (1 zero + 8 basis × 5 cross) | 451 |
| Manual | one scenario | 1 |

Zero shock appears once per spot shape; cross shapes are not duplicated under zero shock. These are **research settings, not market forecasts**.

零冲击在每个现货形状下只出现一次；零冲击下不重复展开 cross。所有幅度都是**研究设定，不是市场预测**。

---

## 5. Formulas / 公式

All dates use ACT/365: `τ = (expiry − valuation date) / 365`. All values are model prices; there is no quote bridge in this workbook.

所有日期按 ACT/365：`τ = (到期日 − 估值日) / 365`。全部为模型价，本工作簿不含报价桥接。

```
F0(i,j) = S0(i) × (1 − b0(i,j) × τ(j))
F1(i,j) = S0(i) × (1 + spot(i)) × (1 − (b0(i,j) + Δb(i,j)) × τ(j))

net delta USDm(i) = stock USDm(i) + Σ_j futures notional USDm(i,j)
spot P&L USD(i)  = net delta USDm(i) × 1,000,000 × spot(i)
borrow P&L USD    = −Σ futures notional USDm(i,j) × 1,000,000 × τ(j) × Δb(i,j)
total P&L USD     = spot P&L + borrow P&L
BPV USD/bp        = −Σ futures notional USDm(i,j) × 1,000,000 × τ(j) / 10,000
```

For the leg detail, each futures leg is split into:

```
spot        = futures notional × 1,000,000 × spot
borrow      = −futures notional × 1,000,000 × τ × Δb
P&L         = spot + borrow
```

The sum of the four stock legs and sixteen futures legs equals `net delta × spot + borrow`. There is no separate interaction term because spot is applied to net delta and Borrow to futures notional linearly.

股票四条腿与期货十六条腿之和，等于 `净 Delta × 现货收益 + Borrow 损益`。因为现货只作用于净 Delta、Borrow 只作用于期货名义，所以没有单独的交互项。

`BPV × Δb` is a first-order proxy; the P&L card uses the full model revaluation.

`BPV × Δb` 只是一阶近似；P&L 卡片使用完整模型重估。

---

## 6. Units and accounting / 单位与口径

**English**

- All Dashboard P&L, notional, BPV and limit values are **USD**; `Scenarios` also shows `PnL_CNY`.
- Stock inventory and futures notional are **USD millions (USDm)**, signed. They are not CNY and not lots.
- Gross USD = `sum(abs(stock) + abs(futures))`; futures USD = signed sum of futures notional; net delta USD = stock + futures.
- Long is positive, short is negative. Loss is `max(0, −P&L)`.
- 1 bp = 0.0001 = 1 basis point; 1 percentage point = 100 bp.
- Borrow is an annualised rate in percent. A positive Borrow shock raises `b` and lowers the model futures price.
- Spot shocks are relative returns `S1 = S0 × (1 + spot%)`; they are applied to net delta, not to gross stock or gross futures.
- FX is fixed across scenarios; CNY = USD × FX.
- The workbook does **not** model margin calls, fees, financing cash, dividends, roll execution or liquidation.

**中文**

- Dashboard 上的 P&L、名义本金、BPV、限额均为 **USD**；`Scenarios` 表另列 `PnL_CNY`。
- 股票库存与期货名义本金均为 **百万美元（USDm）**，带符号；不是人民币，也不是手数。
- Gross USD = `Σ(|股票| + |期货|)`；Futures USD = 期货名义带符号求和；Net delta USD = 股票 + 期货。
- 多仓为正、空仓为负；损失为 `max(0, −P&L)`。
- 1 bp = 0.0001；1 个百分点 = 100 bp。
- Borrow 是年化百分数；Borrow 上升会压低模型期货价。
- 现货冲击是相对收益 `S1 = S0 × (1 + spot%)`，作用在净 Delta 上，不是总股票或总期货。
- FX 在情景内固定；CNY = USD × FX。
- 不建模保证金追缴、费用、融资现金流、股息、换月执行或强平。

---

## 7. Validation actually run / 实际验证

Environment: Windows 11, Microsoft Excel 16.0 (Chinese UI), VBA, Python 3.14.6 for external COM build/PDF.

| Check | Result |
|---|---|
| Relative grid | 561 rows; top `relative:crash:m100:large_amp`, P&L USD −225,164 (spot −180,000, Borrow −45,164) |
| Absolute grid | 781 rows; top `absolute:crash:m800:large_amp`, P&L USD −252,877 |
| Basis grid | 451 rows; top `basis:crash:qp400:large_amp`, P&L USD −630,000 |
| Manual zero shock | 1 row; P&L 0, loss 0 |
| Manual IF +50 bp | 1 row; P&L USD +3,644 (net futures short; BPV USD 72.88) |
| Net delta table | IF stock 10.00, futures −9.00, net +1.00 USDm, bias 10.00% |
| Lots table | Reference only; exact and rounded lots populated from base futures price |
| Worst-10 drill-down | Click rank 2 updates selected scenario |
| Export | `scenarios_export.csv`, 562 lines including header |
| Reset | Rebuilds 561 relative scenarios |
| Reopen | Workbook reopened, status and globals restored, event drill-down works |

The shipped workbook was rebuilt, saved, closed and reopened to verify globals, selection event and saved formats. A clean PDF export is `dashboard.pdf`; a clean image is `screenshot.png`.

交付的工作簿经过重建、保存、关闭、重开，验证了全局引用、选择事件与保存格式。干净的面板 PDF 为 `dashboard.pdf`，图片为 `screenshot.png`。

---

## 8. Differences from the Python CLI / 与 Python CLI 的区别

**English** — This workbook is a **model-price what-if dashboard**, not a replacement for the Python risk engine. It does **not** include:

- market-quote anchoring (`F_market + [F_model(stress) − F_model(base)]`);
- historical replay;
- fees, margin calls, available margin, liquidation or execution stress;
- dividend buckets or fundamental financing/short-adjustment curves;
- reverse sizing / loss-limit-to-size search;
- real historical data or live quotes.

Use the CLI for those. The Excel and HTML tools are for fast manual checks and communication; the Python CLI is the authoritative analytics engine.

**中文** — 本工作簿定位为**模型价 what-if 面板**，不是 Python 风险引擎的替代品。它**不包含**：

- 市场报价锚定（`F_market + [F_model(stress) − F_model(base)]`）；
- 历史回放；
- 费用、保证金追缴、可用保证金、强平或执行压力；
- 股息桶、融资/融券调整曲线；
- 反向规模（给定损失上限反求规模）；
- 真实历史数据或实时行情。

这些请使用 CLI。Excel 与 HTML 面板用于快速手动检查与沟通；Python CLI 是权威分析引擎。

---

## 9. Files / 文件

| File | Purpose |
|---|---|
| `CSI_Futures_Stress_Dashboard.xlsm` | Ready-to-use workbook (VBA included) |
| `part1.bas`, `part2.bas`, `part3.bas` | Editable VBA source in three parts |
| `StressDashboard.bas` | Combined source with `Attribute VB_Name = "modStress"` |
| `StressDashboard_run.bas` | Combined source without the attribute, for `CodeModule.AddFromString` |
| `screenshot.png` | Dashboard preview |
| `dashboard.pdf` | One-page Dashboard PDF |
| `inputs.pdf` | One-page Inputs PDF |
| `scenarios_export.csv` | Example CSV export (562 rows) |

**中文** — 文件说明见左表。`part*.bas` 是可编辑源码；`StressDashboard.bas` 是合并后的标准模块文件；`StressDashboard_run.bas` 供 COM 注入使用。

---

## 10. Rebuild (developers) / 二次构建（开发者）

**English**

1. Open the `.xlsm`, press `Alt+F11`.
2. Import `StressDashboard.bas` as a standard module named `modStress` (or replace the existing module code).
3. Run `BuildWorkbook` from the VBA Immediate Window:
   ```vb
   BuildWorkbook
   ```
   Rebuild sheets without running a stress test:
   ```vb
   BuildWorkbook True
   ```
4. Save as `.xlsm`.

The shipped workbook already contains the Dashboard `Worksheet_SelectionChange` event used for click drill-down. If you rebuild on a machine with **Trust access to the VBA project object model** disabled, VBA cannot reinstall that event automatically; enable it in **File → Options → Trust Center → Trust Center Settings → Macro Settings → Trust access to the VBA project object model**, then rebuild, or keep the shipped workbook.

**中文**

1. 打开 `.xlsm`，按 `Alt+F11`。
2. 导入 `StressDashboard.bas` 为标准模块 `modStress`（或替换现有模块代码）。
3. 在 VBA 立即窗口运行：
   ```vb
   BuildWorkbook
   ```
   只重建表、不跑压力：
   ```vb
   BuildWorkbook True
   ```
4. 另存为 `.xlsm`。

交付的工作簿已经包含 Dashboard 的 `Worksheet_SelectionChange` 事件（用于点击下钻）。如果在**未启用“信任对 VBA 工程对象模型的访问”**的电脑上重建，VBA 无法自动重装该事件；请在 **文件 → 选项 → 信任中心 → 信任中心设置 → 宏设置 → 信任对 VBA 工程对象模型的访问** 中启用后重建，或直接使用交付的工作簿。

---

## 11. Limits and compliance / 限制与合规

**English**

- Research and risk-analysis tool only; not investment advice and not an order-entry system.
- All shocks are editable research settings; they are not forecasts or historical calibration.
- The model uses a simplified Borrow/basis relation `F = S(1 − bτ)`; it is not a full cost-of-carry or securities-lending model.
- Stock inventory is treated as a single index exposure. If the actual basket is not the index, pass the index-equivalent notional (or beta-adjusted notional) yourself.
- Excel/VBA is not a production risk system: no audit trail, no multi-user controls, no market-data licensing, no independent validation.
- Verify contract specifications, multipliers, last trading days, settlement rules and data licenses before any live use.
- Macro security settings vary by firm; follow local IT policy.

**中文**

- 仅用于研究与风险分析，不构成投资建议，也不是下单系统。
- 所有冲击都是可编辑的研究设定，不是预测，也不是历史校准。
- 模型使用简化的 Borrow/基差关系 `F = S(1 − bτ)`，不是完整持有成本或融券模型。
- 股票库存按单一指数暴露处理。如果实际篮子不是该指数，请自行输入指数等效名义或 β 调整后的名义。
- Excel/VBA 不是生产级风险系统：没有审计轨迹、多用户控制、行情授权或独立验证。
- 实盘使用前请核验合约规格、乘数、最后交易日、交割规则与数据授权。
- 宏安全设置因公司而异，请遵循本地 IT 政策。
