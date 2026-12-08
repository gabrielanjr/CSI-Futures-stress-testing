# CSI Futures Stress Lab — Excel VBA Dashboard / Excel VBA 面板

**English** — A self-contained Excel workbook for manual what-if stress testing of A-share index futures. It mirrors the model-price logic of the Python CLI and the standalone HTML dashboard, but runs entirely inside Excel with VBA. No Python, server, internet connection or external data feed is required.

**中文** — 一个自包含的 Excel 工作簿，用于 A 股股指期货的手动 what-if 压力测试。它复刻 Python CLI 与独立 HTML 面板的模型价逻辑，但完全在 Excel + VBA 内运行。不需要 Python、服务器、网络或外部行情源。

![Excel dashboard](screenshot.png)

---

## 1. Quick start / 快速开始

**English**

1. Open `CSI_Futures_Stress_Dashboard.xlsm` in Microsoft Excel (Windows or Mac Excel with VBA support).
2. If Excel shows a yellow security bar, click **Enable Content**. The workbook needs macros only for its own buttons; it makes no network calls.
3. Go to the **Dashboard** sheet.
4. Choose **Mode** (`Relative`, `Absolute`, `Basis` or `Manual`), a **Preset**, a **Cross** shape and **Severity**.
5. Click **Run stress**.
6. Click any row in the **Worst 10** table to show that scenario in the selected panel, matrix and curves.
7. **Export CSV** writes `scenarios_export.csv` next to the workbook.

If the file was downloaded from the internet and Windows blocks it, right-click the file → **Properties** → **Unblock**, or run:

```powershell
Unblock-File .\CSI_Futures_Stress_Dashboard.xlsm
```

**中文**

1. 用 Microsoft Excel 打开 `CSI_Futures_Stress_Dashboard.xlsm`（需要支持 VBA 的 Windows 或 Mac Excel）。
2. 如出现黄色安全提示，点击 **启用内容 / Enable Content**。宏只用于本工作簿按钮，不访问网络。
3. 进入 **Dashboard** 工作表。
4. 选择 **Mode**（`Relative`、`Absolute`、`Basis` 或 `Manual`）、**Preset**、**Cross** 与 **Severity**。
5. 点击 **Run stress**。
6. 点击 **Worst 10** 中任意一行，右侧选中情景、损益矩阵与曲线会同步更新。
7. **Export CSV** 会在工作簿同目录写出 `scenarios_export.csv`。

如果文件来自网络并被 Windows 锁定：右键文件 → **属性** → 勾选 **解除锁定**，或运行上面的 `Unblock-File`。

---

## 2. Inputs / 输入

**English** — Edit the yellow cells on the **Inputs** sheet, or edit the same fields on the **Dashboard**.

| Field | Cell / area | Unit | Meaning |
|---|---|---|---|
| Valuation date | Inputs `C3` | date | Today, ACT/365 |
| FX USD/CNY | Inputs `C4` | CNY per USD | Fixed in all scenarios |
| Stress loss limit | Inputs `C5` | USD | Used for limit utilisation |
| Expiries M1/M2/Q1/Q2 | Inputs `B9:E9` | date | Actual contract maturity |
| Spots IH/IF/IC/IM | Inputs `B10:E10` | index points | Current spot |
| Borrow 4×4 | Inputs `B14:E17` | % per annum | Positive = futures discount; `b = −annualised basis` |
| Positions 4×4 | Inputs `B21:E24` | lots | Signed: long +, short − |
| Manual spot shocks | Inputs `B27:E27` | % | Per-index relative return |
| Manual Borrow shocks | Inputs `B28:E28` | bp | Per-index annualised Δb, applied across tenors |

Multipliers are fixed: IH/IF 300 CNY/point, IC/IM 200 CNY/point. Contract months are **not guessed** from the valuation date; enter actual expiries.

**中文** — 在 **Inputs** 表修改黄色单元格，或在 **Dashboard** 顶部修改同一组字段。

| 字段 | 单元格/区域 | 单位 | 含义 |
|---|---|---|---|
| 估值日 | Inputs `C3` | 日期 | 今天，ACT/365 |
| USD/CNY | Inputs `C4` | CNY/USD | 所有情景内固定 |
| 压力损失限额 | Inputs `C5` | USD | 用于限额使用率 |
| M1/M2/Q1/Q2 到期日 | Inputs `B9:E9` | 日期 | 实际合约到期日 |
| IH/IF/IC/IM 现货 | Inputs `B10:E10` | 指数点 | 当前现货 |
| Borrow 4×4 | Inputs `B14:E17` | 年化 % | 正数=期货贴水；`b = −年化基差` |
| 持仓 4×4 | Inputs `B21:E24` | 手 | 多 +，空 − |
| 手动现货冲击 | Inputs `B27:E27` | % | 分指数相对收益 |
| 手动 Borrow 冲击 | Inputs `B28:E28` | bp | 分指数年化 Δb，作用于四期限 |

乘数固定：IH/IF 300 CNY/点，IC/IM 200 CNY/点。合约月份不按估值日猜测，必须输入实际到期日。

---

## 3. Dashboard controls / 面板控制

**English**

- **Mode**
  - `Relative`: Δb = b0 × relative shock × cross × severity. `−100%` halves Borrow; `+100%` doubles it.
  - `Absolute`: Δb = absolute bp / 10,000 × cross × severity. Example `+50 bp` raises Borrow by 50 bp.
  - `Basis`: shock is a **spot-relative futures basis** q in bp; per leg `Δb = −q / 10,000 / τ`, so the same q produces a larger annualised Borrow move on a short-dated contract.
  - `Manual`: one scenario using the manual spot % and manual Borrow bp rows.
- **Preset**: `All` or one named shock.
- **Cross**: same-direction, small-cap amplified, large-cap amplified, large/small divergence, IM-only.
- **Severity**: 0.5×, 1×, 1.5×, 2×, 3×.
- **Run stress**, **Reset**, **Export CSV**.
- **Worst 10**: ranked by full P&L, ascending. Click a row to drill down.
- **Selected scenario**: P&L, loss, BPV, spot factor, Borrow factor, interaction, residual, worst Δb.
- **P&L matrix**: index × tenor.
- **Borrow curves**: base vs stressed annualised Borrow for all four indices.
- **LegDetail** sheet: all 16 legs, base/stress futures price, Δb, signed MV, BPV, P&L, factor split.

**中文**

- **Mode**
  - `Relative`：Δb = b0 × 相对冲击 × cross × severity。`−100%` 表示 Borrow 减半，`+100%` 表示翻倍。
  - `Absolute`：Δb = 绝对 bp / 10,000 × cross × severity。例如 `+50 bp` 表示 Borrow 上升 50 bp。
  - `Basis`：冲击是**现货相对期货基差** q（bp）；逐腿 `Δb = −q / 10,000 / τ`，因此同一个 q 在近月合约上折算出的年化 Borrow 变动更大。
  - `Manual`：用手动现货 % 与手动 Borrow bp 生成一条情景。
- **Preset**：`All` 或单个冲击名。
- **Cross**：同向、小盘放大、大盘放大、大小盘分化、仅 IM。
- **Severity**：0.5×、1×、1.5×、2×、3×。
- **Run stress**、**Reset**、**Export CSV**。
- **Worst 10**：按全量 P&L 升序排名；点击行可下钻。
- **Selected scenario**：P&L、损失、BPV、现货因子、Borrow 因子、交互项、残差、最坏 Δb。
- **P&L matrix**：指数 × 期限。
- **Borrow curves**：四个指数的基准与受压年化 Borrow 曲线。
- **LegDetail**：16 条腿的基准/受压期货价、Δb、signed MV、BPV、P&L 与因子拆分。

---

## 4. Scenario counts / 情景数量

**English**

| Mode | Grid | Count |
|---|---|---:|
| Relative Borrow | 11 spot × (1 zero + 10 relative × 5 cross) | 561 |
| Absolute Borrow | 11 spot × (1 zero + 14 absolute × 5 cross) | 781 |
| Basis bp → Borrow | 11 spot × (1 zero + 8 basis × 5 cross) | 451 |
| Manual | one scenario | 1 |

The zero-shock case appears once per spot shape; cross shapes are not duplicated under zero shock. These are **research settings, not market forecasts**.

**中文**

| 模式 | 网格 | 数量 |
|---|---|---:|
| 相对 Borrow | 11 个现货 ×（1 个零 + 10 个相对 × 5 个 cross） | 561 |
| 绝对 Borrow | 11 个现货 ×（1 个零 + 14 个绝对 × 5 个 cross） | 781 |
| 基差 bp → Borrow | 11 个现货 ×（1 个零 + 8 个基差 × 5 个 cross） | 451 |
| 手动 | 单条情景 | 1 |

零冲击在每个现货形状下只出现一次；零冲击下不重复展开 cross。所有幅度都是**研究设定，不是市场预测**。

---

## 5. Formulas / 公式

**English** — All dates use ACT/365: `τ = (expiry − valuation date) / 365`. All values are model prices; there is no quote bridge in this workbook.

```
F0(i,j) = S0(i) × (1 − b0(i,j) × τ(j))
F1(i,j) = S0(i) × (1 + spot(i)) × (1 − (b0(i,j) + Δb(i,j)) × τ(j))
P&L     = q(i,j) × mult(i) × (F1 − F0) / FX
MV      = q(i,j) × mult(i) × F0 / FX
BPV     = −MV / 10,000 × τ
```

Factor split for each leg:

```
spot        = q × mult × (S1 − S0) × (1 − b0 × τ) / FX
borrow      = −q × mult × S0 × τ × Δb / FX
interaction = −q × mult × (S1 − S0) × τ × Δb / FX
P&L         = spot + borrow + interaction
```

`BPV × Δb` is a first-order proxy. The P&L card uses **full revaluation**; residual = full P&L − BPV × Δb.

**中文** — 所有日期按 ACT/365：`τ = (到期日 − 估值日) / 365`。全部为模型价，本工作簿不含报价桥接。

逐腿公式同上。因子拆分为现货、Borrow 与交互项，三者相加等于全量 P&L。`BPV × Δb` 只是一阶近似；P&L 卡片使用**全量重估**，残差 = 全量 P&L − BPV × Δb。

---

## 6. Units and accounting / 单位与口径

**English**

- All P&L, MV, BPV and limit values on the Dashboard are **USD**; the `Scenarios` sheet also shows `PnL_CNY`.
- P&L uses futures notional `q × multiplier × futures price`, not spot notional.
- Long is positive, short is negative. Loss is `max(0, −P&L)`.
- 1 bp = 0.0001 = 1 basis point; 1 percentage point = 100 bp.
- Borrow is an annualised rate in percent; `basis` in this workbook means futures basis relative to spot, converted to Borrow.
- A positive Borrow shock raises `b` and lowers the model futures price; a long futures position loses.
- Spot shocks are relative returns `S1 = S0 × (1 + spot%)`.
- FX is fixed across scenarios; CNY = USD × FX.
- The workbook does **not** model margin calls, fees, financing cash, dividends, roll execution or liquidation.

**中文**

- Dashboard 上的 P&L、MV、BPV、限额均为 **USD**；`Scenarios` 表另列 `PnL_CNY`。
- P&L 使用期货名义 `q × 乘数 × 期货价`，不用现货点代替。
- 多仓为正、空仓为负；损失为 `max(0, −P&L)`。
- 1 bp = 0.0001；1 个百分点 = 100 bp。
- Borrow 是年化百分数；本表的 basis 指期货相对现货基差，并换算成 Borrow。
- Borrow 上升会压低模型期货价；多头期货亏损。
- 现货冲击是相对收益 `S1 = S0 × (1 + spot%)`。
- FX 在情景内固定；CNY = USD × FX。
- 不建模保证金追缴、费用、融资现金流、股息、换月执行或强平。

---

## 7. Validation actually run / 实际验证

**English**

| Check | Result |
|---|---|
| Relative grid | 561 rows; top `relative:parallel_up:m100:large_amp`, P&L USD −84,875 |
| Absolute grid | 781 rows; top `absolute:parallel_up:m800:large_amp`, P&L USD −136,921 |
| Basis grid | 451 rows; top `basis:zero:crash`, P&L USD −11,982 |
| Manual zero shock | 1 row; P&L 0, loss 0 |
| Manual IF M1 +50 bp | 1 row; P&L USD −33; BPV −1 |
| Worst-10 drill-down | Click rank 5 updates selected scenario |
| Export | `scenarios_export.csv`, 562 lines including header |
| Reset | Rebuilds 561 relative scenarios |

The workbook was rebuilt and reopened several times to verify that the VBA globals (`SetSheets`) and the selection event survive a normal open. A clean PDF export of the dashboard is in `dashboard.pdf`.

**中文**

上表为实际运行的验证结果。工作簿经过多次重建、关闭、重开，验证 `SetSheets` 全局引用与选择事件在正常打开后仍可用。干净的面板 PDF 见 `dashboard.pdf`。

---

## 8. Differences from the Python CLI / 与 Python CLI 的区别

**English**

This workbook is intentionally a **model-price what-if dashboard**, not a replacement for the Python risk engine. It does **not** include:

- market-quote anchoring (`F_market + [F_model(stress) − F_model(base)]`);
- historical replay;
- fees, margin calls, available margin, liquidation or execution stress;
- dividend buckets or fundamental financing/short-adjustment curves;
- reverse sizing / loss-limit-to-size search;
- real historical data or live quotes.

Use the CLI for those. The Excel and HTML tools are for fast manual checks and communication; the Python CLI is the authoritative analytics engine.

**中文**

本工作簿定位为**模型价 what-if 面板**，不是 Python 风险引擎的替代品。它**不包含**：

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
| `dashboard.pdf` | One-page PDF export |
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
   To rebuild the sheets without running a stress test:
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
- Excel/VBA is not a production risk system: no audit trail, no multi-user controls, no market-data licensing, no independent validation.
- Verify contract specifications, multipliers, last trading days, settlement rules and data licenses before any live use.
- Macro security settings vary by firm; follow local IT policy.

**中文**

- 仅用于研究与风险分析，不构成投资建议，也不是下单系统。
- 所有冲击都是可编辑的研究设定，不是预测，也不是历史校准。
- 模型使用简化的 Borrow/基差关系 `F = S(1 − bτ)`，不是完整持有成本或融券模型。
- Excel/VBA 不是生产级风险系统：没有审计轨迹、多用户控制、行情授权或独立验证。
- 实盘使用前请核验合约规格、乘数、最后交易日、交割规则与数据授权。
- 宏安全设置因公司而异，请遵循本地 IT 政策。
