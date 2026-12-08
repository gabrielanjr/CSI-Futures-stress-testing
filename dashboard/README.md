# CSI Futures Stress Lab — standalone HTML dashboard / 独立 HTML 压力测试面板

![Dashboard preview](screenshot.png)

**English**

`index.html` is a single-file, offline research dashboard. Double-click it, or open it with
Edge/Chrome. It needs no server, no Python process, no npm install and no network connection.
It is a visual companion to the Python CLI, designed for **manual parameter exploration**; it is
not an execution or order-management system.

**中文**

`index.html` 是一个单文件、离线的研究面板。直接双击，或用 Edge/Chrome 打开即可；不需要启动服务、
不需要 Python 进程、不需要 npm，也不联网。它是 Python CLI 的可视化补充，用于**手动调参和快速观察**，
不是交易执行或下单系统。

## 1. How to open / 如何打开

**English**

```powershell
# From the project root
start dashboard\index.html

# Or open the file directly
start D:\quant\if_futures_stress\dashboard\index.html
```

On another PC, copy the whole project folder and open `dashboard\index.html`. The HTML is
self-contained; it does not need `config/*.json` at runtime. The pre-filled defaults are the
synthetic snapshot from `config/market.json` (valuation 2026-12-04, FX 6.7), but you can edit
every field.

**中文**

```powershell
# 在项目根目录
start dashboard\index.html

# 或直接打开
start D:\quant\if_futures_stress\dashboard\index.html
```

换电脑时复制整个项目文件夹，再打开 `dashboard\index.html`。HTML 自身是完整的，运行时不依赖
`config/*.json`；预填默认值来自 `config/market.json` 的合成快照（估值日 2026-12-04，FX 6.7），
所有字段都可以改。

## 2. What you can adjust / 可调整的参数

**English**

- **Valuation date, FX, stress limit, severity.** Severity multiplies spot and Borrow shocks.
- **Market snapshot:** four index spots, four shared expiry dates, and 16 annualised Borrow
  inputs (4 indices × M1/M2/Q1/Q2). DTE is recomputed ACT/365.
- **Positions:** 16 signed lot inputs, long + / short −. Gross and net CNY delta update live.
- **Scenario engine:** Relative Borrow, Absolute Borrow, or Basis bp → Borrow.
  - preset: all or one shock;
  - cross-index shape: same, small-cap amplified, large-cap amplified, large/small divergence,
    IM only;
  - severity: 0.5× / 1× / 1.5× / 2× / 3×.
- **Manual shock:** four spot returns and four absolute Borrow moves (bp), then run the single
  scenario. Spot is always relative. This is the quickest way to test a hand-built view.
- **Drill-down:** click any row in the worst-10 table; the matrix, curves, attribution and leg
  table update to that scenario.
- **Export CSV:** exports every evaluated scenario, not just the top 10.

**中文**

- **估值日、FX、压力损失限额、强度。** 强度同时放大 spot 与 Borrow 冲击。
- **市场快照：** 四个指数现货、四个共享到期日、16 个年化 Borrow 输入（4 指数 × M1/M2/Q1/Q2）；
  DTE 按 ACT/365 实时重算。
- **持仓：** 16 个带方向手数，多 + / 空 −；总名义与净 CNY Delta 实时更新。
- **情景引擎：** 相对 Borrow、绝对 Borrow、基差 bp → Borrow 三种模式。
  - 预设：全部或单条冲击；
  - 跨指数形状：同向、小盘放大、大盘放大、大小盘分化、仅 IM；
  - 强度：0.5× / 1× / 1.5× / 2× / 3×。
- **手动冲击：** 输入四个指数 spot 收益和四个绝对 Borrow 变动（bp），单独运行一个情景；
  spot 始终是相对收益。这是最快的手动观点测试方式。
- **下钻：** 点击最差 10 个情景中的任意一行，矩阵、曲线、归因和逐腿表会切换到该情景。
- **导出 CSV：** 导出全部已评估情景，不只前 10。

## 3. Formulas and conventions / 公式与口径

**English**

For index `i` and tenor `j`, with `τ = (expiry − valuation) / 365`:

```text
F0 = S0 × (1 − b0 × τ)
F1 = S0 × (1 + s) × (1 − (b0 + Δb) × τ)
P&L = lots × multiplier × (F1 − F0) / FX
MV = lots × multiplier × F0 / FX
BPV = −MV / 10,000 × τ
Spot factor      = MV × (1 − b0τ) × s
Borrow factor    = −MV × τ × Δb
Interaction      = −MV × τ × s × Δb
```

- **Relative Borrow:** `Δb = b0 × relative shock × cross[i] × severity`.
- **Absolute Borrow:** `Δb = Δbp / 10,000 × cross[i] × severity`.
- **Basis bp → Borrow:** `q` is spot-relative futures basis bp; for each leg
  `Δb(bp) = −q / τ`. Thus a +100 bp spot basis shock with 14 DTE is about
  `−2,607 bp` of annualised Borrow — large, but mathematically consistent.
- **BPV / IR-BPV:** `BPV = −signed MV / 10,000 × τ`, i.e. the negative of
  `MV / 10,000 / 365 × t`. It is a first-order proxy; the dashboard always reports the
  full-revaluation Borrow P&L and the residual.
- **Decomposition:** spot uses base Borrow; Borrow uses base spot; the cross term is
  interaction. `Spot + Borrow + Interaction + residual = total` (residual is normally 0).
- **Spot shocks are relative returns**, never index points. A +10% shock is `S1 = 1.10 S0`.

**中文**

对指数 `i`、期限 `j`，`τ = (到期日 − 估值日) / 365`：

```text
F0 = S0 × (1 − b0 × τ)
F1 = S0 × (1 + s) × (1 − (b0 + Δb) × τ)
P&L = 手数 × 乘数 × (F1 − F0) / FX
MV = 手数 × 乘数 × F0 / FX
BPV = −MV / 10,000 × τ
Spot 因子      = MV × (1 − b0τ) × s
Borrow 因子    = −MV × τ × Δb
交互项         = −MV × τ × s × Δb
```

- **相对 Borrow：** `Δb = b0 × 相对冲击 × 跨指数系数 × 强度`。
- **绝对 Borrow：** `Δb = Δbp / 10,000 × 跨指数系数 × 强度`。
- **基差 bp → Borrow：** `q` 是相对现货的期货基差 bp；每条腿 `Δb(bp) = −q / τ`。
  例如 14 天期限、+100 bp 基差冲击，折合年化 Borrow 约 `−2,607 bp`；数值很大，但口径一致。
- **BPV / IR-BPV：** `BPV = −带符号 MV / 10,000 × τ`，等价于 `−MV / 10,000 / 365 × t`。
  它是一阶近似；面板同时给出全量重估的 Borrow P&L 与残差。
- **归因：** spot 用基准 Borrow，Borrow 用基准 spot，交叉项即交互；
  `Spot + Borrow + 交互 + 残差 = 总损益`（残差通常为 0）。
- **Spot 冲击是相对收益**，不是指数点；+10% 即 `S1 = 1.10 S0`。

## 4. Scenario grids / 情景数量

| Mode | Count | Formula |
|---|---:|---|
| Relative Borrow | 561 | 11 spot × (1 + 10 relative × 5 cross) |
| Absolute Borrow | 781 | 11 spot × (1 + 14 absolute × 5 cross) |
| Basis bp → Borrow | 451 | 11 spot × (1 + 8 basis × 5 cross) |

The Python CLI's absolute group has 195 scenarios including term-structure shapes; the HTML
keeps the most useful parallel/index presets and gives you a manual per-index override. For
the full configured set, use the CLI (`--scenario-set absolute`).

HTML 的绝对组保留最常用的平行/分指数预设，并提供手动逐指数覆盖；Python CLI 的 195 条绝对组
还包含期限结构形状，完整集合请用 CLI（`--scenario-set absolute`）。

## 5. What it does not do / 不包含什么

**English**

- It uses **model futures prices** `F = S(1 − bτ)`, not the market-quote bridge used by the
  Python CLI. Do not expect the same P&L to the cent as a CLI run with `model.borrow_policy` /
  quote bridging.
- It does not include fees, margin, execution/liquidity, historical replay, or reverse sizing.
  Use the Python CLI for those.
- It is not a live market-data feed; every number is the synthetic/edited snapshot on screen.
- It does not place, route or simulate orders.

**中文**

- 使用**模型期货价** `F = S(1 − bτ)`，不是 Python CLI 的市场报价桥接；因此不要期望与 CLI 的
  报价桥接结果精确到分。
- 不含费用、保证金、执行/流动性、历史回放和反向规模；这些请用 Python CLI。
- 不是实时行情，屏幕上的数字都是合成/手工快照。
- 不下单、不路由、不模拟订单。

## 6. Validation / 验证

The dashboard model is tested with Node.js; no browser or external package is needed:

```powershell
node tests\dashboard_smoke.js
```

The smoke suite covers zero shock, relative Borrow, absolute Borrow + BPV, basis→Borrow
conversion, relative spot, full-revaluation reconciliation, ranking, unique ids and
severity scaling.

面板模型用 Node.js 做了独立测试，无需浏览器或第三方包：

```powershell
node tests\dashboard_smoke.js
```

测试覆盖零冲击、相对 Borrow、绝对 Borrow 与 BPV、基差→Borrow、相对 spot、全量重估对账、
排序、ID 唯一性和强度缩放。

Browser checks on this machine (Microsoft Edge, headless):

```powershell
# Initial page
start dashboard\index.html
# Specific tab via a full file URL (adjust the path if the project moves)
start msedge "file:///D:/quant/if_futures_stress/dashboard/index.html?mode=absolute"
```

`?mode=absolute` and `?mode=basis` open a specific tab directly; the normal path is to click the tab.
Browser checks on this machine used Microsoft Edge headless with CDP; the initial, absolute and basis pages rendered with no JS errors.
