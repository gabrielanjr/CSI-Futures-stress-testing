# Absolute borrow/basis shocks / 绝对 Borrow 与基差冲击

This note documents the opt-in absolute-shock set added on top of the 13,431-scenario core grid. It answers three questions:

1. What is the difference between a relative and an absolute basis/Borrow shock?
2. How is a basis shock converted into a Borrow shock?
3. How is Borrow exposure measured with the IR-BPV proxy?

本文说明在 13,431 核心情景之外新增的“绝对冲击”组，并回答三个问题：

1. 相对基差/相对 Borrow 冲击与绝对冲击的区别；
2. 基差冲击如何换算为 Borrow 冲击；
3. 如何用 IR-BPV 代理衡量 Borrow 暴露。

**All examples are synthetic mechanics, not market observations or forecasts.**
**所有示例均为合成机制演示，不是市场观察或预测。**

---

## 1. Two different shock languages / 两种冲击语言

### 1.1 Relative basis shock (existing core grid) / 相对基差冲击（原核心网格）

The core grid uses `basis_level_pct` and `term_curve_pct` in **annualised percentage points**:

```text
b_stress = b_base - basis_level_pct / 100 - term_curve_pct * cross_index / 100
F_stress = S_stress * (1 - b_stress * tau)
```

- `basis_level_pct = +5` means the annualised basis rises by 5 percentage points (500 bp), i.e. futures richen by `5% * tau` relative to spot.
- This is already an **absolute Borrow change in annualised percentage points**, not a percentage of the current Borrow level. The naming in the original request (“这里的基差是相对shock”) refers to the fact that the shock is expressed in *relative basis* `(F/S-1)`, not in index points.
- The old `basis_bp` extension is **spot-relative bp**: it moves futures by `q` bp of spot, without converting to Borrow.

核心网格的 `basis_level_pct`/`term_curve_pct` 以**年化百分点**表示：

```text
b_stress = b_base - basis_level_pct / 100 - term_curve_pct * cross_index / 100
F_stress = S_stress * (1 - b_stress * tau)
```

- `basis_level_pct = +5` 表示年化基差上升 5 个百分点（500 bp），即期货相对现货走强 `5% * tau`。
- 它其实已经是**年化百分点口径的绝对 Borrow 变化**，不是“当前 Borrow 的百分比”。原始说法中的“相对 shock”是指冲击以相对基差 `(F/S-1)` 表达，而不是指数点数。
- 旧的 `basis_bp` 扩展是**相对现货的 bp**：期货价格移动现货的 `q` bp，但没有换算成 Borrow。

### 1.2 Absolute borrow shock (new group) / 绝对 Borrow 冲击（新增组）

The new `borrow` channel uses one of three explicit drivers:

| Driver | Unit | Meaning | 含义 |
|---|---|---|---|
| `borrow_bp` | annualised bp | parallel/index-level Δb | 平行/单指数年化 bp 变化 |
| `borrow_rel_pct` | % of each leg’s own base b | relative Borrow shock | 各腿自身基准 Borrow 的百分比 |
| `basis_spot_bp` | bp of spot | spot-relative futures basis move, converted by `-q/tau` | 相对现货的期货基差 bp，按 `-q/tau` 换算 |
| `term_bp` | annualised bp by tenor | additional tenor shape | 追加的期限形状 |

Exactly one of `borrow_bp`, `borrow_rel_pct`, `basis_spot_bp` must be supplied; `term_bp` is optional and additive.

必须且只能提供 `borrow_bp`、`borrow_rel_pct`、`basis_spot_bp` 三者之一；`term_bp` 可选并叠加。

The full revaluation is:

```text
b_stress = b_base + delta_b_bp / 10000
F_stress = F_market + [F_model(S_stress, b_stress, tau) - F_model(S_base, b_base, tau)]
```

`spot_pct` is always a **relative % return** in this channel: `+10` means `S_stress = S_base * 1.10`, not `+10` index points.

在该通道中 `spot_pct` 始终是**相对百分比收益**：`+10` 表示 `S_stress = S_base * 1.10`，不是 `+10` 个指数点。

---

## 2. Converting basis to Borrow / 把基差换算成 Borrow

The model defines:

```text
F/S - 1 = -b * tau
```

A spot-relative futures basis move of `q` bp means:

```text
Δ(F/S) = q / 10000
Δb = -q / 10000 / tau
Δb_bp = -q / tau
```

For example, with `tau = 14/365 = 0.038356`:

| Spot-relative basis q | Δb annualised | Δb bp |
|---:|---:|---:|
| +25 bp | -6.52% | -652 bp |
| +50 bp | -13.04% | -1,304 bp |
| +100 bp | -26.07% | -2,607 bp |
| +200 bp | -52.14% | -5,214 bp |

This is why a short-dated “200 bp of spot” basis move becomes a very large annualised Borrow move. It is mathematically consistent, but it is an extreme scenario; do not read it as a 200 bp Borrow change.

这就是为什么短期限的“现货 200 bp”基差冲击会变成很大的年化 Borrow 变化。数学上一致，但情景很极端；不要把它读成 Borrow 只动了 200 bp。

If you want “1M Borrow −10% annualised”, use `borrow_rel_pct = -10`; each leg moves by `-10% × b_base`:

```text
M1 b = 4.50% -> Δb = -45 bp
Q2 b = 5.10% -> Δb = -51 bp
```

The relative driver is applied per leg, not as one parallel bp number. If you want only M1 to move, use `term_bp = [-45, 0, 0, 0]` in a manual scenario or a tenor-shaped entry.

相对驱动按每条腿自己的 `b_base` 计算，不是统一的平行 bp。若只想动 M1，可用 `term_bp = [-45,0,0,0]` 的手工情景或期限型条目。

---

## 3. Borrow exposure: IR-BPV proxy / Borrow 暴露：IR-BPV 代理

For each futures leg:

```text
signed_MV = qty * multiplier * F_base          (CNY)
BPV       = -signed_MV / 10000 * (DTE / 365)  (CNY per +1 bp)
P&L_approx = BPV * delta_b_bp                  (CNY)
```

This is exactly the user’s proxy:

```text
borrow = -MV / 10000 / 365 * t
```

with `t = maturity date - valuation date` in calendar days and `MV = signed market value`.

对每条期货腿：

```text
带方向 MV = 手数 * 乘数 * 期货基准价       (CNY)
BPV       = -带方向 MV / 10000 * (DTE/365)  (每 +1 bp 的 CNY)
近似损益   = BPV * Δb_bp                    (CNY)
```

这就是用户给出的代理公式：

```text
borrow = -MV / 10000 / 365 * t
```

其中 `t = 到期日 - 估值日` 的日历天数，`MV` 为带方向市值。

Sign intuition:

- Long futures: `MV > 0`, `BPV < 0`; Borrow rises → futures falls → long loses.
- Short futures: `MV < 0`, `BPV > 0`; Borrow rises → futures falls → short gains.
- The BPV is a first-order proxy. The tool always reports **full revaluation** as authoritative and the BPV approximation as a reconciliation line.

符号直觉：

- 多期货：`MV > 0`，`BPV < 0`；Borrow 上升 → 期货下跌 → 多头亏损。
- 空期货：`MV < 0`，`BPV > 0`；Borrow 上升 → 期货下跌 → 空头盈利。
- BPV 是一阶代理。工具始终以**全量重估**为准，并把 BPV 近似作为对账行。

For a portfolio, sum signed BPVs across futures legs. Spot legs have zero Borrow BPV in this model; their financing is not the same as the futures implied Borrow. Cross-index and non-replicating spot books still need beta/exposure labels.

组合层面把各期货腿的带方向 BPV 相加。现货腿在本模型中没有 Borrow BPV；现货融资成本不等于期货隐含 Borrow。跨指数或非复制现货组合仍需 β/暴露标签。

---

## 4. The 195-scenario absolute set / 195 个绝对冲击情景

`config/scenarios.json` → `"absolute"`:

| Family | Count | Design |
|---|---:|---|
| Spot shapes × parallel Borrow | 8 × 12 = 96 | spot relative; Borrow parallel 0, ±10, ±25, ±50, ±100, ±300, +800 bp |
| Relative Borrow × focus spot | 6 × 3 = 18 | ±10%, ±25%, ±50% of each leg’s base b; focus spot neutral/down 10/up 10 |
| Tenor Borrow × focus spot | 8 × 3 = 24 | bear/bull steepener, short/long squeeze, inversions, butterflies |
| Index Borrow × focus spot | 11 × 3 = 33 | IH/IF/IC/IM ±50 bp, small/large divergence |
| Spot-relative basis × focus spot | 8 × 3 = 24 | ±25/50/100/200 bp of spot, converted by `-q/tau` |
| **Total** | **195** | separate from core 13,431 |

The group is deliberately focused, not the full 11 × 11 × 22 × 5 cross product. It is designed to answer “what happens if Borrow moves by an absolute bp amount?” at a manageable runtime. It does not change the core count or the default `hypothetical` run.

该组是聚焦设计，不是完整的 11 × 11 × 22 × 5 笛卡尔积，目的是在可接受运行时间下回答“Borrow 绝对动多少 bp 会怎样”。它不改变核心数量或默认 `hypothetical` 运行。

### 4.1 Severity / 强度

`--severity` scales the absolute vectors (0.5/1/1.5/2/3). The base count remains 195; severity changes magnitudes, not the number of scenarios.

`--severity` 会缩放绝对冲击向量（0.5/1/1.5/2/3）。情景数量仍为 195；强度改变幅度，不改变数量。

### 4.2 Add or edit scenarios / 增删情景

Edit `config/scenarios.json` → `absolute`:

```json
"parallel_borrow_bp": [
  {"key": "up_50", "name": "Borrow parallel +50 bp",
   "vector": [50, 50, 50, 50], "enabled": true}
]
```

- `vector` order is **IH, IF, IC, IM**.
- `spot_shapes` vectors are **relative %**, order IH/IF/IC/IM.
- `term_borrow_bp` vectors are by tenor M1/M2/Q1/Q2.
- Set `"enabled": false` to remove a scenario without deleting it.
- After changing counts, update `expected_count` in the same block and the count test if you keep the exact-count assertion.

- `vector` 顺序为 **IH、IF、IC、IM**。
- `spot_shapes` 为**相对 %**，顺序 IH/IF/IC/IM。
- `term_borrow_bp` 按期限 M1/M2/Q1/Q2。
- `"enabled": false` 可停用而不删除。
- 改数量后同步更新同一块的 `expected_count`；若保留精确数量测试，也更新测试。

---

## 5. Run / 运行

Absolute forward stress:

```powershell
python -m ifstress.cli forward `
  --strategy spot_long_hedge_IF_M1 `
  --notional-usd 10000000 --integer `
  --scenario-set absolute `
  --out-dir outputs\example_absolute_borrow
```

Absolute reverse sizing uses the same set:

```powershell
python -m ifstress.cli reverse `
  --strategy spot_long_hedge_IF_M1 `
  --limit-usd 1000000 `
  --scenario-set absolute `
  --out-dir outputs\absolute_reverse
```

Absolute group as part of a named `--groups` run:

```powershell
python -m ifstress.cli forward --strategy single_IF_M1_long --scale 10 `
  --scenario-set hypothetical --groups core,absolute `
  --out-dir outputs\core_plus_absolute
```

`--scenario-set absolute` selects only the 195 absolute scenarios. `--groups core,absolute` merges them with the core grid for a combined run.

`--scenario-set absolute` 只选 195 个绝对情景；`--groups core,absolute` 可把绝对组并入核心网格一起跑。

---

## 6. Worked example / 算例

Portfolio: long USD 10,000,000 IF spot, short 59 IF M1 futures (10 packs), synthetic snapshot 2026-12-04, FX 6.7.

```text
Spot leg:        +USD 10,000,000
Futures leg:      -59 IF M1 at 3,793.004
Gross:            USD 20,020,324
Net:              USD -20,324
Futures BPV:      +USD 38 per +1 bp
```

Worst absolute scenario: `abs:basis:up_200:up_10`

```text
Spot:             +10.0% (relative)
Basis:            +200 bp of spot
Δb:               -5,214.3 bp annualised
Full reval loss:  USD 222,886 / CNY 1,493,337
  spot factor:    USD -2,032   (net of the short futures hedge)
  borrow factor:  USD -200,776
  interaction:    USD -20,078
BPV approx:       USD -200,406
BPV residual:     USD -370
```

Read: the short futures hedge loses when the basis richens (Borrow falls, futures strengthen); the long spot gains, but only partially offsets because the futures notional is slightly larger than the spot delta. The BPV line explains most of the loss; the residual is the small convexity/quote-anchor difference.

解读：基差走强（Borrow 下降、期货走强）时空头套保亏损；现货多头盈利但只能部分抵消，因为期货名义略大于现货 delta。BPV 解释了大部分损失，残差是较小的凸性/报价锚定差异。

---

## 7. What is still approximate / 仍然只是近似的地方

- BPV is first-order and assumes a parallel shift of the leg’s own Borrow; full revaluation is authoritative.
- `basis_spot_bp` is a mechanical `-q/tau` conversion; it is not an estimate of the actual securities-lending fee.
- The absolute set does not include financing-rate, short-adjustment, dividend, residual-basis, direct-point or joint scenarios; those remain in `extensions` and are never added to a curve/Borrow shock without de-overlapping.
- Spot financing/carry is not the same as futures implied Borrow; the tool does not silently convert one into the other.
- Synthetic data is labelled SYNTHETIC and is not a historical observation or capacity estimate.

- BPV 是一阶近似，假设各腿自身 Borrow 平行移动；全量重估为准。
- `basis_spot_bp` 是机械的 `-q/tau` 换算，不是实际融券费率估计。
- 绝对组不含融资、融券调整、股息、剩余基差、直接点数或联合情景；这些仍在 `extensions`，且不会未经脱重与曲线/Borrow 冲击相加。
- 现货融资/持有成本不等于期货隐含 Borrow；工具不会悄悄互相替代。
- 合成数据标记为 SYNTHETIC，不是历史观察或容量估计。
