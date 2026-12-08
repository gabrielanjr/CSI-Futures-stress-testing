# Python 代码导读 / Code Guide

项目根目录：`D:\quant\if_futures_stress`  
源码汇总：[`python_source_bundle.txt`](python_source_bundle.txt)  
共 14 个 Python 文件、约 5,000 行（含空行与注释），只用 Python 标准库。另有一个独立的 `dashboard/index.html` 单文件前端。

这份导读按“数据流”解释代码，不替代源码。完整源码按文件顺序放在 `python_source_bundle.txt`，每个文件前有分隔标题，可直接搜索 `# FILE n/14: ifstress/xxx.py` 跳转。

---

## 1. 文件总览

| 文件 | 行数 | 职责 |
|---|---:|---|
| `ifstress/__init__.py` | 7 | 版本号 `1.0.0` |
| `ifstress/__main__.py` | 7 | 支持 `python -m ifstress` |
| `ifstress/utils.py` | 241 | 错误类型、JSON/CSV 读写、日期、哈希、格式化 |
| `ifstress/pricing.py` | 251 | ACT/365、期货模型、Borrow、基差桥接、股息桶、插值 |
| `ifstress/config.py` | 430 | 加载三份 JSON、命令行覆盖、构造 16 腿市场快照 |
| `ifstress/scenarios.py` | 604 | 13,431 核心情景、扩展情景、价差对、五状态网格 |
| `ifstress/strategies.py` | 603 | 269 个策略模板、组合构造、Delta Bias、规模换算 |
| `ifstress/valuation.py` | 627 | 分通道重估、逐腿 P&L、归因、保证金、执行成本 |
| `ifstress/historical.py` | 457 | 宽/长表 CSV、历史窗口、Δb 映射、合成历史 |
| `ifstress/sizing.py` | 360 | 反向规模：连续解 + 整数候选全量重估 |
| `ifstress/report.py` | 444 | CSV/HTML/屏幕摘要、配置摘要、Top 10 |
| `ifstress/cli.py` | 643 | `forward`、`reverse`、`history-import` 等子命令 |
| `tests/test_acceptance.py` | 377 | 26 个验收测试 |
| `tests/__init__.py` | 1 | 测试包标记 |

---

## 2. 一次运行的完整数据流

```text
config/market.json
config/strategies.json
config/scenarios.json
        │
        ▼
config.load_configs()                  读取并深拷贝三份配置
        │
        ▼
config.build_market_state()            解析实际到期日、16 腿报价、
        │                              现货、Borrow 曲线、乘数、成本
        ▼
strategies.build_portfolio()           按模板生成 positions
        │                              （期货手数 / 现货名义 / Delta 对冲）
        ▼
scenarios.build_scenario_set()         生成核心 13,431 + 扩展/价差/网格
        │
        ▼
valuation.evaluate_scenarios()         每条情景 × 每个持仓全量重估
        │                              → 逐腿 P&L、因子归因、保证金
        ▼
report.write_forward_artifacts()       CSV + 配置摘要 + 输入清单
report.screen_summary()                屏幕摘要
```

反向规模把上面的“组合生成 → 全量重估”包在候选循环里：

```text
limit_usd
   │
   ▼
每单位组合（scale=1）在全部情景下的最坏损失 w
   │
   ├── w = 0 → 报告“本情景集下限额未约束”，不返回无限规模
   ▼
连续解 N_cont = limit_usd / w
   │
   ▼
整数候选（固定比例模板取 floor 附近；现货/美元中性取 ±20% 窗口）
   │
   ▼
每个候选重新跑全部情景 + 全部约束
   │
   ▼
最大可行候选 + 下一档失败原因
```

关键入口：`config.py:162`、`strategies.py:298`、`scenarios.py:394`、`valuation.py:276`、`sizing.py:174`、`cli.py:243`、`cli.py:290`。

---

## 3. 定价与重估公式

### 3.1 ACT/365 与基差

`ifstress/pricing.py:38`：

```python
def tau_years(valuation_date, expiry_date):
    days = (expiry_date - valuation_date).days
    if days <= 0:
        raise PricingError("Contract has expired ...")
    return days / 365.0
```

年化相对基差与隐含 Borrow 的定义在 `pricing.py:74`：

```text
a = (F / S - 1) / tau
b = -a
F_model = S * (1 - b * tau)
```

对应代码：

```python
def implied_borrow(spot, futures_price, tau):
    return (1.0 - futures_price / spot) / tau
```

贴水（F < S）→ 正 b；b 上升 → F_model 下降。

### 3.2 市场价锚定桥接

`pricing.py:88`：

```python
def bridge_futures(base_market_price, base_model_price, stressed_model_price):
    return base_market_price + (stressed_model_price - base_model_price)
```

这样零冲击时 `stressed_model_price == base_model_price`，每条腿 P&L 严格为 0，不会因为模型价与市场价不同而产生假损失。

### 3.3 综合曲线冲击

`valuation.py:156` 的 `curve` 通道：

```text
S_st  = S * (1 + spot_pct / 100)
b_st  = b - basis_level_pct / 100 - (term_curve_pct * cross_index) / 100
F_model_st = S_st * (1 - b_st * tau)
F_stress   = F_market + F_model_st - F_model_base
```

注意符号：配置里的 `basis_level_pct` 是“期货走强为正”，所以它从 Borrow 中减去；`term_curve_pct` 同理。

### 3.4 逐腿 P&L 与 USD 汇总

`valuation.py:156` 内：

```text
futures P&L = quantity * multiplier * (F_stress - F_base)
spot P&L    = notional_cny * beta * (S_st / S - 1)
USD         = CNY / fx_usdcny          # 只在最后除以 FX 一次
Stress Loss = max(0, -net_pnl)
```

`valuation.py:276` 汇总：

- `gross_pnl_cny/usd`
- `futures_pnl_cny/usd` 与 `spot_pnl_cny/usd` 分开
- `factor_pnl_cny`：spot、basis_level、term、basis_bp、direct、financing、short_adjust、dividend、residual、convergence
- `interaction_cny = gross_pnl - sum(factor_pnl)`
- `fees_cny`、`carry_cny`；默认 `apply_in_stress=false`，所以费用只展示、不扣减
- `margin_gap = max(0, required_margin + max(0, -futures_pnl) - available_margin)`，现货浮亏不会被当成期货账户现金

---

## 4. 情景库

`ifstress/scenarios.py:74` 的 `generate_core_scenarios`：

```text
11 个 Spot 形状
× 11 个 Basis Level 形状
× (1 个零曲线 + 22 个非零 Term 曲线 × 5 个跨指数模式)
= 11 × 11 × 111
= 13,431
```

代码里显式分成：

```python
if zero:
    combos.append((None, None))
else:
    for term in term_shapes:
        for cross in cross_patterns:
            combos.append((term, cross))
```

因此零曲线不会重复乘 5 个跨指数模式，正好 13,431。

其他生成器：

| 函数 | 内容 |
|---|---|
| `generate_extension_scenarios` | 指数独立冲击、bp 基差、直接点数、融资、融券、股息、残余基差、收敛、联合情景 |
| `generate_pair_spread_scenarios` | 16 腿任选 2 腿 = 120 对 × 2 方向 × 3 强度 = 720 |
| `generate_five_state_grids` | 期限、指数各一个 5^4 网格 = 1,250 |
| `build_scenario_set` | 去重、校验、分组、强度缩放、返回 `(scenarios, meta)` |

实际计数：

```text
core only                 13,431
core + extensions         13,501
+ pairs                   14,221
+ grids                   14,751
all                       15,471
```

### 4.1 绝对 Borrow 组（195）

`generate_absolute_scenarios` 是独立可选组，不混入上面的默认计数：

```text
8 Spot × 12 平行 Borrow           = 96
6 相对 Borrow × 3 焦点 Spot        = 18
8 期限 Borrow × 3 焦点 Spot        = 24
11 单指数 Borrow × 3 焦点 Spot     = 33
8 相对现货基差 × 3 焦点 Spot       = 24
总计                                = 195
```

情景字段：

```python
{"channel": "borrow",
 "spot_pct": [...],            # 相对 %，不是点数
 "borrow_bp": [...],           # 三选一：绝对年化 bp
 # "borrow_rel_pct": [...],    # 或：各腿 base b 的百分比
 # "basis_spot_bp": [...],     # 或：相对现货基差 bp
 "term_bp": [...]}             # 可选期限形状
```

`valuation.py` 的 `_borrow_delta_bp`：

```text
borrow_bp:      Δb_bp = borrow_bp[idx]
borrow_rel_pct: Δb_bp = b_base * 10000 * rel_pct / 100
basis_spot_bp:  Δb_bp = -q / tau
term_bp:        Δb_bp += term_bp[tenor] * cross_index[idx]
```

全量重估：`b_st = b + Δb_bp/10000`，再用 `F_model(S_st,b_st,tau)` 桥接；归因把 spot 放在基准 b、borrow 放在基准 S，交互项对账。

BPV 代理（`evaluate_portfolio` 逐腿累计）：

```text
signed_MV = qty * multiplier * base_price
BPV       = -signed_MV / 10000 * dte_days / 365
approx    = BPV * Δb_bp
```

报告同时给出 `borrow_reval_pnl_*`（全量重估）、`borrow_approx_pnl_*`（BPV 近似）和 `borrow_reval_residual_*`（差额）。详见 `ABSOLUTE_SHOCKS.md`。

---

## 5. 策略与组合构造

`strategies.py:240` 加载显式模板并展开 `generated` 规则；当前目录共 269 个模板，2 个 custom 占位不参与自动遍历。

`strategies.py:298` 的 `build_portfolio` 分三种权重模式：

### 5.1 固定比例（期货）

```text
qty_leg = round(ratio * scale)
```

`ratio` 是整数比例（如蝶式 `+1, -2, +1`），`scale` 是整数包数；整数化后比例保持不变。

### 5.2 等名义（美元中性）

```text
target_cny = pack_notional_usd * fx * scale
raw_qty    = target_cny / (multiplier * base_price)
qty        = floor(raw_qty)      # 整数化只减不增
```

### 5.3 现货 + 期货 Delta 对冲

```text
signed_spot_notional = side * spot_pack_usd * fx * scale
target_net_cny       = abs(signed_spot_notional) * delta_bias_pct / 100
target_fut_notional  = target_net_cny - signed_spot_notional * spot_beta
raw_hedge_qty        = target_fut_notional / (hedge_multiplier * hedge_price)
```

最终：

```text
net_delta = spot_delta + futures_delta
actual_bias_pct = net_delta * spot / abs(spot_notional) * 100
```

Delta Bias 定义是“目标净美元 Delta / 现货腿绝对美元名义本金”。`+5%` 表示保留现货腿名义的 5% 净多头；固定 USD Delta 是另一种输入模式，二者不能同时给。

跨指数现货套保保留分指数 Delta，并在组合里标记 `proxy=True`：没有真实 β/指数暴露时只能当代理。

---

## 6. 反向规模算法

`ifstress/sizing.py:174`：

```text
unit_loss = evaluate(scale=1, integer=False).worst_loss_usd
continuous = limit_usd / unit_loss
```

然后：

1. 固定比例模板：`floor(continuous)` 附近取整数包，比例本身是整数，整数包不会破坏比例。
2. 现货/美元中性模板：手数取整会破坏单调性，因此在连续解 ±20% 内做有界候选扫描，不做二分。
3. 每个候选都重新生成组合，并在**原始完整情景集**上重估，不是用线性外推代替。
4. 约束检查：单腿手数上限、总手数、保证金预算、Delta 容忍度、期限集中度、ADV×平仓天数、最大 gross。
5. 返回：连续理论规模、最大已验证整数规模、实际最坏损失、剩余预算、限制情景、下一档失败原因。
6. `w=0`：`status=not_binding`，明确说“本情景集下风险限额未约束”，不把无限规模当可交易。
7. `w` 无解或情景覆盖不足：`no_feasible` / 明确报错。

核心代码位置：`sizing.py:36`（约束指标）、`sizing.py:75`（约束检查）、`sizing.py:110`（候选重估）、`sizing.py:141`（候选生成）、`sizing.py:174`（主算法）。

---

## 7. 历史回放

`ifstress/historical.py:87` 的 `load_history` 同时支持：

- 宽表：`date, spot_IH..spot_IM, borrow_IH_1M..borrow_IM_9M`
- 长表：`date, index, node, spot, borrow`

`historical.py:304` 的 `build_historical_scenarios`：

```text
SpotReturn_i = S_hist_end,i / S_hist_start,i - 1
Δb_i,node     = b_hist_end,i,node - b_hist_start,i,node
```

- 同一窗口内四个指数、所有期限用同一组起止日期，保留相关性。
- Δb 按今天的实际剩余天数映射到 M1/M2/Q1/Q2；节点是 30/60/90/180/270 天。
- 默认线性插值；超出覆盖默认不外推，配置 `flat` 时单独标记并报告敏感性。
- 缺必要节点 → 整个窗口跳过并写原因，不填零、不用主力连续补造。
- 历史 P&L 在 `valuation.py` 的 `historical_curve` 分支重估，`Δb` 从百分点除以 100 后加到小数 Borrow。
- 主口径冻结今天 DTE、持仓和 FX，只提取纯冲击；跨到期不假装原合约仍在交易。

---

## 8. 报告与 CLI

`report.py:194` 写正向产物：

```text
summary.csv
scenario_results.csv
top10.csv
legs_worst.csv
legs_top10.csv
attribution_worst.csv
attribution_legs_worst.csv
config_used.json
config_digest.json
inputs_manifest.json
screen_summary.txt
```

`report.py:279` 写反向产物：

```text
sizing.csv
sizing_candidates.csv
sizing_config_used.json
sizing.html
screen_summary.txt
```

金额列用 `_usd` / `_cny` 后缀；百分比列用 `_pct`；限额另给 `_usd_million`。

`cli.py` 子命令：

```text
forward           正向压力
reverse           反向规模
history-import    历史 CSV 校验 / 合成历史生成
import-quotes     批量更新 16 条期货报价
list-strategies   策略目录
init              写空模板和模板目录
```

入口：`cli.py:507`（参数解析）、`cli.py:615`（`main`）。

---

## 9. 测试覆盖

`tests/test_acceptance.py` 共 26 个测试：

- 零冲击逐腿为零、USD/CNY 只换一次、Borrow 上升压低期货价
- IF 乘数 300；四腿负蝶式 3,600,000 CNY；±40 点盒子 4,800,000 CNY
- 15 点股息 Q1→Q2，空 100/多 100 → −450,000 CNY
- 13,431 核心组合、195 个绝对 Borrow/基差情景、Top 10 排序与并列
- BPV 公式、相对 Borrow 换算、基差 bp 按 tau 换算
- Δb 方向、插值与缺档跳过、到期跨越、换月 old/target
- 整数化不越限、空组合、零损失边界
- 全部非 custom 模板可构造
- 自定义现货 β 放大 P&L
- 现货浮亏不制造期货保证金缺口
- HTML 面板另有 10 项独立 Node 测试（`tests/dashboard_smoke.js`）

实际结果：Python 3.14.6 下 26/26 通过（1.129 秒）；Python 3.12.10 下 26/26 通过（1.189 秒）。详见 [`RESULTS.md`](RESULTS.md)。

---

## 10. HTML 面板 / Standalone dashboard

`dashboard/index.html` 是单文件、离线的可视化面板，不是 Python 包的一部分：

- 直接双击打开，或 `start dashboard\index.html`；无服务器、无 npm、无网络。
- 可编辑 4 个现货、4 个到期日、16 个年化 Borrow、16 个带方向手数。
- 三个模式：相对 Borrow、绝对 Borrow、基差 bp → Borrow；另有逐指数手动 spot/Borrow 覆盖。
- 计算口径：`F=S(1-bτ)`、`MV=lots*mult*F/FX`、`BPV=-MV/10000*τ`；归因为 spot + Borrow + 交互 + 残差。
- 输出：最差 10、选中情景矩阵、Borrow 曲线、归因、逐腿明细、全部情景 CSV。
- 面板刻意不含费用/保证金/历史回放/反向规模；这些用 Python CLI。
- 模型测试：`node tests/dashboard_smoke.js`（10 项，覆盖零冲击、BPV、相对/绝对 Borrow、基差换算、排序等）。

面板使用模型价，不与 CLI 的报价桥接逐分对齐；这是有意的简化。

---

## 11. 阅读源码的建议顺序

1. `pricing.py`：先把 tau、模型价、Borrow、桥接、股息桶看懂。
2. `config.py`：看 `build_market_state` 如何把 JSON 变成 16 腿快照。
3. `strategies.py`：看 `build_portfolio` 的三种权重模式。
4. `valuation.py`：看 `_future_stress_and_factors` 的六个 channel，再看 `evaluate_portfolio` 的汇总。
5. `scenarios.py`：看核心 13,431 的组合数学，再看扩展生成器。
6. `historical.py`：看窗口如何跳过缺档、Δb 如何映射。
7. `sizing.py`：看连续解、候选扫描、约束检查。
8. `report.py` / `cli.py`：最后看产物和命令行。

---

## 12. 已明确的边界

- 行情、历史 CSV、底层因子示例均为 `SYNTHETIC`，不是真实市场观察。
- 本机没有 Python 3.6.10 解释器；只做了 3.6 语法兼容检查，未做真实 3.6 运行时验证。
- 默认费用不扣减（`costs.apply_in_stress=false`），只展示。
- 保证金缺口使用期货 P&L，现货浮亏不计入期货账户现金。
- 跨指数套保在缺少 β/指数暴露时是代理；`spot_cross_hedge` 的 Delta Bias 偏差较大。
- 未纳入真实券源、盘中回放、交割/换月执行、ADV 和保证金预算，除非显式输入对应参数或数据。
- 所有结果都是风险分析，不构成交易指令。

---

## 13. Excel VBA 面板 / Excel dashboard

`excel/CSI_Futures_Stress_Dashboard.xlsm` 是同一模型价逻辑的 Excel 版本，用 VBA 按钮驱动，不需要 Python：

- 6 张表：`ReadMe`、`Inputs`、`Dashboard`、`Scenarios`、`LegDetail`、`CurveData`。
- 三种网格：相对 Borrow 561 条、绝对 Borrow 781 条、基差 bp → Borrow 451 条；另有手动单情景。
- 持仓口径：股票库存 USDm + 期货名义 USDm；`net_delta = stock + futures notional`，净 Bias = 净 Delta / 股票绝对值。
- 公式：`F0=S0(1-b0τ)`、`F1=S1(1-(b0+Δb)τ)`、`spot P&L = net_delta × spot`、`borrow P&L = -futures_notional × τ × Δb`、`BPV=-futures_notional/10000*τ`。
- 输出最差 10（点击下钻）、选中情景、4×4 期货 + Stock 列损益矩阵、Borrow 曲线、归因、20 腿明细（4 股票 + 16 期货）、只读手数换算表、CSV 导出。
- 源码：`excel/part1.bas`（表结构）、`part2.bas`（Dashboard/图表）、`part3.bas`（引擎/渲染）；合并版 `StressDashboard.bas`。
- 验证：相对 561（最差 −225,164；spot −180,000、Borrow −45,164）、绝对 781、基差 451；零冲击 P&L 0；手动 IF +50 bp +3,644（净期货空头）、BPV 72.88；导出 562 行；重置恢复 561 条。
- 不含报价桥接、费用、保证金、历史回放、股息与反向规模；这些用 Python CLI。详见 `excel/README.md`。

