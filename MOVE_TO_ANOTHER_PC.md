# 目录解读、迁移、参数与历史数据指南 / Layout, Migration, Parameters and History

本文回答四个问题：代码在哪里、如何迁移到另一台电脑、参数和压力测试方法在哪里调整、历史数据如何导入。所有命令均在项目根目录执行。

This guide answers four questions: where the code lives, how to move the project to another PC, where to change parameters and stress methodology, and how to import historical data. Run every command from the project root.

---

## 1. 目录解读 / Directory layout

```text
if_futures_stress/
├─ ifstress/                  # 全部业务代码，Python 包
│  ├─ __init__.py             # 版本号 1.0.0
│  ├─ __main__.py             # 支持 python -m ifstress
│  ├─ cli.py                  # 命令行入口、参数解析、运行编排
│  ├─ config.py               # 读取配置、应用覆盖、构建市场快照
│  ├─ pricing.py              # ACT/365、模型价、Borrow、桥接、插值、股息桶
│  ├─ scenarios.py            # 核心 13,431 情景与扩展/配对/网格情景生成
│  ├─ valuation.py            # 全量重估、逐腿/因子归因、保证金、USD 汇总
│  ├─ strategies.py           # 269 个策略模板、组合构建、Delta 对冲
│  ├─ sizing.py               # 反向规模：连续解、整数候选、约束验证
│  ├─ historical.py           # 宽表/长表历史 CSV、窗口、Δb 映射
│  ├─ report.py               # CSV、屏幕摘要、HTML、配置摘要
│  └─ utils.py                # JSON/CSV、日期、哈希、格式化
├─ dashboard/                 # 独立 HTML 可视化面板
│  ├─ index.html              # 单文件、离线、无需服务器
│  ├─ README.md               # 面板说明与公式
│  └─ screenshot.png          # 预览图
├─ excel/                     # 独立 Excel VBA 面板
│  ├─ CSI_Futures_Stress_Dashboard.xlsm  # 可直接打开的宏工作簿
│  ├─ README.md               # 输入、公式、宏安全与验证
│  ├─ dashboard.pdf / inputs.pdf          # 一页式面板与输入示例
│  ├─ part1.bas–part3.bas     # VBA 源码
│  ├─ screenshot.png          # 预览图
│  ├─ dashboard.pdf           # 单页面板 PDF
│  ├─ scenarios_export.csv    # 示例导出（562 行）
│  ├─ part1.bas part2.bas part3.bas      # 可编辑 VBA 源码
│  ├─ StressDashboard.bas     # 合并模块（含 Attribute）
│  └─ StressDashboard_run.bas # 供 COM 注入的合并源码
├─ tests/
│  ├─ __init__.py
│  ├─ test_acceptance.py      # 26 个 unittest，含验收数字
│  └─ dashboard_smoke.js      # 面板模型 Node 测试（10 项）
├─ config/                    # 唯一需要日常编辑的参数目录
│  ├─ market.json             # 快照、现货、到期日、16 条报价、Borrow、乘数、费用、保证金、底层因子
│  ├─ strategies.json         # 组合模板、腿比例、Delta Bias 默认值
│  └─ scenarios.json          # 冲击形状、强度、启用开关、扩展、历史、规模约束
├─ templates/                 # 可复制填写的 CSV/JSON 模板
│  ├─ history_wide_template.csv
│  ├─ history_long_template.csv
│  ├─ quotes_template.csv
│  ├─ custom_portfolio_template.csv
│  ├─ custom_portfolio_example.json
│  ├─ strategy_catalog.csv    # 269 个模板目录
│  └─ README.md
├─ data/
│  ├─ synthetic_history.csv   # 合成的 2015–2024 历史，仅演示，不是真实行情
│  └─ README.md
├─ examples/README.md         # 五套示例命令与结果（四套核心 + 绝对冲击）
├─ outputs/                   # 运行结果；可删除，不是代码
│  ├─ example_hypothetical_forward/
│  ├─ example_historical_forward/
│  ├─ example_hypothetical_reverse/
│  ├─ example_combined_reverse/
│  ├─ example_absolute_borrow/
│  ├─ absolute_reverse/       # 绝对冲击下的反向规模验证
│  └─ validation/
├─ README.md                  # 使用手册，英文在前、中文在后
├─ RESULTS.md                 # 实际运行记录与验收结果
├─ CODE_SUMMARY.md            # 代码结构导读
├─ python_source_bundle.txt   # 14 个 .py 的合并文本
├─ ABSOLUTE_SHOCKS.md         # 绝对 Borrow/基差与 BPV 公式
└─ MOVE_TO_ANOTHER_PC.md      # 本文
```

### 代码在哪里 / Where the code is

- **所有业务代码在 `ifstress/`**，入口是 `ifstress/cli.py`，也可以用 `python -m ifstress`。
- **测试在 `tests/test_acceptance.py`**；HTML 面板模型测试在 `tests/dashboard_smoke.js`。
- **HTML 面板代码在 `dashboard/index.html`**，是独立前端，不参与 Python 包导入；双击即可打开。
- **Excel VBA 面板在 `excel/`**，业务逻辑在 `excel/part1.bas`–`part3.bas`；日常使用直接打开 `.xlsm`，不需要导入代码。Excel 里持仓以 **USDm 股票库存 + USDm 期货名义**输入，净 Delta 自动计算；手数表只读，不参与计算。
- **`config/` 不是代码**，是运行时参数；改参数不需要改 Python。
- **`templates/`、`data/`、`examples/`** 是输入样例和说明。
- **`outputs/` 是结果**，可随时删除或换目录，不影响运行。

### 运行时数据流 / Runtime data flow

```text
config/*.json + CLI overrides
        │
        ▼
config.build_market_state()  ──►  16 条腿的基准价、tau、Borrow、乘数
        │
        ├── scenarios.generate_*()  ──►  假设情景
        ├── historical.build_*()    ──►  历史窗口情景
        ▼
strategies.build_portfolio()  ──►  持仓腿、手数、Delta、规模
        │
        ▼
valuation.evaluate_portfolio()  ──►  受压价、逐腿 P&L、归因、保证金
        │
        ▼
report.write_*()  ──►  CSV / screen_summary.txt / HTML
```

---

## 2. 挪到另一台电脑 / Move to another PC

### 2.1 需要复制什么

复制**整个项目文件夹**，或只复制以下内容：

```text
ifstress/
dashboard/
excel/
tests/
config/
templates/
data/
examples/
README.md
RESULTS.md
CODE_SUMMARY.md
MOVE_TO_ANOTHER_PC.md
```

`outputs/` 可以不复制；如果想让对方看到示例结果，再复制 `outputs/example_*`。不要复制 `__pycache__/`、`.pyc`、`.venv/`，它们与机器相关。

### 2.2 目标电脑要求

- Windows 10/11，PowerShell 5.1 或 PowerShell 7。
- Python 3.6.10 或更高版本；**不需要 pip install，不依赖 pandas/numpy/scipy**。
- 不需要联网，不需要数据库，不需要 Streamlit/CVXPY。
- 可选：Edge/Chrome 等现代浏览器，用于 `dashboard/index.html`；CLI 本身不需要浏览器。
- 可选：Microsoft Excel（Windows 或 Mac，支持 VBA）用于 `excel/CSI_Futures_Stress_Dashboard.xlsm`；打开时需允许宏。Excel 面板不需要 Python。

> 实际验证环境：Python 3.14.6 与 3.12.10 均 26/26 通过；本机没有 Python 3.6.10，因此 3.6 运行时未实测，只做了 `ast.parse(feature_version=(3,6))` 语法兼容检查。

### 2.3 迁移步骤

1. 在旧电脑把项目文件夹压缩为 zip，或直接复制文件夹到 U 盘/网盘。
2. 在新电脑解压到任意目录，例如：

   ```text
   D:\quant\if_futures_stress
   ```

3. 打开 PowerShell，进入项目根目录：

   ```powershell
   cd D:\quant\if_futures_stress
   ```

4. 确认 Python：

   ```powershell
   python --version
   py -0p
   ```

   如果是 3.6：

   ```powershell
   py -3.6 --version
   ```

5. 先跑测试，确认环境：

   ```powershell
   python -m unittest discover -v
   ```

   预期：`Ran 26 tests ... OK`。若中文输出乱码，先执行：

   ```powershell
   chcp 65001
   $env:PYTHONIOENCODING = "utf-8"
   ```

6. 跑一个最小正向示例：

   ```powershell
   python -m ifstress.cli forward `
     --strategy calendar_IF_M1_M2_long `
     --notional-usd 10000000 --integer `
     --groups core `
     --out-dir outputs\my_first_run
   ```

7. 看到 `outputs\my_first_run\screen_summary.txt` 和 CSV 即成功。

### 2.4 路径与配置注意事项

- 代码不依赖固定盘符；项目放在 `C:\`、`D:\` 或 `E:\` 都可以，只要从项目根目录运行。
- `config/*.json` 内的路径都是相对项目根目录的；如果改 `--history-csv`，用相对路径或绝对路径都可以。
- 换电脑后先看 `config_used.json` 里的 `valuation_date`、`fx_usdcny`、报价快照，不要直接拿旧快照做实盘。
- 如果目标机器默认编码不是 UTF-8，CSV 仍以 `utf-8-sig` 写出，Excel 可直接打开；控制台乱码只影响显示，不影响结果。
- 迁移后不要改 `ifstress/` 下的文件；先改 `config/`，这样最容易回滚。

### 2.5 打包命令（在旧电脑执行）

```powershell
cd D:\quant
Compress-Archive `
  -Path if_futures_stress\ifstress, `
        if_futures_stress\config, `
        if_futures_stress\templates, `
        if_futures_stress\data, `
        if_futures_stress\tests, `
        if_futures_stress\examples, `
        if_futures_stress\README.md, `
        if_futures_stress\RESULTS.md, `
        if_futures_stress\CODE_SUMMARY.md, `
        if_futures_stress\MOVE_TO_ANOTHER_PC.md `
  -DestinationPath if_futures_stress_portable.zip -Force
```

解压后目录结构保持不变，直接 `cd` 进去运行即可。

---

## 3. 参数在哪里调整 / Where to change parameters

### 3.1 优先级

```text
命令行参数  >  --config-dir / --market 指定 JSON  >  代码内置默认值
```

每次运行会把最终生效配置写到输出目录：

- `config_used.json`
- `config_digest.json`
- `inputs_manifest.json`
- 反向另有 `sizing_config_used.json`

### 3.2 参数总表

| 要改什么 | 文件 | 关键字段 | 临时覆盖 |
|---|---|---|---|
| 估值日 | `config/market.json` | `snapshot.valuation_date` | `--valuation-date 2026-12-05` |
| USDCNY | 同上 | `snapshot.fx_usdcny` | `--fx 7.0` |
| 指数现货 | 同上 | `indices.IF.spot` | `--spot IF=3900` |
| 四期限到期日 | 同上 | `expiries.common.M1..Q2` | `--expiries M1=2026-12-18` |
| 单品种覆盖到期日 | 同上 | `expiries.by_index.IF.M1` | `--expiries IF:M1=2026-12-18` |
| 16 条期货报价 | 同上 | `quotes.IF.M1.price` | `import-quotes` CSV |
| Borrow 曲线 | 同上 | `borrow_curve.IF.annual_pct` | `--borrow IF=4.8,4.9,5.0,5.0,5.1` |
| 合约乘数 | 同上 | `multipliers.IF` | 无 CLI，直接改 JSON |
| 手续费/滑点 | 同上 | `costs.fee_bps_gross`、`apply_in_stress` | 无 CLI |
| 保证金比例 | 同上 | `margin.initial_rate` | 反向 `--margin-budget-cny` 是预算约束 |
| 底层因子 | 同上 | `fundamental.financing_curve` 等 | 无 CLI |
| 策略模板/腿比例 | `config/strategies.json` | `templates[].legs[].ratio` | `--strategy`、`--custom-legs` |
| 情景形状/强度 | `config/scenarios.json` | `core.*`、`extensions.*` | `--severity`、`--groups` |
| 历史窗口 | `config/scenarios.json` | `historical.default_windows` | `--windows`、`--events` |
| 反向规模上限 | `config/scenarios.json` | `sizing.max_packs_hard_cap` | `--hard-cap` |
| 反向约束 | 命令行 | 无默认 | `--max-lots-per-leg` 等 |

### 3.3 最常用的四类改动

#### 改市场快照

```json
"snapshot": {
  "valuation_date": "2026-12-07",
  "fx_usdcny": 7.0
},
"indices": {
  "IF": {"spot": 3900.0}
}
```

改完先验证 JSON：

```powershell
python -c "import json; json.load(open('config/market.json', encoding='utf-8'))"
```

#### 改情景幅度

向量顺序：Spot 与 Basis 是 **IH/IF/IC/IM**，期限是 **M1/M2/Q1/Q2**。

```json
{
  "key": "parallel_up",
  "name": "Spot parallel +10%",
  "vector": [10, 10, 10, 10]
}
```

```json
{
  "key": "steepen",
  "name": "Term steepen",
  "vector": [-6, -2, 2, 6]
}
```

- `core.basis_shapes` 单位：年化百分点，正数 = 期货走强 = Borrow 下降。
- `extensions.basis_bp` 单位：相对现货 bp，不是年化 bp。
- `extensions.direct_points` 单位：指数点，不是百分比。

临时缩放全部情景：

```powershell
--severity 1.5
```

只跑核心：

```powershell
--groups core
```

加入自定义情景：在 `scenarios.json` 的 `manual_scenarios` 增加一条，然后：

```powershell
--groups core,manual
```

#### 改策略比例

```json
"legs": [
  {"kind": "futures", "index": "IF", "tenor": "M1", "side": "long",  "ratio": 1},
  {"kind": "futures", "index": "IF", "tenor": "M2", "side": "short", "ratio": 2},
  {"kind": "futures", "index": "IF", "tenor": "Q1", "side": "long",  "ratio": 1}
]
```

显式模板的 `id` 与自动生成模板相同时，显式模板优先。

#### 改 Delta Bias

```powershell
--delta-bias-pct 5
# 或
--delta-bias-usd 500000
```

两者不能同时使用。百分比定义是「目标净美元 Delta / 现货腿绝对美元名义本金」。

### 3.4 两个关键开关

1. `market.json` 的 `model.borrow_policy` 默认 `quote_implied`，会从报价反推 Borrow，手改 `borrow_curve` 可能被忽略。要强制使用手填曲线：

   ```json
   "model": {
     "borrow_policy": "user_curve"
   }
   ```

   或 `reject`：报价隐含 Borrow 与输入曲线偏差过大时直接报错。

2. 只改 `core.*` 的 `vector` 数值，13,431 不变；增删形状条目会改变网格数，必须同步 `core.expected_count` 和测试 `test_core_count_is_13431`，这是有意的事故保护。

---

## 4. 压力测试方法如何调整 / How to change the stress methodology

分三层，不要一上来改 Python。

### 第一层：只改情景参数（不改代码）

适合调整冲击大小、方向、启用哪些情景、跑多少组合。

- 核心 Spot/Basis/Term/Cross 形状：`config/scenarios.json` 的 `core`。
- 绝对 Borrow/基差组：`config/scenarios.json` 的 `absolute`；用 `--scenario-set absolute` 或 `--groups core,absolute`。
- 扩展通道：`extensions.direct_points`、`financing_bp`、`short_adjust_bp`、`dividend_*`、`residual_points`、`joint`。
- 强度：`--severity` 或 `active_severity`。
- 情景集合：`--groups core,extensions`；配对/网格：`--include-pairs`、`--include-grids`。
- 历史窗口：`--scenario-set historical`、`--windows 1,5,10`、`--events`。

这一层不会改变公式，只改变输入向量。

### 第二层：改基准桥接与历史映射（不改主公式）

- `market.json → model.borrow_policy`：`quote_implied` / `user_curve` / `reject`。
- `market.json → model.snapshot_policy`：`warn_and_use_config` / `reject` / `model_only`。
- `scenarios.json → historical.node_days`、`interpolation`、`extrapolation`。
- `--extrapolation flat|nearest|none`：控制超出历史节点覆盖时是否外推，外推会在报告里标记。

改这些会影响“基准价从哪里来、历史 Δb 怎么映射到今天”，但不会新增风险因子。

### 第三层：新增风险因子或新定价逻辑（改代码）

典型需求：加“汇率冲击”“分红税率”“跨品种相关性破裂”等。

需要改四处：

1. `ifstress/scenarios.py`
   - 在 `VALID_CHANNELS` 增加通道名（如果现有通道不够）。
   - 在 `generate_extension_scenarios()` 生成该通道的情景，或在 `manual_scenarios` 里直接写。
   - 在 `validate_scenario()` 增加向量校验。

2. `ifstress/valuation.py`
   - 在 `_future_stress_and_factors()` 增加该通道的受压价计算。
   - 在 `factor_pnl` 里增加归因项，确保“全量重估 − 单因子归因 = 交互项”仍对账。

3. `ifstress/report.py`
   - 归因表会自动读取 `factor_pnl`；如新增单位/列，补 `_attribution_rows` 和 CSV 列。

4. `tests/test_acceptance.py`
   - 至少加一个零冲击断言和一个已知数值断言。

不要做的事：

- 不要把直接点数冲击、综合基差冲击、底层因子冲击未经去重就相加。
- 不要把不同日期的各腿最差值拼成一个“历史情景”。
- 不要在缺数据时把代理值标成真实观测。
- 不要用 `sqrt(天数)` 把单日冲击放大成多日压力。

### 方法选择建议

| 目的 | 建议 |
|---|---|
| 看组合对现货涨跌的敏感度 | `--groups core`，Spot 形状 |
| 看基差/贴水变化 | 核心 Basis + Term，或用 `basis_bp` 扩展 |
| 看 Borrow 绝对动 bp | `--scenario-set absolute`；绝对 bp 与 BPV 见 `ABSOLUTE_SHOCKS.md` |
| 看 1M Borrow 相对 −10% | `absolute.relative_borrow_pct`，或手工 `term_bp=[-45,0,0,0]` |
| 看融资/融券/股息分解 | `extensions.financing_bp`、`short_adjust_bp`、`dividend_*` |
| 看历史极端窗口 | `--scenario-set historical`，1/5/10 日 |
| 看单一腿极端 | `--include-pairs`（120 对 × 双向 × 3 档） |
| 看独立有界最坏 | `--include-grids` 或 `independent_box_worst` 解析上界 |
| 给定损失反推规模 | `reverse`，不要先填 Notional |

---

## 5. 历史数据如何导进去 / Import historical data

### 5.1 支持两种 CSV

#### 宽表（推荐）

一行一个交易日，列包含四个指数 Spot 和 16 个 Borrow 节点：

```text
date,spot_IH,spot_IF,spot_IC,spot_IM,borrow_IH_1M,borrow_IH_2M,...,borrow_IM_9M,source,price_type,unit,interpolated
2020-01-02,3000,4000,5500,6000,3.5,3.6,...,7.0,EXAMPLE,CLOSE,percent,false
```

模板：`templates/history_wide_template.csv`。

#### 长表

一行一个 `date + index + node`：

```text
date,index,node,spot,borrow,source,price_type,unit,interpolated
2020-01-02,IF,1M,4000,4.8,EXAMPLE,CLOSE,percent,false
```

模板：`templates/history_long_template.csv`。

### 5.2 必填与单位

- `date`：`YYYY-MM-DD`。
- `spot_*`：指数点。
- `borrow_*`：年化 **百分比数值**，例如 `4.8` 表示 4.8%，不是 `0.048`。
- `source`：数据来源；真实数据写真实来源，合成数据必须带 `SYNTHETIC`。
- `price_type`：`CLOSE` / `SETTLEMENT` / `INTRADAY` 等。
- `unit`：`percent` 或 `points`，按列含义填写。
- `interpolated`：`true/false`，标记该行是否插值。
- 节点标签固定：`1M,2M,3M,6M,9M`，不要写 `30D`。
- 同一交易日四个指数必须在同一行/同一时点；不要混不同日期的 Spot 和 Borrow。

### 5.3 导入与校验

```powershell
python -m ifstress.cli history-import `
  --csv data\my_history.csv `
  --out-dir outputs\history_check
```

会输出日期范围、每个指数/节点的覆盖数、缺失和警告。若只是要一个合成示例：

```powershell
python -m ifstress.cli history-import `
  --synthetic-out data\synthetic_history.csv `
  --out-dir outputs\history_synthetic
```

### 5.4 跑历史压力

```powershell
python -m ifstress.cli forward `
  --scenario-set historical `
  --history-csv data\my_history.csv `
  --strategy spot_long_hedge_IF_M1 `
  --notional-usd 10000000 --integer `
  --windows 1,5,10 `
  --max-history-windows 30 `
  --out-dir outputs\my_hist_forward
```

反向：

```powershell
python -m ifstress.cli reverse `
  --scenario-set historical `
  --history-csv data\my_history.csv `
  --strategy calendar_IF_M1_M2_long `
  --limit-usd 1000000 `
  --windows 1,5,10 `
  --out-dir outputs\my_hist_reverse
```

合并假设 + 历史：

```powershell
--scenario-set combined
```

### 5.5 映射规则和限制

- 历史 Borrow 是 1M/2M/3M/6M/9M 节点；今天四条腿是实际 M1/M2/Q1/Q2 到期日，按**实际剩余天数**把 Δb 线性插值到各腿。
- 超出 30–270 天覆盖时，默认 `flat` 外推，并在报告里标记 `extrapolated`；也可 `--extrapolation nearest|none`。
- 缺某个指数或节点，该窗口**跳过**并说明原因，不填零、不用主力连续合约补造。
- 1/5/10 日窗口是同一历史起止日的联合冲击：`SpotReturn = S_end/S_start − 1`，`Δb = b_end − b_start`。
- 历史品种未上市（如 IM 早期）不回填；四品种合成组合没有完整覆盖的窗口不排名。
- 历史回放冻结今天 DTE、持仓和 FX；不模拟跨到期换月，不把历史单日变化乘 √n。
- 合成历史 `data/synthetic_history.csv` 只用于演示，不能标成历史观察。

---

## 6. 最短上手顺序 / Shortest path

```powershell
cd D:\quant\if_futures_stress
python -m unittest discover -v
node tests\dashboard_smoke.js
start dashboard\index.html
python -m ifstress.cli forward --strategy calendar_IF_M1_M2_long --notional-usd 10000000 --integer --groups core --out-dir outputs\run1
python -m ifstress.cli reverse --strategy spot_long_hedge_IF_M1 --limit-usd 1000000 --groups core --out-dir outputs\run2
```

先看 `outputs\run1\screen_summary.txt` 和 `outputs\run2\screen_summary.txt`，再读 `README.md` 与 `RESULTS.md`。HTML 面板直接双击 `dashboard\index.html`，不需要先跑 Python。

---

## 7. 一句话总结 / One-line summary

代码在 `ifstress/`；参数在 `config/`；情景方法先改 `scenarios.json`，再改 `scenarios.py`/`valuation.py`；历史数据填 `templates/history_wide_template.csv` 后用 `history-import` 校验，再用 `--scenario-set historical` 回放；迁移时复制整个文件夹、安装 Python 3.6+、先跑 `python -m unittest discover -v`；HTML 面板另跑 `node tests\dashboard_smoke.js`。
