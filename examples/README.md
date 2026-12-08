# Examples / 示例

Run these from the repository root (`D:\quant\if_futures_stress`). All five use the synthetic snapshot `SYN-2026-12-04-1500` and FX 6.7000. The outputs are demonstration calculations only; they are not historical observations, market forecasts or capacity estimates.

在仓库根目录（`D:\quant\if_futures_stress`）运行。五套示例均使用合成快照 `SYN-2026-12-04-1500` 与 FX 6.7000。输出仅用于演示计算，不是历史观察、市场预测或容量估计。

## 1. Hypothetical forward / 假设正向

```powershell
python -m ifstress.cli forward `
  --strategy calendar_IF_M1_M2_long `
  --notional-usd 10000000 --integer `
  --groups core `
  --out-dir outputs\example_hypothetical_forward
```

13,431 core scenarios; 29 packs; worst loss USD 152,129 / CNY 1,019,262.

13,431 个核心情景；29 包；最坏损失 USD 152,129 / CNY 1,019,262。

## 2. Synthetic historical forward / 合成历史正向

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

95 historical windows; 0 skipped; worst loss USD 705,614 at the synthetic 10-day window ending 2015-02-11.

95 个历史窗口；0 个跳过；最坏损失 USD 705,614，出现在截至 2015-02-11 的合成 10 日窗口。

## 3. Hypothetical reverse / 假设反向

```powershell
python -m ifstress.cli reverse `
  --strategy spot_long_hedge_IF_M1 `
  --limit-usd 1000000 `
  --groups core `
  --out-dir outputs\example_hypothetical_reverse
```

96 packs verified; worst loss USD 989,473; next 97 fails at USD 1,001,927.82.

已验证 96 包；最坏损失 USD 989,473；下一档 97 包失败，损失 USD 1,001,927.82。

## 4. Combined historical + hypothetical reverse / 历史与假设合并反向

```powershell
python -m ifstress.cli reverse `
  --strategy calendar_IF_M1_M2_long `
  --limit-usd 1000000 `
  --scenario-set combined `
  --history-csv data\synthetic_history.csv `
  --windows 1,5,10 --max-history-windows 30 `
  --out-dir outputs\example_combined_reverse
```

13,596 scenarios; 146 packs verified; worst loss USD 993,672 from the direct roll-crowding extension; next 147 fails at USD 1,000,477.61.

13,596 个情景；已验证 146 包；最坏损失 USD 993,672，来自换月拥挤直接点数扩展；下一档 147 包失败，损失 USD 1,000,477.61。

## 5. Absolute Borrow/basis stress / 绝对 Borrow/基差压力

```powershell
python -m ifstress.cli forward `
  --strategy spot_long_hedge_IF_M1 `
  --notional-usd 10000000 --integer `
  --scenario-set absolute `
  --out-dir outputs\example_absolute_borrow
```

195 absolute scenarios (separate from the 13,431 core grid); 10 packs; worst loss USD 222,886 / CNY 1,493,337 at `abs:basis:up_200:up_10`; futures BPV USD +38 per +1 bp; borrow full revaluation USD −200,776 vs BPV approx USD −200,406. See `ABSOLUTE_SHOCKS.md` for the `-q/tau` and BPV formulas.

195 个绝对情景（独立于 13,431 核心网格）；10 包；最坏损失 USD 222,886 / CNY 1,493,337，情景 `abs:basis:up_200:up_10`；期货 BPV 每 +1 bp 为 USD +38；Borrow 全量重估 USD −200,776，BPV 近似 USD −200,406。`-q/tau` 与 BPV 公式见 `ABSOLUTE_SHOCKS.md`。
