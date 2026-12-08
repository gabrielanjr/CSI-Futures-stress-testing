"""Reverse sizing: given a stress-loss limit, find the largest verified position.

The continuous solution is ``limit / worst_loss_per_pack`` only when P&L is
linear in size.  Fixed-ratio futures templates satisfy that condition.  Spot
hedges and dollar-neutral templates round futures lots, which breaks
monotonicity; those use a bounded candidate scan around the continuous point
and every candidate is revalued on the original full scenario set.

No binary search is used unless monotonicity is guaranteed by construction.
"""
import math

from .pricing import INDEX_ORDER, TENOR_ORDER
from .strategies import (build_portfolio, get_template, leg_key)
from .utils import UserError, floor_int, safe_div, fmt_usd, fmt_cny


def _constraints_from_inputs(max_lots_per_leg=None, max_lots_total=None,
                             margin_budget_cny=None, delta_tolerance_usd=None,
                             tenor_concentration_limit=None,
                             adv_contracts_per_day=None,
                             liquidation_days=None,
                             max_gross_usd=None):
    return {
        "max_lots_per_leg": max_lots_per_leg,
        "max_lots_total": max_lots_total,
        "margin_budget_cny": margin_budget_cny,
        "delta_tolerance_usd": delta_tolerance_usd,
        "tenor_concentration_limit": tenor_concentration_limit,
        "adv_contracts_per_day": adv_contracts_per_day,
        "liquidation_days": liquidation_days,
        "max_gross_usd": max_gross_usd,
    }


def constraint_metrics(portfolio, market, result, constraints):
    fx = float(market["fx_usdcny"])
    lots = []
    tenor_gross = {}
    for pos in portfolio["positions"]:
        if pos["kind"] != "future":
            continue
        lots.append(abs(float(pos["quantity"])))
        m = (market.get("legs_by_key") or {}).get(pos["leg_key"])
        if m is None:
            m = market["legs"][pos["index"]][pos["tenor"]]
        notional = abs(float(pos["quantity"])) * float(m["multiplier"]) * float(m["base_price"])
        tenor_gross[pos["tenor"]] = tenor_gross.get(pos["tenor"], 0.0) + notional
    total_tenor = sum(tenor_gross.values())
    max_tenor_share = max(tenor_gross.values()) / total_tenor if total_tenor > 0 else 0.0
    net_delta_usd = 0.0
    for idx in INDEX_ORDER:
        d = portfolio["delta_by_index_cny_per_point"].get(idx, 0.0)
        spot = float(market["indices"][idx]["spot"])
        net_delta_usd += d * spot / fx
    delta_target_usd = 0.0
    if portfolio.get("target_net_delta_cny_per_point") is not None:
        spot0 = float(market["indices"][portfolio["positions"][0]["index"]]["spot"])
        delta_target_usd = portfolio["target_net_delta_cny_per_point"] * spot0 / fx
    metrics = {
        "max_leg_lots": max(lots) if lots else 0.0,
        "total_lots": sum(lots),
        "max_tenor_share": max_tenor_share,
        "tenor_gross_cny": tenor_gross,
        "net_delta_usd": net_delta_usd,
        "delta_target_usd": delta_target_usd,
        "delta_deviation_usd": net_delta_usd - delta_target_usd,
        "margin_usage_cny": result["margin_required_cny"] + max(0.0, -result.get("futures_pnl_cny", 0.0)),
        "gross_usd": portfolio["gross_notional_usd"],
        "worst_loss_usd": result["stress_loss_usd"],
    }
    return metrics


def check_constraints(metrics, constraints):
    violations = []
    if constraints.get("max_lots_per_leg") is not None:
        if metrics["max_leg_lots"] > float(constraints["max_lots_per_leg"]) + 1e-9:
            violations.append("max lots per leg: %.2f > %.2f" % (
                metrics["max_leg_lots"], float(constraints["max_lots_per_leg"])))
    if constraints.get("max_lots_total") is not None:
        if metrics["total_lots"] > float(constraints["max_lots_total"]) + 1e-9:
            violations.append("max total lots: %.2f > %.2f" % (
                metrics["total_lots"], float(constraints["max_lots_total"])))
    if constraints.get("margin_budget_cny") is not None:
        if metrics["margin_usage_cny"] > float(constraints["margin_budget_cny"]) + 1e-6:
            violations.append("margin budget: %.2f CNY > %.2f CNY" % (
                metrics["margin_usage_cny"], float(constraints["margin_budget_cny"])))
    if constraints.get("delta_tolerance_usd") is not None:
        if abs(metrics["delta_deviation_usd"]) > float(constraints["delta_tolerance_usd"]) + 1e-6:
            violations.append("Delta tolerance: |%.2f| USD > %.2f USD" % (
                metrics["delta_deviation_usd"], float(constraints["delta_tolerance_usd"])))
    if constraints.get("tenor_concentration_limit") is not None:
        if metrics["max_tenor_share"] > float(constraints["tenor_concentration_limit"]) + 1e-9:
            violations.append("tenor concentration: %.4f > %.4f" % (
                metrics["max_tenor_share"], float(constraints["tenor_concentration_limit"])))
    if constraints.get("max_gross_usd") is not None:
        if metrics["gross_usd"] > float(constraints["max_gross_usd"]) + 1e-6:
            violations.append("max gross USD: %.2f > %.2f" % (
                metrics["gross_usd"], float(constraints["max_gross_usd"])))
    if (constraints.get("adv_contracts_per_day") is not None
            and constraints.get("liquidation_days") is not None):
        cap = float(constraints["adv_contracts_per_day"]) * float(constraints["liquidation_days"])
        if metrics["max_leg_lots"] > cap + 1e-9:
            violations.append("ADV x liquidation days: %.2f > %.2f lots" % (
                metrics["max_leg_lots"], cap))
    return violations


def evaluate_candidate(template, market, configs, scenarios, scale,
                       integer_scale, delta_bias_pct=None, delta_bias_usd=None,
                       constraints=None):
    portfolio = build_portfolio(
        template, market, configs, scale=scale, integer_scale=integer_scale,
        delta_bias_pct=delta_bias_pct, delta_bias_usd=delta_bias_usd)
    results = []
    for sc in scenarios:
        # Local import avoids a module cycle at import time.
        from .valuation import evaluate_portfolio
        results.append(evaluate_portfolio(portfolio, sc, market, configs))
    worst = min(results, key=lambda r: (-r["stress_loss_cny"], r["scenario_id"]))
    metrics = constraint_metrics(portfolio, market, worst, constraints or {})
    violations = check_constraints(metrics, constraints or {})
    return {
        "scale": float(scale),
        "integer_scale": bool(integer_scale),
        "portfolio": portfolio,
        "worst_result": worst,
        "worst_loss_cny": worst["stress_loss_cny"],
        "worst_loss_usd": worst["stress_loss_usd"],
        "worst_scenario_id": worst["scenario_id"],
        "metrics": metrics,
        "violations": violations,
        "feasible": not violations,
        "gross_notional_usd": portfolio["gross_notional_usd"],
        "gross_notional_cny": portfolio["gross_notional_cny"],
        "positions": portfolio["leg_summary"],
    }


def _candidate_scales(continuous, template, max_cap, scan_limit):
    """Bounded integer candidates around the continuous solution.

    Fixed-ratio templates are exact at integer packs, so only the floor and a
    small neighbourhood are tried.  Rounded spot/dollar-neutral templates get a
    wider window because lot rounding is not monotone.
    """
    if continuous <= 0:
        return [0]
    floor_n = int(math.floor(continuous))
    family = template.get("family", "")
    weighting = template.get("weighting", "")
    if weighting in ("spot_delta_bias", "equal_notional"):
        radius = max(3, int(math.ceil(continuous * 0.20)))
        lo = max(1, floor_n - radius)
        hi = min(int(max_cap), floor_n + radius)
    else:
        lo = max(1, floor_n - 2)
        hi = min(int(max_cap), floor_n + 3)
    values = set([0])
    for n in range(lo, hi + 1):
        values.add(n)
    values.add(min(int(max_cap), floor_n))
    values.add(min(int(max_cap), floor_n + 1))
    values = sorted(v for v in values if v <= max_cap)
    if len(values) > scan_limit:
        # Keep the continuous neighbourhood, never silently drop the upper end.
        mid = len(values) // 2
        half = max(1, scan_limit // 2)
        values = sorted(set(values[:half] + values[-half:]))
    return values


def size_strategy(template_id, market, configs, scenarios, limit_usd,
                  scenario_source="hypothetical", constraints=None,
                  delta_bias_pct=None, delta_bias_usd=None,
                  hard_cap=None):
    """Find the largest verified integer position under a USD loss limit.

    Returns a report dict with the continuous theoretical scale, the verified
    integer scale, all tested candidates, the binding scenario/constraint, and
    the next failed candidate if one was checked.
    """
    if limit_usd is None or float(limit_usd) <= 0:
        raise UserError("Reverse sizing needs a positive stress-loss limit in USD.")
    if not scenarios:
        raise UserError("Reverse sizing needs at least one scenario.")
    template = get_template(configs["strategies"], template_id)
    if template.get("custom"):
        raise UserError("Reverse sizing a custom placeholder requires an explicit custom "
                        "portfolio path, not a template scan.")
    fx = float(market["fx_usdcny"])
    limit_usd = float(limit_usd)
    limit_cny = limit_usd * fx
    sizing_cfg = configs["scenarios"].get("sizing", {})
    cap = int(hard_cap if hard_cap is not None
              else sizing_cfg.get("max_packs_hard_cap", 1000000))
    scan_limit = int(sizing_cfg.get("candidate_scan_limit", 400))
    constraints = constraints or _constraints_from_inputs()

    # Per-unit worst loss.  Continuous quantities are used here so the ratio is
    # exact before any integer rounding.
    unit = evaluate_candidate(template, market, configs, scenarios, 1.0,
                              integer_scale=False,
                              delta_bias_pct=delta_bias_pct,
                              delta_bias_usd=delta_bias_usd,
                              constraints={})
    w_unit_cny = unit["worst_loss_cny"]
    w_unit_usd = unit["worst_loss_usd"]
    if w_unit_cny <= 0:
        continuous = None
        status = "not_binding"
        candidates = []
        best = None
        next_failed = None
        binding = "No stress loss at one pack under this scenario set; limit not binding."
        tested = [unit]
    else:
        continuous = limit_usd / w_unit_usd
        capped = continuous > cap
        status = "verified_max"
        scales = _candidate_scales(continuous, template, cap, scan_limit)
        tested = []
        feasible = []
        failed = []
        for n in scales:
            cand = evaluate_candidate(
                template, market, configs, scenarios, n, integer_scale=True,
                delta_bias_pct=delta_bias_pct, delta_bias_usd=delta_bias_usd,
                constraints=constraints)
            cand["loss_ok"] = cand["worst_loss_usd"] <= limit_usd + 1e-6
            cand["feasible"] = cand["feasible"] and cand["loss_ok"]
            if not cand["loss_ok"]:
                cand["violations"] = list(cand["violations"]) + [
                    "stress loss: %.2f USD > %.2f USD" % (
                        cand["worst_loss_usd"], limit_usd)]
            tested.append(cand)
            if cand["feasible"]:
                feasible.append(cand)
            else:
                failed.append(cand)
        best = max(feasible, key=lambda c: c["scale"]) if feasible else None
        # Check one scale above the best for the "next failure reason".
        next_failed = None
        if best is not None:
            nxt = best["scale"] + 1
            if nxt <= cap:
                nxt_cand = evaluate_candidate(
                    template, market, configs, scenarios, nxt, integer_scale=True,
                    delta_bias_pct=delta_bias_pct, delta_bias_usd=delta_bias_usd,
                    constraints=constraints)
                nxt_cand["loss_ok"] = nxt_cand["worst_loss_usd"] <= limit_usd + 1e-6
                nxt_cand["feasible"] = nxt_cand["feasible"] and nxt_cand["loss_ok"]
                if not nxt_cand["loss_ok"]:
                    nxt_cand["violations"] = list(nxt_cand["violations"]) + [
                        "stress loss: %.2f USD > %.2f USD" % (
                            nxt_cand["worst_loss_usd"], limit_usd)]
                next_failed = nxt_cand
        if best is None:
            status = "no_feasible"
            binding = "No positive integer candidate passed all constraints."
        else:
            if capped:
                status = "capped"
            binding = best["violations"][0] if best["violations"] else "stress loss limit"
            if next_failed is not None and next_failed["violations"]:
                binding = next_failed["violations"][0]
    # Continuous gross notional uses the continuous portfolio if available.
    continuous_gross_usd = None
    continuous_scale = continuous
    if w_unit_cny > 0 and continuous is not None:
        continuous_gross_usd = unit["gross_notional_usd"] * continuous
    result = {
        "template_id": template_id,
        "template_name": template.get("name", template_id),
        "scenario_source": scenario_source,
        "scenario_count": len(scenarios),
        "limit_usd": limit_usd,
        "limit_cny": limit_cny,
        "fx_usdcny": fx,
        "worst_loss_per_pack_usd": w_unit_usd,
        "worst_loss_per_pack_cny": w_unit_cny,
        "per_pack_scenario": unit["worst_scenario_id"],
        "continuous_scale": continuous_scale,
        "continuous_gross_usd": continuous_gross_usd,
        "status": status,
        "verified_scale": best["scale"] if best else 0,
        "verified_scale_integer": int(best["scale"]) if best else 0,
        "verified_loss_usd": best["worst_loss_usd"] if best else 0.0,
        "verified_loss_cny": best["worst_loss_cny"] if best else 0.0,
        "verified_gross_usd": best["gross_notional_usd"] if best else 0.0,
        "verified_gross_cny": best["gross_notional_cny"] if best else 0.0,
        "remaining_budget_usd": (limit_usd - best["worst_loss_usd"]) if best else limit_usd,
        "binding": binding,
        "next_failure": next_failed,
        "best": best,
        "tested_candidates": tested,
        "candidate_count": len(tested),
        "constraints": constraints,
        "constraints_note": sizing_cfg.get("constraints_note", ""),
        "method": ("continuous limit/w then integer candidate verification" if w_unit_cny > 0
                   else "no-loss scenario set"),
        "monotonicity_note": ("Fixed-ratio futures P&L is linear; integer packs preserve the "
                              "ratio. Spot/rounded templates are scanned because lot rounding "
                              "can break monotonicity."),
    }
    return result


def sizing_report_lines(report):
    lines = []
    lines.append("Reverse sizing: %s" % report["template_name"])
    lines.append("Scenario source: %s (%d scenarios)" % (
        report["scenario_source"], report["scenario_count"]))
    lines.append("Limit: %s / %s at USDCNY %.4f" % (
        fmt_usd(report["limit_usd"]), fmt_cny(report["limit_cny"]), report["fx_usdcny"]))
    lines.append("Worst loss per pack: %s (scenario %s)" % (
        fmt_usd(report["worst_loss_per_pack_usd"]), report["per_pack_scenario"]))
    if report["continuous_scale"] is None:
        lines.append("Continuous theoretical scale: not binding (zero worst loss).")
    else:
        lines.append("Continuous theoretical scale: %s packs (gross %s)." % (
            "{:,.4f}".format(report["continuous_scale"]),
            fmt_usd(report["continuous_gross_usd"] or 0.0)))
    lines.append("Verified integer scale: %d packs; gross %s; worst loss %s; "
                 "remaining budget %s." % (
                     report["verified_scale_integer"], fmt_usd(report["verified_gross_usd"]),
                     fmt_usd(report["verified_loss_usd"]), fmt_usd(report["remaining_budget_usd"])))
    if report["best"]:
        wr = report["best"]["worst_result"]
        lines.append("Borrow exposure at worst: signed MV %s; BPV %s per +1 bp; "
                     "worst reval %s (BPV approx %s)." % (
                         fmt_usd(wr["borrow_mv_cny"] / report["fx_usdcny"]),
                         fmt_usd(wr["borrow_bpv_cny"] / report["fx_usdcny"]),
                         fmt_usd(wr["borrow_reval_pnl_cny"] / report["fx_usdcny"]),
                         fmt_usd(wr["borrow_approx_pnl_cny"] / report["fx_usdcny"])))
    lines.append("Status: %s. Binding constraint at the next integer scale: %s" % (
        report["status"], report["binding"]))
    if report["best"]:
        lines.append("Worst scenario at verified size: %s" % report["best"]["worst_scenario_id"])
        for pos in report["best"]["positions"]:
            if pos["kind"] == "spot":
                lines.append("  %s spot: notional %s" % (
                    pos["index"], fmt_cny(pos["notional_cny"])))
            else:
                lines.append("  %s %s %s: %s lots, notional %s" % (
                    pos["index"], pos["tenor"], pos["kind"], pos["quantity"],
                    fmt_cny(pos["notional_cny"])))
    if report["next_failure"]:
        nf = report["next_failure"]
        lines.append("Next scale %d fails: %s" % (nf["scale"], "; ".join(nf["violations"])))
    unapplied = []
    for key in ("max_lots_per_leg", "max_lots_total", "margin_budget_cny",
                "delta_tolerance_usd", "tenor_concentration_limit",
                "adv_contracts_per_day", "max_gross_usd"):
        if report["constraints"].get(key) is None:
            unapplied.append(key)
    if unapplied:
        lines.append("Constraints not supplied and therefore not applied: %s" % ", ".join(unapplied))
    return "\n".join(lines)
