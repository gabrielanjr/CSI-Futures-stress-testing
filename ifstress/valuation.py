"""Full revaluation of a portfolio under one scenario.

All intermediate P&L is CNY index-point value; USD conversion happens exactly
once at the end.  Stress loss is max(0, -P&L): losses are negative P&L.

Model conventions
-----------------
``F_model = S * (1 - b * tau)`` with ACT/365 ``tau`` and ``b`` the annualised
implied borrow in decimal.  A positive basis-level/term shock *strengthens*
futures: it lowers ``b`` by the shock.  A positive direct-point shock is added
to the futures price.

For market-anchored legs the bridge is::

    F_stress = F_market + F_model(stress) - F_model(base)

so a zero shock is exactly zero P&L even when the model does not reproduce the
market quote.  Without a quote the model price is the base.
"""
import heapq
import math

from .pricing import (INDEX_ORDER, TENOR_ORDER, bridge_futures, model_futures,
                      interpolate_curve, cumulative_buckets, migrate_dividend_buckets,
                      PricingError)
from .utils import UserError, safe_div

FACTOR_KEYS = ("spot", "basis_level", "basis_bp", "term", "financing",
               "short_adjust", "dividend", "residual", "direct", "convergence",
               "borrow")
FACTOR_LABELS = {
    "spot": "Spot return",
    "basis_level": "Basis level",
    "borrow": "Absolute borrow move",
    "basis_bp": "Basis (spot-relative bp)",
    "term": "Term structure",
    "financing": "Financing rate",
    "short_adjust": "Securities-lending adjustment",
    "dividend": "Expected dividends",
    "residual": "Residual basis",
    "direct": "Direct futures points",
    "convergence": "Futures-to-spot convergence",
}


def _empty_factors():
    return dict((k, 0.0) for k in FACTOR_KEYS)


def _add_factor(target, key, value):
    target[key] = target.get(key, 0.0) + value


def _idx(index):
    if index not in INDEX_ORDER:
        raise UserError("Unknown index %r." % index)
    return INDEX_ORDER.index(index)


def _tenor(tenor):
    if tenor not in TENOR_ORDER:
        raise UserError("Unknown tenor %r." % tenor)
    return TENOR_ORDER.index(tenor)


def _get_vec(sc, field):
    vec = sc.get(field)
    if vec is None:
        return [0.0, 0.0, 0.0, 0.0]
    return [float(x) for x in vec]


def _cumulative_dividend(index, tau_days, market):
    """Cumulative expected dividend points at a leg's remaining days.

    ``dividend_buckets`` in market.json are cumulative points at the configured
    node days, with an implicit (0, 0) point.  Linear interpolation is used
    inside the node range; beyond the last node the last value is held flat.
    """
    fundamental = market.get("fundamental", {})
    nodes = fundamental.get("dividend_nodes", [30, 60, 90, 180, 270])
    curves = fundamental.get("dividend_buckets", {})
    if index not in curves:
        return 0.0
    xs = [0.0] + [float(x) for x in nodes]
    ys = [0.0] + [float(x) for x in curves[index]]
    interp = interpolate_curve(tau_days, xs, ys, mode="linear")
    return float(interp["value"] or 0.0)


def _cumulative_dividend_with_changes(index, tenor_idx, tau_days, market, sc):
    """Base dividend plus bucket changes.

    Bucket changes are cumulative-by-tenor changes: a change of -15 points in
    bucket 3 and +15 in bucket 4 makes leg 3's price +15 and leaves leg 4
    unchanged, because the fourth leg still spans both buckets.
    """
    base = _cumulative_dividend(index, tau_days, market)
    pct = sc.get("dividend_change_pct")
    if pct is not None:
        base = base * (1.0 + float(pct) / 100.0)
    pct_by_bucket = sc.get("dividend_change_pct_by_bucket")
    if pct_by_bucket is not None:
        # Apply each bucket percentage to the marginal cumulative amount of
        # that bucket (difference between adjacent nodes), then accumulate.
        vals = [float(x) for x in pct_by_bucket]
        cumulative = 0.0
        for i in range(tenor_idx + 1):
            cumulative += base * vals[i] / 100.0
        base += cumulative
    changes = sc.get("dividend_bucket_changes")
    if changes is not None:
        cumulative = 0.0
        for i in range(tenor_idx + 1):
            cumulative += float(changes[i])
        base += cumulative
    return max(0.0, base)


def _curve_value(index, field, tau_days, market):
    fundamental = market.get("fundamental", {})
    nodes = fundamental.get("curve_nodes", [30, 60, 90, 180, 270])
    curves = fundamental.get(field, {})
    if index not in curves:
        raise UserError("Fundamental curve %s is missing for %s." % (field, index))
    xs = [float(x) for x in nodes]
    ys = [float(x) for x in curves[index]]
    interp = interpolate_curve(tau_days, xs, ys, mode="linear")
    return float(interp["value"] or 0.0) / 100.0  # stored as annual percent


def _points_value(index, field, tau_days, market):
    fundamental = market.get("fundamental", {})
    nodes = fundamental.get("curve_nodes", [30, 60, 90, 180, 270])
    curves = fundamental.get(field, {})
    if index not in curves:
        return 0.0
    xs = [float(x) for x in nodes]
    ys = [float(x) for x in curves[index]]
    interp = interpolate_curve(tau_days, xs, ys, mode="linear")
    return float(interp["value"] or 0.0)


def _leg_tau_days(leg):
    return float(leg.get("dte_days", leg.get("tau_days", 0.0)))


def _future_base(leg):
    return {
        "S": float(leg["spot"]),
        "b": float(leg.get("base_borrow", leg.get("borrow_used", 0.0))),
        "tau": float(leg["tau"]),
        "anchor": float(leg["base_price"]),
        "base_model": float(leg["base_model_price"]),
    }


def _borrow_delta_bp(leg, sc):
    """Absolute annualised borrow change in bp for a borrow-channel scenario.

    Drivers, exactly one of which is present:
      * ``borrow_bp``       - absolute parallel/index delta b in bp;
      * ``borrow_rel_pct``  - percent of the leg's base borrow (1M -10% ann.);
      * ``basis_spot_bp``   - spot-relative futures basis move q bp, converted
                              by ``delta_b_bp = -q / tau``.

    ``term_bp`` is an additional tenor-shaped absolute bp move.  Positive
    delta b widens the futures discount and lowers the futures price.
    """
    if sc.get("channel") != "borrow":
        return 0.0
    idx = _idx(leg["index"])
    ti = _tenor(leg["tenor"])
    cross = _get_vec(sc, "cross_index")[idx]
    term_bp = _get_vec(sc, "term_bp")[ti] * cross if "term_bp" in sc else 0.0
    if "basis_spot_bp" in sc:
        q = _get_vec(sc, "basis_spot_bp")[idx]
        tau = float(leg["tau"])
        return -q / tau + term_bp
    if "borrow_rel_pct" in sc:
        b = float(leg.get("base_borrow", leg.get("borrow_used", 0.0)))
        return b * 10000.0 * _get_vec(sc, "borrow_rel_pct")[idx] / 100.0 + term_bp
    return _get_vec(sc, "borrow_bp")[idx] + term_bp


def _future_stress_and_factors(leg, pos, sc, market):
    """Return (stress_price, total_pnl_cny, factor_pnl_dict)."""
    idx = _idx(leg["index"])
    ti = _tenor(leg["tenor"])
    mult = float(leg["multiplier"])
    qty = float(pos["quantity"])
    base = _future_base(leg)
    S = base["S"]
    b = base["b"]
    tau = base["tau"]
    anchor = base["anchor"]
    base_model = base["base_model"]
    spot_pct = _get_vec(sc, "spot_pct")[idx]
    S_st = S * (1.0 + spot_pct / 100.0)
    if S_st <= 0:
        raise PricingError("Scenario %s gives non-positive spot for %s." % (sc["id"], leg["index"]))
    factors = _empty_factors()
    channel = sc.get("channel", "curve")

    def leg_pnl(price):
        return qty * mult * (price - anchor)

    if channel == "historical_curve":
        key = INDEX_ORDER[idx]
        tenor_key = TENOR_ORDER[ti]
        spot_ret = float(sc.get("spot_returns", {}).get(key, 0.0))
        S_st = S * (1.0 + spot_ret)
        if S_st <= 0:
            raise PricingError("Scenario %s gives non-positive spot for %s." % (
                sc["id"], leg["index"]))
        db = float(sc.get("borrow_changes", {}).get(key, {}).get(tenor_key, 0.0)) / 100.0
        factors["spot"] += leg_pnl(bridge_futures(
            anchor, base_model, model_futures(S_st, b, tau)))
        factors["basis_level"] += leg_pnl(bridge_futures(
            anchor, base_model, model_futures(S, b + db, tau)))
        f_st_model = model_futures(S_st, b + db, tau)
        f_stress = bridge_futures(anchor, base_model, f_st_model)
        total = leg_pnl(f_stress)
    elif channel in ("curve",):
        basis = _get_vec(sc, "basis_level_pct")[idx]
        term = _get_vec(sc, "term_curve_pct")[ti]
        cross = _get_vec(sc, "cross_index")[idx]
        term_effect = term * cross
        b_st = b - basis / 100.0 - term_effect / 100.0
        f_st_model = model_futures(S_st, b_st, tau)
        f_stress = bridge_futures(anchor, base_model, f_st_model)
        factors["spot"] += leg_pnl(bridge_futures(anchor, base_model,
                                                  model_futures(S_st, b, tau)))
        factors["basis_level"] += leg_pnl(bridge_futures(anchor, base_model,
                                                         model_futures(S, b - basis / 100.0, tau)))
        factors["term"] += leg_pnl(bridge_futures(anchor, base_model,
                                                  model_futures(S, b - term_effect / 100.0, tau)))
        total = leg_pnl(f_stress)
    elif channel == "borrow":
        db_bp = _borrow_delta_bp(leg, sc)
        db = db_bp / 10000.0
        b_st = b + db
        f_st_model = model_futures(S_st, b_st, tau)
        if f_st_model <= 0:
            raise PricingError("Scenario %s gives non-positive futures for %s-%s."
                               % (sc["id"], leg["index"], leg["tenor"]))
        f_stress = bridge_futures(anchor, base_model, f_st_model)
        # Spot is shocked at base borrow; borrow is shocked at base spot.  The
        # difference between the two one-factor paths is the interaction.
        factors["spot"] += leg_pnl(bridge_futures(anchor, base_model,
                                                  model_futures(S_st, b, tau)))
        factors["borrow"] += leg_pnl(bridge_futures(anchor, base_model,
                                                    model_futures(S, b_st, tau)))
        total = leg_pnl(f_stress)
    elif channel == "basis_bp":
        bps = _get_vec(sc, "basis_bp")[idx]
        # Spot-relative bp: positive means futures strengthen by S * bp.
        f_stress = anchor + S_st * bps / 10000.0
        factors["basis_bp"] += leg_pnl(anchor + S * bps / 10000.0)
        total = leg_pnl(f_stress)
    elif channel == "direct":
        scale = 1.0
        if sc.get("scale_by_spot", True):
            scale = S / 4000.0
        leg_points = sc.get("leg_points") or {}
        leg_key = "%s-%s" % (leg["index"], leg["tenor"])
        if leg_key in leg_points:
            points = float(leg_points[leg_key])
        else:
            points = _get_vec(sc, "direct_tenor_points")[ti] * scale
        f_stress = anchor + points + (S_st - S)
        factors["direct"] += leg_pnl(anchor + points)
        total = leg_pnl(f_stress)
    elif channel == "convergence":
        fraction = float(sc.get("convergence_fraction", 1.0))
        selected = sc.get("converge_tenors", [])
        if leg["tenor"] in selected:
            target = S_st
        else:
            target = anchor + (S_st - S)
        f_stress = anchor + (target - anchor) * fraction
        factors["convergence"] += leg_pnl(f_stress)
        total = leg_pnl(f_stress)
    elif channel == "fundamental":
        r_base = _curve_value(leg["index"], "financing_curve", _leg_tau_days(leg), market)
        s_base = _curve_value(leg["index"], "short_adjust_curve", _leg_tau_days(leg), market)
        div_base = _cumulative_dividend(leg["index"], _leg_tau_days(leg), market)
        residual_base = _points_value(leg["index"], "residual_basis_points",
                                      _leg_tau_days(leg), market)
        r_st = r_base + _get_vec(sc, "financing_bp")[idx] / 10000.0
        s_st = s_base + _get_vec(sc, "short_adjust_bp")[idx] / 10000.0
        div_st = _cumulative_dividend_with_changes(leg["index"], ti, _leg_tau_days(leg),
                                                   market, sc)
        residual_st = residual_base + _get_vec(sc, "residual_points")[idx]

        def model(Sx, rx, sx, divx, resx):
            return Sx + Sx * tau * (rx - sx) - divx + resx

        base_model_f = model(S, r_base, s_base, div_base, residual_base)
        stress_model_f = model(S_st, r_st, s_st, div_st, residual_st)
        f_stress = bridge_futures(anchor, base_model_f, stress_model_f)
        factors["spot"] += leg_pnl(bridge_futures(
            anchor, base_model_f, model(S_st, r_base, s_base, div_base, residual_base)))
        factors["financing"] += leg_pnl(bridge_futures(
            anchor, base_model_f, model(S, r_st, s_base, div_base, residual_base)))
        factors["short_adjust"] += leg_pnl(bridge_futures(
            anchor, base_model_f, model(S, r_base, s_st, div_base, residual_base)))
        factors["dividend"] += leg_pnl(bridge_futures(
            anchor, base_model_f, model(S, r_base, s_base, div_st, residual_base)))
        factors["residual"] += leg_pnl(bridge_futures(
            anchor, base_model_f, model(S, r_base, s_base, div_base, residual_st)))
        total = leg_pnl(f_stress)
        # Use the stress model directly when it equals the anchored base;
        # otherwise the bridge difference is retained as an interaction.
        if abs(base_model_f - base_model) > 1e-9:
            factors["spot"] += 0.0
    else:
        raise UserError("Unsupported scenario channel: %r" % channel)
    return f_stress, total, factors


def evaluate_portfolio(portfolio, scenario, market, configs, fx=None):
    """Full revaluation of one portfolio under one scenario.

    Returns a result dict with leg-level P&L, aggregate P&L in CNY/USD, factor
    attribution, costs and margin metrics.
    """
    if fx is None:
        fx = float(configs["market"].get("fx_usdcny", 6.7))
    if fx <= 0:
        raise UserError("FX must be positive.")
    positions = portfolio.get("positions", [])
    if not positions:
        raise UserError("Portfolio %s has no positions." % portfolio.get("name", "?"))
    spot_pct = _get_vec(scenario, "spot_pct")
    leg_results = []
    total_gross = 0.0
    factor_total = _empty_factors()
    gross_futures_notional = 0.0
    borrow_bpv_cny = 0.0
    borrow_mv_cny = 0.0
    borrow_approx_pnl_cny = 0.0
    for pos in positions:
        leg = (market.get("legs_by_key") or {}).get(pos.get("leg_key"))
        if leg is None:
            leg = (market.get("legs") or {}).get(pos.get("index"), {}).get(pos.get("tenor"))
        if leg is None:
            raise UserError("Position references unknown leg %r." % pos.get("leg_key"))
        idx = _idx(leg["index"])
        S = float(leg["spot"])
        S_st = S * (1.0 + spot_pct[idx] / 100.0)
        if pos["kind"] == "future":
            stress_price, pnl, factors = _future_stress_and_factors(leg, pos, scenario, market)
            mult = float(leg["multiplier"])
            qty = float(pos["quantity"])
            base_notional = abs(qty) * mult * float(leg["base_price"])
            gross_futures_notional += base_notional
            dte_days = float(leg.get("dte_days", 0.0))
            signed_mv = qty * mult * float(leg["base_price"])
            # IR-BPV proxy: for 1 bp of annualised borrow, value change is
            # -signed_MV/10000 * DTE/365.  It is signed, so a short futures
            # position has positive BPV and gains when borrow rises.
            borrow_bpv = -signed_mv / 10000.0 * dte_days / 365.0
            borrow_delta_bp = _borrow_delta_bp(leg, scenario)
            borrow_approx_pnl = borrow_bpv * borrow_delta_bp
            borrow_bpv_cny += borrow_bpv
            borrow_mv_cny += signed_mv
            borrow_approx_pnl_cny += borrow_approx_pnl
            leg_results.append({
                "leg_key": leg["leg_key"],
                "kind": "future",
                "index": leg["index"],
                "tenor": leg["tenor"],
                "quantity": qty,
                "multiplier": mult,
                "base_price": float(leg["base_price"]),
                "stress_price": stress_price,
                "price_change": stress_price - float(leg["base_price"]),
                "base_notional_cny": base_notional,
                "borrow_mv_cny": signed_mv,
                "borrow_bpv_cny": borrow_bpv,
                "borrow_bpv_usd": borrow_bpv / fx,
                "borrow_delta_bp": borrow_delta_bp,
                "borrow_approx_pnl_cny": borrow_approx_pnl,
                "pnl_cny": pnl,
                "pnl_usd": pnl / fx,
                "factor_pnl_cny": factors,
                "strategy": pos.get("strategy", portfolio.get("template_id", "")),
                "role": pos.get("role", ""),
            })
            for key, value in factors.items():
                _add_factor(factor_total, key, value)
        elif pos["kind"] == "spot":
            notional = float(pos["notional_cny"])
            beta = float(pos.get("beta", 1.0))
            pnl = notional * beta * (S_st / S - 1.0)
            base_notional = abs(notional)
            leg_results.append({
                "leg_key": leg["leg_key"],
                "kind": "spot",
                "index": leg["index"],
                "tenor": "",
                "quantity": notional / (S * float(leg["multiplier"])),
                "multiplier": float(leg["multiplier"]),
                "base_price": S,
                "stress_price": S_st,
                "price_change": S_st - S,
                "base_notional_cny": base_notional,
                "pnl_cny": pnl,
                "pnl_usd": pnl / fx,
                "factor_pnl_cny": {"spot": pnl},
                "strategy": pos.get("strategy", portfolio.get("template_id", "")),
                "role": pos.get("role", ""),
            })
            _add_factor(factor_total, "spot", pnl)
        else:
            raise UserError("Position kind must be future or spot, got %r." % pos.get("kind"))
        total_gross += base_notional
    gross_pnl = sum(x["pnl_cny"] for x in leg_results)
    futures_pnl = sum(x["pnl_cny"] for x in leg_results if x["kind"] == "future")
    spot_pnl = sum(x["pnl_cny"] for x in leg_results if x["kind"] == "spot")
    factor_sum = sum(factor_total.values())
    interaction = gross_pnl - factor_sum
    costs_cfg = configs["market"].get("costs", {})
    fee_bp = float(costs_cfg.get("fee_bp_gross", costs_cfg.get("fee_bps_gross", 0.0)))
    fees = total_gross * fee_bp / 10000.0
    holding_days = float(portfolio.get("holding_days", 0.0) or 0.0)
    carry_bp = float(costs_cfg.get("holding_cost_bp_per_day", 0.0))
    carry = total_gross * carry_bp / 10000.0 * holding_days
    apply_costs = bool(costs_cfg.get("apply_in_stress", False))
    net_pnl = gross_pnl - fees - carry if apply_costs else gross_pnl
    stress_loss_cny = max(0.0, -net_pnl)
    margin_cfg = configs["market"].get("margin", {})
    margin_rate = float(margin_cfg.get("initial_margin_rate",
                                       margin_cfg.get("initial_rate", 0.12)))
    margin_multiplier = float(scenario.get("margin_rate_multiplier", 1.0))
    available_margin = float(margin_cfg.get("available_margin_cny", 0.0))
    required_margin = gross_futures_notional * margin_rate * margin_multiplier
    # Spot unrealized P&L is not cash in the futures account.  The margin gap
    # therefore uses futures P&L only; spot P&L is reported separately.
    margin_gap = max(0.0, required_margin + max(0.0, -futures_pnl) - available_margin)
    execution_cfg = configs["market"].get("execution_stress", {})
    liquidation_days = scenario.get(
        "liquidation_days",
        execution_cfg.get("liquidation_days",
                          margin_cfg.get("liquidation_days_if_data_missing", None)))
    futures_notional = 0.0
    futures_lots = 0.0
    for leg in leg_results:
        if leg["kind"] == "future":
            futures_notional += abs(leg["quantity"]) * leg["multiplier"] * leg["base_price"]
            futures_lots += abs(leg["quantity"])
    exec_bp = float(scenario.get("execution_cost_bp",
                                 execution_cfg.get("extra_slippage_bp", 0.0)))
    roll_points = float(scenario.get("roll_cost_points",
                                     execution_cfg.get("roll_cost_points_per_leg", 0.0)))
    execution_cost = futures_notional * exec_bp / 10000.0
    for leg in leg_results:
        if leg["kind"] == "future":
            execution_cost += abs(leg["quantity"]) * leg["multiplier"] * roll_points
    delta_by_index = {}
    for leg in leg_results:
        idx = leg["index"]
        if leg["kind"] == "future":
            delta = leg["quantity"] * leg["multiplier"]
        else:
            delta = leg["quantity"] * leg["multiplier"]
        delta_by_index[idx] = delta_by_index.get(idx, 0.0) + delta
    for idx in INDEX_ORDER:
        delta_by_index.setdefault(idx, 0.0)
    borrow_reval_pnl = factor_total.get("borrow", 0.0)
    result = {
        "scenario_id": scenario["id"],
        "scenario_name": scenario.get("name", scenario["id"]),
        "scenario_group": scenario.get("group", ""),
        "subgroup": scenario.get("subgroup", ""),
        "channel": scenario.get("channel", ""),
        "shape": scenario_shape_text(scenario),
        "severity": float(scenario.get("severity", 1.0)),
        "portfolio": portfolio.get("name", ""),
        "template_id": portfolio.get("template_id", ""),
        "fx_usdcny": fx,
        "legs": leg_results,
        "gross_pnl_cny": gross_pnl,
        "gross_pnl_usd": gross_pnl / fx,
        "futures_pnl_cny": futures_pnl,
        "futures_pnl_usd": futures_pnl / fx,
        "spot_pnl_cny": spot_pnl,
        "spot_pnl_usd": spot_pnl / fx,
        "fees_cny": fees,
        "carry_cny": carry,
        "net_pnl_cny": net_pnl,
        "net_pnl_usd": net_pnl / fx,
        "stress_loss_cny": stress_loss_cny,
        "stress_loss_usd": stress_loss_cny / fx,
        "gross_notional_cny": total_gross,
        "gross_notional_usd": total_gross / fx,
        "borrow_mv_cny": borrow_mv_cny,
        "borrow_mv_usd": borrow_mv_cny / fx,
        "borrow_bpv_cny": borrow_bpv_cny,
        "borrow_bpv_usd": borrow_bpv_cny / fx,
        "borrow_reval_pnl_cny": borrow_reval_pnl,
        "borrow_reval_pnl_usd": borrow_reval_pnl / fx,
        "borrow_approx_pnl_cny": borrow_approx_pnl_cny,
        "borrow_approx_pnl_usd": borrow_approx_pnl_cny / fx,
        "borrow_reval_residual_cny": borrow_reval_pnl - borrow_approx_pnl_cny,
        "borrow_reval_residual_usd": (borrow_reval_pnl - borrow_approx_pnl_cny) / fx,
        "factor_pnl_cny": factor_total,
        "factor_pnl_usd": dict((k, v / fx) for k, v in factor_total.items()),
        "interaction_cny": interaction,
        "interaction_usd": interaction / fx,
        "margin_required_cny": required_margin,
        "margin_gap_cny": margin_gap,
        "available_margin_cny": available_margin,
        "liquidation_days": liquidation_days,
        "execution_cost_cny": execution_cost,
        "execution_cost_usd": execution_cost / fx,
        "delta_by_index_cny_per_point": delta_by_index,
        "costs_applied": apply_costs,
        "warnings": [],
    }
    return result


def top_worst(results, n=10):
    """Return the n worst results by Stress Loss (descending), stable by id."""
    heap = []
    for result in results:
        item = (result["stress_loss_cny"], result["scenario_id"], result)
        if len(heap) < n:
            heapq.heappush(heap, item)
        else:
            if item[:2] > heap[0][:2]:
                heapq.heapreplace(heap, item)
    return [x[2] for x in sorted(heap, key=lambda z: (-z[0], z[1]))]


def evaluate_scenarios(portfolio, scenarios, market, configs, top_n=10):
    results = [evaluate_portfolio(portfolio, sc, market, configs)
               for sc in scenarios]
    return results, top_worst(results, top_n)


def aggregate_attribution(results):
    total = _empty_factors()
    interaction = 0.0
    loss = 0.0
    for r in results:
        for key, value in r["factor_pnl_cny"].items():
            _add_factor(total, key, value)
        interaction += r["interaction_cny"]
        loss += r["stress_loss_cny"]
    return {"factor_pnl_cny": total, "interaction_cny": interaction,
            "sum_stress_loss_cny": loss, "scenario_count": len(results)}


def independent_box_worst(portfolio, market, configs, point_box=40.0):
    """Analytic independent leg box worst loss for a linear futures book.

    Each leg's worst direct-point shock in [-box, +box] is chosen by the sign
    of its position.  This is exact for a pure linear futures portfolio with no
    cross-leg constraints.  Spot legs are not part of the futures point box and
    are excluded, with a warning in the returned dict.
    """
    total = 0.0
    legs = []
    for pos in portfolio.get("positions", []):
        if pos["kind"] != "future":
            continue
        leg = (market.get("legs_by_key") or {}).get(pos["leg_key"])
        if leg is None:
            raise UserError("Unknown leg %s." % pos["leg_key"])
        qty = float(pos["quantity"])
        pnl = -abs(qty) * float(leg["multiplier"]) * float(point_box)
        total += pnl
        legs.append({"leg_key": leg["leg_key"], "quantity": qty,
                     "worst_points": -point_box if qty > 0 else point_box,
                     "pnl_cny": pnl})
    return {
        "method": "analytic independent-leg box",
        "point_box": float(point_box),
        "is_global_optimum": True,
        "conditions": "Linear pure-futures P&L, independent per-leg box [-box,+box], no constraints.",
        "worst_pnl_cny": total,
        "worst_loss_cny": max(0.0, -total),
        "worst_loss_usd": max(0.0, -total) / float(configs["market"].get("fx_usdcny", 6.7)),
        "legs": legs,
        "excluded_spot_legs": sum(1 for p in portfolio.get("positions", []) if p["kind"] == "spot"),
    }


def scenario_shape_text(sc):
    channel = sc.get("channel")
    if channel == "historical_curve":
        w = sc.get("window", {})
        spot = ", ".join("%s %+.2f%%" % (k, 100.0 * v)
                         for k, v in sorted(sc.get("spot_returns", {}).items()))
        db = []
        for k, v in sorted(sc.get("borrow_changes", {}).items()):
            db.append("%s %s" % (k, "/".join("%+.2fpp" % v.get(t, 0.0)
                                            for t in TENOR_ORDER)))
        return "window %s..%s (%s days); spot %s; delta b %s" % (
            w.get("start", ""), w.get("end", ""), w.get("days", ""), spot, "; ".join(db))
    if channel in ("curve",):
        return "spot %s; basis pp %s; term pp %s; cross %s" % (
            sc.get("spot_pct"), sc.get("basis_level_pct"),
            sc.get("term_curve_pct"), sc.get("cross_index"))
    if channel == "direct":
        return "direct points %s; scale_by_spot=%s" % (
            sc.get("direct_tenor_points") or sc.get("leg_points"),
            sc.get("scale_by_spot", True))
    if channel == "fundamental":
        return "spot %s; financing bp %s; short bp %s; residual %s" % (
            sc.get("spot_pct"), sc.get("financing_bp"),
            sc.get("short_adjust_bp"), sc.get("residual_points"))
    if channel == "borrow":
        if "basis_spot_bp" in sc:
            driver = "basis spot bp %s -> delta_b=-q/tau" % sc.get("basis_spot_bp")
        elif "borrow_rel_pct" in sc:
            driver = "borrow relative %% %s" % sc.get("borrow_rel_pct")
        else:
            driver = "borrow absolute bp %s" % sc.get("borrow_bp")
        return "spot relative %s; %s; term bp %s" % (
            sc.get("spot_pct"), driver, sc.get("term_bp", [0, 0, 0, 0]))
    if channel == "convergence":
        return "converge %s to spot" % sc.get("converge_tenors")
    return str(sc.get("channel"))
