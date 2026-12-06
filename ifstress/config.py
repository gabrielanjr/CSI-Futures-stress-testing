"""Configuration loading, snapshot validation and market-leg construction."""
import copy
import os

from .pricing import (
    DEFAULT_MULTIPLIERS,
    INDEX_NAMES,
    INDEX_ORDER,
    TENOR_ORDER,
    PricingError,
    dte_days,
    implied_borrow,
    interpolate_curve,
    model_futures,
    tau_years,
)
from .utils import (
    UserError,
    deep_merge,
    parse_date,
    parse_datetime,
    project_root,
    read_json,
    safe_div,
)

DEFAULT_PATHS = {
    "market": os.path.join("config", "market.json"),
    "strategies": os.path.join("config", "strategies.json"),
    "scenarios": os.path.join("config", "scenarios.json"),
}


def default_path(kind):
    return os.path.join(project_root(), DEFAULT_PATHS[kind])


def load_json_config(path):
    if not os.path.isfile(path):
        raise UserError("Configuration file not found: %s" % path)
    data = read_json(path)
    if not isinstance(data, dict):
        raise UserError("Top-level JSON must be an object: %s" % path)
    return data


def load_configs(market_path=None, strategies_path=None, scenarios_path=None,
                 market_overrides=None):
    market_path = market_path or default_path("market")
    strategies_path = strategies_path or default_path("strategies")
    scenarios_path = scenarios_path or default_path("scenarios")
    market = load_json_config(market_path)
    strategies = load_json_config(strategies_path)
    scenarios = load_json_config(scenarios_path)
    if market_overrides:
        market = deep_merge(market, market_overrides)
    return {
        "market": market,
        "strategies": strategies,
        "scenarios": scenarios,
        "paths": {
            "market": os.path.abspath(market_path),
            "strategies": os.path.abspath(strategies_path),
            "scenarios": os.path.abspath(scenarios_path),
        },
    }


def apply_run_overrides(market, valuation_date=None, fx=None, common_expiries=None,
                        expiry_overrides=None, spot_overrides=None,
                        borrow_overrides=None):
    """Return a deep copy with explicit per-run inputs applied.

    Expiries may be shared by all products (common) or overridden per product
    and tenor.  The code never guesses an exchange expiry from a contract month.
    """
    result = copy.deepcopy(market)
    snapshot = result.setdefault("snapshot", {})
    if valuation_date:
        snapshot["valuation_date"] = parse_date(valuation_date).isoformat()
    if fx is not None:
        if float(fx) <= 0:
            raise UserError("FX USDCNY must be positive.")
        snapshot["fx_usdcny"] = float(fx)
    expiries = result.setdefault("expiries", {})
    common = expiries.setdefault("common", {})
    if common_expiries:
        for tenor, value in common_expiries.items():
            if value:
                common[tenor] = parse_date(value, "expiry %s" % tenor).isoformat()
    by_index = expiries.setdefault("by_index", {})
    if expiry_overrides:
        for index, tenor_map in expiry_overrides.items():
            index = index.upper()
            if index not in INDEX_ORDER:
                raise UserError("Unknown index in expiry override: %s" % index)
            target = by_index.setdefault(index, {})
            for tenor, value in tenor_map.items():
                tenor = tenor.upper()
                if tenor not in TENOR_ORDER:
                    raise UserError("Unknown tenor in expiry override: %s" % tenor)
                if value:
                    target[tenor] = parse_date(value, "expiry %s %s" % (index, tenor)).isoformat()
    if spot_overrides:
        indices = result.setdefault("indices", {})
        for index, value in spot_overrides.items():
            index = index.upper()
            if index not in INDEX_ORDER:
                raise UserError("Unknown index in spot override: %s" % index)
            target = indices.setdefault(index, {})
            target["spot"] = float(value)
    if borrow_overrides:
        curves = result.setdefault("borrow_curve", {})
        for index, curve in borrow_overrides.items():
            index = index.upper()
            if index not in INDEX_ORDER:
                raise UserError("Unknown index in Borrow override: %s" % index)
            if isinstance(curve, dict):
                curves[index] = deep_merge(curves.get(index, {}), curve)
            else:
                # A five-value list is shorthand for the standard nodes.
                curves[index] = {
                    "nodes_days": [30, 60, 90, 180, 270],
                    "annual_pct": [float(x) for x in curve],
                    "source": "CLI override",
                    "as_of": snapshot.get("valuation_date"),
                }
    return result


def _get_expiry(market, index, tenor, common):
    by_index = market.get("expiries", {}).get("by_index", {}) or {}
    value = (by_index.get(index, {}) or {}).get(tenor)
    if value is None:
        value = common.get(tenor)
    if value is None:
        raise UserError(
            "Missing actual expiry for %s %s. Supply expiries.common or "
            "expiries.by_index; the tool does not infer contract dates." % (index, tenor)
        )
    return parse_date(value, "expiry %s %s" % (index, tenor))


def _quote_for(market, index, tenor):
    quotes = market.get("quotes", {}) or {}
    return (quotes.get(index, {}) or {}).get(tenor)


def _quote_age_days(quote, valuation_date):
    if not quote:
        return None
    as_of = quote.get("as_of") or quote.get("date")
    if not as_of:
        return None
    try:
        qdate = parse_datetime(as_of).date()
    except UserError:
        return None
    return abs((valuation_date - qdate).days)


def build_market_state(market, strict=False):
    """Validate market inputs and build the 16 contract legs.

    The state keeps both user-curve Borrow and quote-implied Borrow, applies an
    explicit Borrow/snapshot policy, and records every warning for reporting.
    """
    snapshot = market.get("snapshot", {}) or {}
    valuation_date = parse_date(snapshot.get("valuation_date"), "snapshot.valuation_date")
    fx = float(snapshot.get("fx_usdcny", 6.7))
    if fx <= 0:
        raise UserError("snapshot.fx_usdcny must be positive.")
    model_cfg = market.get("model", {}) or {}
    borrow_policy = model_cfg.get("borrow_policy", "quote_implied")
    snapshot_policy = model_cfg.get("snapshot_policy",
                                    snapshot.get("snapshot_policy", "warn_and_use_config"))
    max_age = int(model_cfg.get("max_quote_age_days", 5))
    max_mismatch_bp = float(model_cfg.get("max_borrow_mismatch_bp", 50.0))
    common = market.get("expiries", {}).get("common", {}) or {}
    multipliers = market.get("multipliers", {}) or {}
    indices_cfg = market.get("indices", {}) or {}
    curve_cfg = market.get("borrow_curve", {}) or {}
    snapshot_id = snapshot.get("id")
    warnings = []
    legs = {}
    indices = {}

    expected_multipliers = DEFAULT_MULTIPLIERS
    for index in INDEX_ORDER:
        mult = float(multipliers.get(index, expected_multipliers[index]))
        if abs(mult - expected_multipliers[index]) > 1e-9:
            warnings.append(
                "Multiplier for %s is %.6g, not the default %.6g. Verify contract "
                "specifications before live use." % (index, mult, expected_multipliers[index])
            )
        spot_info = indices_cfg.get(index, {}) or {}
        if "spot" not in spot_info:
            raise UserError("Missing current spot for %s in market.indices." % index)
        spot = float(spot_info["spot"])
        if spot <= 0:
            raise UserError("Spot for %s must be positive." % index)
        if str(spot_info.get("data_status", market.get("data_status", ""))).upper() not in (
                "SYNTHETIC", "MODEL", "USER"):
            warnings.append(
                "%s spot has data_status=%r; confirm it is a real observed snapshot."
                % (index, spot_info.get("data_status"))
            )
        indices[index] = {
            "index": index,
            "name": spot_info.get("name", INDEX_NAMES[index]),
            "spot": spot,
            "data_status": spot_info.get("data_status", market.get("data_status", "USER")),
            "source": spot_info.get("source", snapshot.get("source", "")),
            "as_of": spot_info.get("as_of", snapshot.get("as_of", "")),
            "multiplier": mult,
        }
        curve = curve_cfg.get(index, {}) or {}
        xs = curve.get("nodes_days")
        ys = curve.get("annual_pct")
        curve_ok = bool(xs) and bool(ys) and len(xs) == len(ys)
        if bool(xs) != bool(ys):
            raise UserError("Borrow curve for %s must have nodes_days and annual_pct." % index)
        legs[index] = {}
        for tenor in TENOR_ORDER:
            expiry = _get_expiry(market, index, tenor, common)
            tau = tau_years(valuation_date, expiry)
            days = dte_days(valuation_date, expiry)
            quote = _quote_for(market, index, tenor)
            quote_price = None
            quote_meta = None
            quote_b = None
            quote_age = None
            quote_snapshot_match = None
            if quote is not None:
                if quote.get("price") in (None, ""):
                    quote = None
                else:
                    quote_price = float(quote["price"])
                    quote_meta = dict(quote)
                    quote_age = _quote_age_days(quote, valuation_date)
                    quote_snapshot_match = (
                        (quote.get("snapshot_id") == snapshot_id)
                        if quote.get("snapshot_id") and snapshot_id else None
                    )
                    if quote_price <= 0:
                        raise UserError("Quote for %s %s must be positive." % (index, tenor))
                    if quote_age is not None and quote_age > max_age:
                        warnings.append(
                            "Quote %s %s is %d calendar day(s) from the valuation date "
                            "(max %d); policy=%s."
                            % (index, tenor, quote_age, max_age, snapshot_policy)
                        )
                    if quote_snapshot_match is False:
                        warnings.append(
                            "Quote %s %s carries snapshot_id=%r but market snapshot is %r; "
                            "policy=%s. No silent splice is performed."
                            % (index, tenor, quote.get("snapshot_id"), snapshot_id,
                               snapshot_policy)
                        )
                    if snapshot_policy == "reject" and (
                            (quote_age is not None and quote_age > max_age)
                            or quote_snapshot_match is False):
                        raise UserError(
                            "Rejecting stale or mismatched quote %s %s under snapshot_policy=reject."
                            % (index, tenor)
                        )
                    if snapshot_policy == "model_only":
                        quote_price = None
                        quote_meta = None
                        quote_age = None
            user_b = None
            user_b_meta = None
            if curve_ok:
                interp = interpolate_curve(days, xs, ys, "linear")
                if interp["value"] is not None:
                    user_b = float(interp["value"]) / 100.0
                    user_b_meta = {
                        "source": curve.get("source", "market.borrow_curve"),
                        "as_of": curve.get("as_of", snapshot.get("as_of")),
                        "extrapolated": interp["extrapolated"],
                    }
            if quote_price is not None:
                quote_b = implied_borrow(spot, quote_price, tau)
            quote_bp = quote_b * 10000.0 if quote_b is not None else None
            user_bp = user_b * 10000.0 if user_b is not None else None
            mismatch_bp = None
            if quote_bp is not None and user_bp is not None:
                mismatch_bp = quote_bp - user_bp
                if abs(mismatch_bp) > max_mismatch_bp:
                    warnings.append(
                        "Implied Borrow for %s %s differs from the input curve by "
                        "%.1f bp (quote %.1f bp, curve %.1f bp); policy=%s."
                        % (index, tenor, mismatch_bp, quote_bp, user_bp, borrow_policy)
                    )
                    if borrow_policy == "reject":
                        raise UserError(
                            "Borrow mismatch beyond %.1f bp for %s %s under policy=reject."
                            % (max_mismatch_bp, index, tenor)
                        )
            if borrow_policy == "user_curve" and user_b is not None:
                borrow_used = user_b
                borrow_source = "USER_CURVE"
            elif quote_b is not None:
                borrow_used = quote_b
                borrow_source = "QUOTE_IMPLIED"
            elif user_b is not None:
                borrow_used = user_b
                borrow_source = "USER_CURVE"
            else:
                raise UserError(
                    "No quote and no usable Borrow curve for %s %s; cannot value."
                    % (index, tenor)
                )
            base_model = model_futures(spot, borrow_used, tau)
            if quote_price is not None:
                base_price = quote_price
                price_source = quote_meta.get("price_type", "QUOTE")
            else:
                base_price = base_model
                price_source = "MODEL"
            leg = {
                "index": index,
                "tenor": tenor,
                "leg_key": "%s-%s" % (index, tenor),
                "contract": (quote_meta or {}).get("contract", "%s-%s" % (index, tenor)),
                "expiry": expiry.isoformat(),
                "dte_days": days,
                "tau": tau,
                "multiplier": mult,
                "spot": spot,
                "quote_price": quote_price,
                "quote_meta": quote_meta,
                "quote_age_days": quote_age,
                "quote_snapshot_match": quote_snapshot_match,
                "quote_borrow": quote_b,
                "user_borrow": user_b,
                "user_borrow_meta": user_b_meta,
                "borrow_used": borrow_used,
                "borrow_source": borrow_source,
                "borrow_mismatch_bp": mismatch_bp,
                "base_model_price": base_model,
                "base_price": base_price,
                "price_source": price_source,
                "model_only": quote_price is None,
                "quote": quote_meta,
            }
            if base_price <= 0:
                raise PricingError("Baseline price must be positive for %s %s." % (index, tenor))
            legs[index][tenor] = leg
    legs_by_key = {}
    for index in INDEX_ORDER:
        for tenor in TENOR_ORDER:
            legs_by_key["%s-%s" % (index, tenor)] = legs[index][tenor]
    state = {
        "market": market,
        "snapshot": copy.deepcopy(snapshot),
        "valuation_date": valuation_date,
        "valuation_time": snapshot.get("valuation_time", ""),
        "fx_usdcny": fx,
        "snapshot_id": snapshot_id,
        "data_status": market.get("data_status", "USER"),
        "indices": indices,
        "legs": legs,
        "legs_by_key": legs_by_key,
        "warnings": warnings,
        "model": model_cfg,
        "costs": market.get("costs", {}) or {},
        "fundamental": market.get("fundamental", {}) or {},
        "margin": market.get("margin", {}) or {},
        "execution": market.get("execution_stress", {}) or {},
        "strict": bool(strict),
    }
    state["snapshot"].setdefault("snapshot_id", snapshot_id)
    state["snapshot"].setdefault("status", state["data_status"])
    state["snapshot"].setdefault("data_label", state["data_status"])
    if strict and warnings:
        raise UserError("Strict validation failed:\n- " + "\n- ".join(warnings))
    return state


def market_state_from_files(market_path=None, overrides=None, strict=False,
                            valuation_date=None, fx=None, common_expiries=None,
                            expiry_overrides=None, spot_overrides=None,
                            borrow_overrides=None):
    market = load_json_config(market_path or default_path("market"))
    market = apply_run_overrides(
        market,
        valuation_date=valuation_date,
        fx=fx,
        common_expiries=common_expiries,
        expiry_overrides=expiry_overrides,
        spot_overrides=spot_overrides,
        borrow_overrides=borrow_overrides,
    )
    if overrides:
        market = deep_merge(market, overrides)
    return build_market_state(market, strict=strict)


def aggregate_borrow_curve(state, index):
    return [
        {
            "tenor": tenor,
            "dte_days": state["legs"][index][tenor]["dte_days"],
            "borrow_pct": 100.0 * state["legs"][index][tenor]["borrow_used"],
            "source": state["legs"][index][tenor]["borrow_source"],
        }
        for tenor in TENOR_ORDER
    ]


def config_digest_payload(configs):
    """A stable, compact payload for the effective configuration digest."""
    return {
        "market": configs.get("market"),
        "strategies": configs.get("strategies"),
        "scenarios": configs.get("scenarios"),
    }


def fee_bps(state):
    return float(state.get("costs", {}).get("fee_bps_gross", 0.0))


def holding_days(state):
    return float(state.get("costs", {}).get("holding_days", 0.0))


def build_leg_index_map():
    return [(index, tenor) for index in INDEX_ORDER for tenor in TENOR_ORDER]
