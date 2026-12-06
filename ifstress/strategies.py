"""Strategy templates, pack construction and Delta accounting."""
import copy
import itertools
import math

from .pricing import INDEX_ORDER, TENOR_ORDER, PricingError
from .utils import UserError, floor_int, round_half_up, safe_div

LEG_KEY_FMT = "%s-%s"


def leg_key(index, tenor):
    return LEG_KEY_FMT % (index, tenor)


def _mleg(market, index, tenor):
    leg = (market.get("legs_by_key") or {}).get(leg_key(index, tenor))
    if leg is None:
        leg = (market.get("legs") or {}).get(index, {}).get(tenor)
    if leg is None:
        raise UserError("Unknown market leg %s %s." % (index, tenor))
    return leg


def _template_legs(template):
    return template.get("legs", []) or []


def _side_sign(side):
    side = str(side).lower()
    if side in ("long", "buy", "l"):
        return 1.0
    if side in ("short", "sell", "s"):
        return -1.0
    raise UserError("Leg side must be long or short, got %r." % side)


def _direction_pair(direction):
    if direction in (("long", "short"), ["long", "short"]):
        return 1.0, -1.0
    if direction in (("short", "long"), ["short", "long"]):
        return -1.0, 1.0
    if direction == "long_butterfly":
        return 1.0
    if direction == "short_butterfly":
        return -1.0
    raise UserError("Unknown direction %r." % (direction,))


def _add_generated(templates, generated):
    out = list(templates)
    if generated.get("singles", {}).get("enabled", True):
        for index in INDEX_ORDER:
            for tenor in TENOR_ORDER:
                for side in ("long", "short"):
                    out.append({
                        "id": "single_%s_%s_%s" % (index, tenor, side),
                        "name": "%s %s single %s" % (index, tenor, side),
                        "family": "single",
                        "description": "One %s %s futures contract, %s." % (index, tenor, side),
                        "legs": [{"kind": "futures", "index": index, "tenor": tenor,
                                  "side": side, "ratio": 1, "role": "outright"}],
                        "sizing_basis": "gross",
                        "requires_history": False,
                        "generated": True,
                    })
    cfg = generated.get("calendars", {})
    if cfg.get("enabled", False):
        for index in INDEX_ORDER:
            for t1, t2 in cfg.get("pairs", []):
                for direction in cfg.get("directions", []):
                    s1, s2 = _direction_pair(direction)
                    out.append({
                        "id": "calendar_%s_%s_%s_%s" % (index, t1, t2, direction[0]),
                        "name": "%s %s/%s calendar, %s %s" % (
                            index, t1, t2, "long" if s1 > 0 else "short",
                            "front" if s1 > 0 else "back"),
                        "family": "calendar",
                        "description": "Fixed 1:1 calendar spread; not a dollar-neutral pair.",
                        "legs": [
                            {"kind": "futures", "index": index, "tenor": t1,
                             "side": "long" if s1 > 0 else "short", "ratio": 1, "role": "front"},
                            {"kind": "futures", "index": index, "tenor": t2,
                             "side": "long" if s2 > 0 else "short", "ratio": 1, "role": "back"},
                        ],
                        "sizing_basis": "gross",
                        "requires_history": False,
                        "generated": True,
                    })
    cfg = generated.get("cross_index_same_tenor", {})
    if cfg.get("enabled", False):
        for i1, i2 in cfg.get("index_pairs", []):
            for tenor in TENOR_ORDER:
                for direction in cfg.get("directions", []):
                    s1, s2 = _direction_pair(direction)
                    out.append({
                        "id": "cross_%s_%s_%s_%s" % (i1, i2, tenor, direction[0]),
                        "name": "%s/%s %s cross-index, long %s" % (
                            i1, i2, tenor, i1 if s1 > 0 else i2),
                        "family": "cross_index",
                        "description": "Fixed one-contract ratio, not dollar or Delta neutral.",
                        "legs": [
                            {"kind": "futures", "index": i1, "tenor": tenor,
                             "side": "long" if s1 > 0 else "short", "ratio": 1, "role": "leg_a"},
                            {"kind": "futures", "index": i2, "tenor": tenor,
                             "side": "long" if s2 > 0 else "short", "ratio": 1, "role": "leg_b"},
                        ],
                        "sizing_basis": "gross",
                        "requires_history": False,
                        "generated": True,
                    })
    cfg = generated.get("cross_index_cross_tenor", {})
    if cfg.get("enabled", False):
        for i1, i2 in cfg.get("index_pairs", []):
            for t1, t2 in cfg.get("tenor_pairs", []):
                for direction in cfg.get("directions", []):
                    s1, s2 = _direction_pair(direction)
                    out.append({
                        "id": "cross_%s%s_%s%s_%s" % (i1, t1, i2, t2, direction[0]),
                        "name": "%s %s / %s %s cross-index cross-tenor" % (i1, t1, i2, t2),
                        "family": "cross_index_cross_tenor",
                        "description": "Fixed one-contract ratio across index and tenor.",
                        "legs": [
                            {"kind": "futures", "index": i1, "tenor": t1,
                             "side": "long" if s1 > 0 else "short", "ratio": 1, "role": "leg_a"},
                            {"kind": "futures", "index": i2, "tenor": t2,
                             "side": "long" if s2 > 0 else "short", "ratio": 1, "role": "leg_b"},
                        ],
                        "sizing_basis": "gross",
                        "requires_history": False,
                        "generated": True,
                    })
    cfg = generated.get("butterflies", {})
    if cfg.get("enabled", False):
        for index in INDEX_ORDER:
            for t1, t2, t3 in cfg.get("triples", []):
                for direction in cfg.get("directions", []):
                    sign = 1.0 if direction == "long_butterfly" else -1.0
                    out.append({
                        "id": "butterfly_%s_%s_%s_%s_%s" % (index, t1, t2, t3,
                                                             "long" if sign > 0 else "short"),
                        "name": "%s %s/%s/%s %s butterfly" % (
                            index, t1, t2, t3, "long" if sign > 0 else "short"),
                        "family": "butterfly",
                        "description": "Wings +1, belly -2 (long butterfly), or reverse.",
                        "legs": [
                            {"kind": "futures", "index": index, "tenor": t1,
                             "side": "long" if sign > 0 else "short", "ratio": 1, "role": "wing_front"},
                            {"kind": "futures", "index": index, "tenor": t2,
                             "side": "short" if sign > 0 else "long", "ratio": 2, "role": "belly"},
                            {"kind": "futures", "index": index, "tenor": t3,
                             "side": "long" if sign > 0 else "short", "ratio": 1, "role": "wing_back"},
                        ],
                        "sizing_basis": "gross",
                        "requires_history": False,
                        "generated": True,
                    })
    cfg = generated.get("rolls", {})
    if cfg.get("enabled", False):
        for index in INDEX_ORDER:
            for old, target in cfg.get("pairs", []):
                for direction in cfg.get("directions", []):
                    if direction == "roll_long":
                        old_side, target_side = "short", "long"
                    else:
                        old_side, target_side = "long", "short"
                    out.append({
                        "id": "roll_%s_%s_%s_%s" % (index, old, target,
                                                     "long" if direction == "roll_long" else "short"),
                        "name": "Roll %s %s to %s (%s)" % (index, old, target,
                                                           "long" if direction == "roll_long" else "short"),
                        "family": "roll",
                        "description": ("Execution roll: close old leg, open target leg. "
                                        "The quote difference is marked to market, not "
                                        "booked as realized P&L. Intermediate leg is explicit."),
                        "legs": [
                            {"kind": "futures", "index": index, "tenor": old,
                             "side": old_side, "ratio": 1, "role": "old_leg"},
                            {"kind": "futures", "index": index, "tenor": target,
                             "side": target_side, "ratio": 1, "role": "target_leg"},
                        ],
                        "sizing_basis": "gross",
                        "roll_meta": {"old_tenor": old, "target_tenor": target,
                                      "intermediate_tenor": target, "realized_pnl": False},
                        "requires_history": True,
                        "generated": True,
                    })
    cfg = generated.get("spot_hedges", {})
    if cfg.get("enabled", False):
        for spot_index in cfg.get("spot_indices", []):
            for fut_index in cfg.get("futures_indices", []):
                for tenor in cfg.get("tenors", []):
                    proxy = spot_index != fut_index
                    out.append({
                        "id": "spot_%s_fut_%s_%s" % (spot_index, fut_index, tenor),
                        "name": "Long %s spot / short %s %s hedge%s" % (
                            spot_index, fut_index, tenor, " (proxy)" if proxy else ""),
                        "family": "spot_hedge_cross" if proxy else "spot_hedge",
                        "description": ("Spot leg plus futures hedge, runtime Delta Bias. "
                                        + ("Cross-index requires user beta/exposure; this template "
                                           "is a one-Delta proxy." if proxy else
                                           "Same-index hedge.")),
                        "legs": [
                            {"kind": "spot", "index": spot_index, "side": "long",
                             "ratio": 1, "role": "spot"},
                            {"kind": "futures", "index": fut_index, "tenor": tenor,
                             "side": "short", "ratio": 1, "role": "hedge",
                             "delta_hedge": True},
                        ],
                        "weighting": "spot_delta_bias",
                        "sizing_basis": "spot",
                        "proxy": proxy,
                        "requires_history": False,
                        "generated": True,
                    })
    cfg = generated.get("dollar_neutral_pairs", {})
    if cfg.get("enabled", False):
        for i1, i2 in cfg.get("index_pairs", []):
            for tenor in cfg.get("tenors", []):
                out.append({
                    "id": "dollar_neutral_%s_%s_%s" % (i1, i2, tenor),
                    "name": "%s/%s %s equal-USD-notional" % (i1, i2, tenor),
                    "family": "dollar_neutral",
                    "description": ("Target equal USD notional per leg; integer lots are "
                                    "rounded and residual mismatch is reported."),
                    "legs": [
                        {"kind": "futures", "index": i1, "tenor": tenor,
                         "side": "long", "ratio": 1, "role": "leg_a"},
                        {"kind": "futures", "index": i2, "tenor": tenor,
                         "side": "short", "ratio": 1, "role": "leg_b"},
                    ],
                    "weighting": "equal_notional",
                    "sizing_basis": "gross",
                    "requires_history": False,
                    "generated": True,
                })
    return out


def load_strategy_templates(strategies_config):
    templates = copy.deepcopy(strategies_config.get("templates", []))
    generated = strategies_config.get("generated", {})
    templates = _add_generated(templates, generated)
    seen = set()
    out = []
    for t in templates:
        if not t.get("id"):
            raise UserError("Strategy template missing id.")
        if t["id"] in seen:
            if t.get("generated"):
                continue
            raise UserError("Duplicate strategy template id: %s" % t["id"])
        seen.add(t["id"])
        out.append(t)
    return out


def get_template(strategies_config, template_id):
    for t in load_strategy_templates(strategies_config):
        if t["id"] == template_id:
            return t
    raise UserError("Unknown strategy template %r. Use 'list-strategies'." % template_id)


def template_catalog_rows(strategies_config):
    rows = []
    for t in load_strategy_templates(strategies_config):
        rows.append({
            "id": t["id"],
            "name": t.get("name", ""),
            "family": t.get("family", ""),
            "sizing_basis": t.get("sizing_basis", "gross"),
            "legs": len(t.get("legs", [])),
            "requires_history": bool(t.get("requires_history", False)),
            "description": t.get("description", ""),
        })
    return rows


def _base_pack_notional(template, market):
    total = 0.0
    for leg in _template_legs(template):
        if leg["kind"] == "futures":
            m = _mleg(market, leg["index"], leg["tenor"])
            total += abs(float(leg.get("ratio", 1))) * float(m["multiplier"]) * float(m["base_price"])
        elif leg["kind"] == "spot":
            total += 1.0  # replaced by pack_notional_usd * fx below
    return total


def _spot_pack_notional(template, market, spot_pack_usd, fx):
    for leg in _template_legs(template):
        if leg["kind"] == "spot":
            return float(spot_pack_usd) * float(fx)
    return 0.0


def build_portfolio(template, market, configs, scale=1.0, integer_scale=False,
                    delta_bias_pct=None, delta_bias_usd=None,
                    spot_notional_usd=None, pack_notional_usd=None,
                    custom_legs=None):
    """Build a portfolio for ``scale`` packs of a template.

    ``scale`` is the number of packs.  For fixed-ratio templates the pack has
    integer coefficients; integer_scale rounds each leg and never exceeds the
    requested scale.  For spot templates one pack has ``pack_notional_usd`` of
    spot notional.  For dollar-neutral templates one pack targets that notional
    on each futures leg.
    """
    template = copy.deepcopy(template)
    if template.get("custom"):
        if not custom_legs:
            raise UserError("Template %s is a custom placeholder; supply a legs file."
                            % template["id"])
        return build_custom_portfolio(custom_legs, market, configs, scale=scale,
                                      name=template["id"], template_id=template["id"])
    legs = _template_legs(template)
    if not legs:
        raise UserError("Template %s has no legs." % template["id"])
    scale = float(scale)
    if scale < 0:
        raise UserError("Scale must be non-negative.")
    defaults = configs["strategies"].get("defaults", {})
    pack_usd = float(pack_notional_usd if pack_notional_usd is not None
                     else defaults.get("pack_notional_usd", 1000000.0))
    fx = float(market["fx_usdcny"])
    spot_pack_cny = _spot_pack_notional(template, market, pack_usd, fx)
    has_spot = any(l["kind"] == "spot" for l in legs)
    weighting = template.get("weighting", "")
    positions = []
    warnings = []
    if template.get("proxy"):
        warnings.append("Cross-index spot hedge is a proxy: user beta/index exposure is required "
                        "for a true Delta match.")
    if weighting == "equal_notional":
        target_cny = pack_usd * fx * scale
        for leg in legs:
            if leg["kind"] != "futures":
                raise UserError("equal_notional currently supports futures legs only.")
            m = _mleg(market, leg["index"], leg["tenor"])
            raw = target_cny / (float(m["multiplier"]) * float(m["base_price"]))
            sign = _side_sign(leg["side"])
            qty = floor_int(raw) if integer_scale else raw
            qty = max(0, qty)
            positions.append({"kind": "future", "leg_key": leg_key(leg["index"], leg["tenor"]),
                              "index": leg["index"], "tenor": leg["tenor"],
                              "quantity": sign * qty,
                              "strategy": template["id"], "role": leg.get("role", "")})
        target_net_cny = None
        target_net_delta = None
        target_net_delta_usd = None
    elif has_spot:
        spot_legs = [l for l in legs if l["kind"] == "spot"]
        fut_legs = [l for l in legs if l["kind"] == "futures"]
        if len(spot_legs) != 1:
            raise UserError("Spot templates currently require exactly one spot leg.")
        spot_leg = spot_legs[0]
        spot_index = spot_leg["index"]
        spot_mult = float(_mleg(market, spot_index, "M1")["multiplier"])
        spot_price = float(market["indices"][spot_index]["spot"])
        signed_spot_notional = _side_sign(spot_leg["side"]) * spot_pack_cny * scale
        positions.append({"kind": "spot", "leg_key": leg_key(spot_index, "M1"),
                          "index": spot_index, "tenor": "M1",
                          "notional_cny": signed_spot_notional,
                          "beta": float(spot_leg.get("beta", 1.0)),
                          "strategy": template["id"], "role": spot_leg.get("role", "spot")})
        runtime_bias = (template.get("delta_bias_source") == "runtime")
        if delta_bias_usd is not None and delta_bias_pct is not None:
            raise UserError("Use either a Delta Bias percentage or a fixed USD Delta, not both.")
        if delta_bias_usd is not None:
            if runtime_bias is False and template.get("delta_bias_source") == "fixed":
                warnings.append("Template fixes Delta Bias; the supplied fixed USD Delta was used.")
            target_net_cny = float(delta_bias_usd) * fx
        else:
            if delta_bias_pct is None:
                delta_bias_pct = (defaults.get("delta_bias_pct", 0.0)
                                  if runtime_bias else template.get("delta_bias_pct", 0.0))
            target_net_cny = abs(signed_spot_notional) * float(delta_bias_pct) / 100.0
        for leg in fut_legs:
            m = _mleg(market, leg["index"], leg["tenor"])
            hedge_price = float(m["base_price"])
            hedge_mult = float(m["multiplier"])
            # Futures notional that must be added to reach the target net
            # notional, expressed at the hedge contract price.
            target_fut_notional = (target_net_cny
                                   - signed_spot_notional * float(spot_leg.get("beta", 1.0)))
            raw_qty = target_fut_notional / (hedge_mult * hedge_price)
            sign = _side_sign(leg["side"])
            # The template side is a direction annotation; the hedge quantity
            # is solved.  If the template says short, a positive required
            # futures notional is still a long hedge only when the target
            # demands it; the side field is therefore checked and reported.
            qty = raw_qty
            if integer_scale:
                qty = float(round_half_up(qty))
            if sign < 0 and qty > 0:
                warnings.append("Hedge side annotation was short but the solved Delta hedge is long.")
            positions.append({"kind": "future", "leg_key": leg_key(leg["index"], leg["tenor"]),
                              "index": leg["index"], "tenor": leg["tenor"],
                              "quantity": qty, "strategy": template["id"],
                              "role": leg.get("role", "hedge")})
        target_net_delta = target_net_cny / spot_price
        target_net_delta_usd = target_net_cny / fx
    else:
        pack_gross = _base_pack_notional(template, market)
        del pack_gross
        for leg in legs:
            m = _mleg(market, leg["index"], leg["tenor"])
            ratio = abs(float(leg.get("ratio", 1)))
            sign = _side_sign(leg["side"])
            qty = ratio * scale
            if integer_scale:
                qty = float(round_half_up(qty))
            positions.append({"kind": "future", "leg_key": leg_key(leg["index"], leg["tenor"]),
                              "index": leg["index"], "tenor": leg["tenor"],
                              "quantity": sign * qty,
                              "strategy": template["id"], "role": leg.get("role", "")})
        target_net_cny = None
        target_net_delta = None
        target_net_delta_usd = None
    portfolio = {
        "name": template["id"],
        "template_id": template["id"],
        "template_name": template.get("name", template["id"]),
        "family": template.get("family", ""),
        "scale": scale,
        "integer_scale": bool(integer_scale),
        "pack_notional_usd": pack_usd,
        "fx_usdcny": fx,
        "positions": positions,
        "sizing_basis": template.get("sizing_basis", "gross"),
        "spot_pack_notional_cny": spot_pack_cny,
        "target_net_notional_cny": target_net_cny,
        "target_net_delta_cny_per_point": target_net_delta,
        "target_net_delta_usd": target_net_delta_usd,
        "warnings": warnings,
        "proxy": bool(template.get("proxy", False)),
    }
    summarize_portfolio(portfolio, market)
    return portfolio


def summarize_portfolio(portfolio, market):
    gross = 0.0
    net = 0.0
    spot_abs = 0.0
    delta = dict((k, 0.0) for k in INDEX_ORDER)
    legs_out = []
    for pos in portfolio["positions"]:
        if pos["kind"] == "spot":
            m = _mleg(market, pos["index"], "M1")
        else:
            m = _mleg(market, pos["index"], pos["tenor"])
        if pos["kind"] in ("future", "futures"):
            notional = float(pos["quantity"]) * float(m["multiplier"]) * float(m["base_price"])
            d = float(pos["quantity"]) * float(m["multiplier"])
        else:
            notional = float(pos["notional_cny"])
            beta = float(pos.get("beta", 1.0))
            d = notional * beta / float(m["spot"])
            spot_abs += abs(notional)
        gross += abs(notional)
        net += notional
        delta[pos["index"]] += d
        legs_out.append({
            "leg_key": pos["leg_key"], "kind": pos["kind"], "index": pos["index"],
            "tenor": pos.get("tenor", ""), "quantity": pos.get("quantity"),
            "notional_cny": notional, "delta_cny_per_point": d,
            "beta": pos.get("beta", 1.0),
            "role": pos.get("role", ""),
        })
    portfolio["gross_notional_cny"] = gross
    portfolio["net_notional_cny"] = net
    portfolio["gross_notional_usd"] = gross / float(market["fx_usdcny"])
    portfolio["net_notional_usd"] = net / float(market["fx_usdcny"])
    portfolio["spot_abs_notional_cny"] = spot_abs
    portfolio["future_lots"] = sum(abs(float(p.get("quantity", 0.0)))
                                   for p in portfolio["positions"] if p["kind"] == "future")
    portfolio["spot_lots"] = sum(1 for p in portfolio["positions"] if p["kind"] == "spot")
    portfolio["delta_by_index_cny_per_point"] = delta
    portfolio["net_delta_cny_per_point"] = sum(delta.values())
    portfolio["leg_summary"] = legs_out
    if portfolio.get("target_net_delta_cny_per_point") is not None:
        actual = portfolio["net_delta_cny_per_point"]
        target = portfolio["target_net_delta_cny_per_point"]
        portfolio["delta_deviation_cny_per_point"] = actual - target
        if spot_abs > 0:
            actual_bias = actual * float(market["indices"][
                portfolio["positions"][0]["index"]]["spot"]) / spot_abs * 100.0
            portfolio["actual_delta_bias_pct"] = actual_bias
    return portfolio


def build_custom_portfolio(spec, market, configs, scale=1.0, name=None,
                           template_id=None):
    """Build an exact signed-leg portfolio from a JSON spec.

    Spec form::

        {"name": "...", "legs": [
            {"kind": "future", "index": "IF", "tenor": "M1", "quantity": -100},
            {"kind": "spot", "index": "IF", "notional_cny": 1000000}
        ]}
    """
    if not isinstance(spec, dict):
        raise UserError("Custom portfolio file must contain a JSON object.")
    raw_legs = spec.get("legs", [])
    if not raw_legs:
        raise UserError("Custom portfolio needs a non-empty legs array.")
    scale = float(scale)
    positions = []
    for raw in raw_legs:
        kind = raw.get("kind")
        if kind in ("future", "futures"):
            index = raw.get("index")
            tenor = raw.get("tenor")
            m = (market.get("legs_by_key") or {}).get(leg_key(index, tenor))
            if m is None:
                raise UserError("Custom leg has unknown contract %s %s." % (index, tenor))
            qty = float(raw.get("quantity", 0)) * scale
            if "quantity" not in raw:
                raise UserError("Custom futures leg needs a signed quantity.")
            if abs(qty - round(qty)) > 1e-9:
                raise UserError("Custom futures quantity must be an integer number of lots.")
            positions.append({"kind": "future", "leg_key": m["leg_key"],
                              "index": index, "tenor": tenor, "quantity": int(round(qty)),
                              "strategy": template_id or spec.get("name", "custom"),
                              "role": raw.get("role", "custom")})
        elif kind == "spot":
            index = raw.get("index")
            if index not in INDEX_ORDER:
                raise UserError("Custom spot leg has unknown index %r." % index)
            if "notional_cny" in raw:
                notional = float(raw["notional_cny"]) * scale
            elif "notional_usd" in raw:
                notional = float(raw["notional_usd"]) * float(market["fx_usdcny"]) * scale
            else:
                raise UserError("Custom spot leg needs notional_cny or notional_usd.")
            positions.append({"kind": "spot", "leg_key": leg_key(index, "M1"),
                              "index": index, "tenor": "M1", "notional_cny": notional,
                              "beta": float(raw.get("beta", 1.0)),
                              "strategy": template_id or spec.get("name", "custom"),
                              "role": raw.get("role", "spot")})
        else:
            raise UserError("Custom leg kind must be future or spot, got %r." % kind)
    portfolio = {
        "name": name or spec.get("name", "custom"),
        "template_id": template_id or spec.get("template_id", "custom"),
        "template_name": spec.get("name", "custom"),
        "family": "custom",
        "scale": scale,
        "integer_scale": True,
        "pack_notional_usd": float(spec.get("pack_notional_usd", 1000000.0)),
        "fx_usdcny": float(market["fx_usdcny"]),
        "positions": positions,
        "sizing_basis": spec.get("sizing_basis", "gross"),
        "spot_pack_notional_cny": 0.0,
        "target_net_notional_cny": None,
        "target_net_delta_cny_per_point": None,
        "target_net_delta_usd": None,
        "warnings": list(spec.get("warnings", [])),
        "proxy": bool(spec.get("proxy", False)),
    }
    summarize_portfolio(portfolio, market)
    return portfolio


def scale_to_notional(template, market, configs, notional_usd, integer_scale=False):
    """Convert a target USD notional into packs for a template."""
    legs = _template_legs(template)
    fx = float(market["fx_usdcny"])
    if any(l["kind"] == "spot" for l in legs):
        pack_usd = float(configs["strategies"].get("defaults", {}).get(
            "pack_notional_usd", 1000000.0))
        scale = float(notional_usd) / pack_usd
    else:
        gross = 0.0
        for leg in legs:
            m = _mleg(market, leg["index"], leg["tenor"])
            gross += abs(float(leg.get("ratio", 1))) * float(m["multiplier"]) * float(m["base_price"])
        if gross <= 0:
            raise UserError("Template %s has zero pack notional." % template["id"])
        scale = float(notional_usd) * fx / gross
    if integer_scale:
        scale = float(int(math.floor(scale)))
    return scale


def portfolio_delta_report(portfolio):
    lines = []
    for idx in INDEX_ORDER:
        d = portfolio["delta_by_index_cny_per_point"].get(idx, 0.0)
        if abs(d) > 1e-9:
            lines.append("%s Delta: %.2f CNY per index point" % (idx, d))
    if portfolio.get("target_net_delta_cny_per_point") is not None:
        lines.append("Target net Delta: %.2f CNY per point; actual %.2f; deviation %.2f" % (
            portfolio["target_net_delta_cny_per_point"],
            portfolio["net_delta_cny_per_point"],
            portfolio.get("delta_deviation_cny_per_point", 0.0)))
        if "actual_delta_bias_pct" in portfolio:
            lines.append("Actual Delta Bias: %.4f%% of spot leg notional" %
                         portfolio["actual_delta_bias_pct"])
    return "\n".join(lines)
