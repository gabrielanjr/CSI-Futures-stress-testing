"""Scenario-library construction.

The scenario vectors live in ``config/scenarios.json``; this module only
combines them.  The default core grid is exactly 13,431 combinations:

    11 spot shapes * 11 basis-level shapes * (1 zero term curve
    + 22 non-zero term curves * 5 cross-index patterns)

The zero term curve has no cross-index variants, avoiding duplicate zero curves.
"""
import copy
import itertools
import math

from .pricing import INDEX_ORDER, TENOR_ORDER, PricingError
from .utils import UserError

VALID_CHANNELS = ("curve", "basis_bp", "direct", "fundamental",
                  "convergence", "historical_curve", "borrow")


def _vector(value, field, length=4):
    if value is None:
        raise UserError("Scenario field %s is required." % field)
    if isinstance(value, (int, float)):
        value = [value] * length
    if len(value) != length:
        raise UserError("Scenario field %s must have %d values, got %d."
                        % (field, length, len(value)))
    out = []
    for item in value:
        try:
            number = float(item)
        except (TypeError, ValueError):
            raise UserError("Scenario field %s contains a non-number: %r." % (field, item))
        if not math.isfinite(number):
            raise UserError("Scenario field %s contains a non-finite value." % field)
        out.append(number)
    return out


def _copy_vector(value):
    return [float(x) for x in value]


def _scale(value, severity):
    return [float(x) * float(severity) for x in value]


def _scenario_id(parts, severity):
    text = ":".join([str(p) for p in parts])
    if abs(float(severity) - 1.0) > 1e-12:
        text += "@%gx" % float(severity)
    return text


def _core_meta(core):
    spot_n = len(core.get("spot_shapes", []))
    basis_n = len(core.get("basis_shapes", []))
    term_n = len(core.get("term_shapes", []))
    cross_n = len(core.get("cross_patterns", []))
    expected = spot_n * basis_n * (1 + term_n * cross_n)
    return {
        "spot_shapes": spot_n,
        "basis_shapes": basis_n,
        "term_shapes": term_n,
        "cross_patterns": cross_n,
        "calculated_count": expected,
        "declared_expected_count": core.get("expected_count"),
        "matches_declared": (expected == core.get("expected_count")),
    }


def generate_core_scenarios(core, severity=1.0):
    """Generate the default core grid from config shapes.

    The function is a generator to keep memory bounded.  It yields exactly
    ``11*11*(1+22*5)`` scenarios for the shipped config.
    """
    spot_shapes = core.get("spot_shapes", [])
    basis_shapes = core.get("basis_shapes", [])
    term_shapes = core.get("term_shapes", [])
    cross_patterns = core.get("cross_patterns", [])
    if not (spot_shapes and basis_shapes and term_shapes and cross_patterns):
        raise UserError("Core scenario library needs non-empty spot, basis, term and cross shapes.")
    severity = float(severity)
    for spot in spot_shapes:
        spot_vec = _vector(spot.get("vector"), "spot.vector")
        for basis in basis_shapes:
            basis_vec = _vector(basis.get("vector"), "basis.vector")
            # One zero curve, no cross-index replication.
            sid = _scenario_id(("core", spot["key"], basis["key"], "zero"), severity)
            yield {
                "id": sid,
                "name": "%s | %s | Term neutral" % (spot.get("name", spot["key"]),
                                                    basis.get("name", basis["key"])),
                "group": "core",
                "subgroup": "core_grid",
                "channel": "curve",
                "spot_pct": _scale(spot_vec, severity),
                "basis_level_pct": _scale(basis_vec, severity),
                "term_curve_pct": [0.0, 0.0, 0.0, 0.0],
                "cross_index": [1.0, 1.0, 1.0, 1.0],
                "severity": severity,
                "units": "spot %, basis annual pp, term annual pp",
                "tags": ["core", "spot:" + spot["key"], "basis:" + basis["key"],
                         "term:zero", "cross:none"],
                "enabled": bool(spot.get("enabled", True) and basis.get("enabled", True)),
            }
            for term in term_shapes:
                term_vec = _vector(term.get("vector"), "term.vector")
                for cross in cross_patterns:
                    cross_vec = _vector(cross.get("vector"), "cross.vector")
                    sid = _scenario_id(
                        ("core", spot["key"], basis["key"], term["key"], cross["key"]),
                        severity)
                    yield {
                        "id": sid,
                        "name": "%s | %s | %s | %s" % (
                            spot.get("name", spot["key"]),
                            basis.get("name", basis["key"]),
                            term.get("name", term["key"]),
                            cross.get("name", cross["key"]),
                        ),
                        "group": "core",
                        "subgroup": "core_grid",
                        "channel": "curve",
                        "spot_pct": _scale(spot_vec, severity),
                        "basis_level_pct": _scale(basis_vec, severity),
                        "term_curve_pct": _scale(term_vec, severity),
                        "cross_index": _copy_vector(cross_vec),
                        "severity": severity,
                        "units": "spot %, basis annual pp, term annual pp",
                        "tags": ["core", "spot:" + spot["key"], "basis:" + basis["key"],
                                 "term:" + term["key"], "cross:" + cross["key"]],
                        "enabled": bool(spot.get("enabled", True) and basis.get("enabled", True)
                                        and term.get("enabled", True)
                                        and cross.get("enabled", True)),
                    }


def _absolute_scenario(family, item, spot, severity, subgroup, fields):
    """Build one absolute-borrow scenario.

    ``fields`` contains exactly one of ``borrow_bp``/``borrow_rel_pct``/
    ``basis_spot_bp`` plus an optional ``term_bp``.  ``spot_pct`` is always a
    relative percentage return, never index points.
    """
    key = item["key"]
    spot_key = spot["key"]
    sc = {
        "id": _scenario_id(("abs", family, key, spot_key), severity),
        "name": "%s | %s" % (item.get("name", key), spot.get("name", spot_key)),
        "group": "absolute",
        "subgroup": subgroup,
        "channel": "borrow",
        "spot_pct": _scale(_vector(spot.get("vector"), "absolute.spot.vector"), severity),
        "cross_index": [1.0, 1.0, 1.0, 1.0],
        "severity": float(severity),
        "units": ("spot relative %, borrow delta bp absolute, term delta bp absolute; "
                  "basis spot bp converted by -basis/(tau*10000)"),
        "tags": ["absolute", subgroup, "spot:" + spot_key],
        "enabled": bool(item.get("enabled", True) and spot.get("enabled", True)),
    }
    for field in ("borrow_bp", "borrow_rel_pct", "term_bp", "basis_spot_bp"):
        if field in fields:
            sc[field] = _scale(_vector(fields[field], field), severity)
    return sc


def generate_absolute_scenarios(absolute, severity=1.0):
    """Generate the opt-in absolute borrow/basis shock set.

    This group is deliberately separate from the 13,431 core grid.  It keeps
    spot shocks relative and expresses borrow shocks in absolute bp, with one
    family that converts a spot-relative basis move into a per-tenor borrow
    move using ``delta_b_bp = -basis_spot_bp / tau``.
    """
    if not absolute.get("enabled", True):
        return []
    severity = float(severity)
    spots = absolute.get("spot_shapes", [])
    if not spots:
        raise UserError("Absolute scenario group needs spot_shapes.")
    spot_map = dict((s["key"], s) for s in spots)
    focus_keys = absolute.get("focus_spot_keys", ["neutral", "down_10", "up_10"])
    focus = [spot_map[k] for k in focus_keys if k in spot_map]
    if not focus:
        focus = spots[:3]
    out = []

    for item in absolute.get("parallel_borrow_bp", []):
        if not item.get("enabled", True):
            continue
        for spot in spots:
            out.append(_absolute_scenario(
                "parallel", item, spot, severity, "absolute_parallel",
                {"borrow_bp": item.get("vector")}))

    for item in absolute.get("relative_borrow_pct", []):
        if not item.get("enabled", True):
            continue
        for spot in focus:
            out.append(_absolute_scenario(
                "relative", item, spot, severity, "absolute_relative",
                {"borrow_rel_pct": item.get("vector")}))

    for item in absolute.get("term_borrow_bp", []):
        if not item.get("enabled", True):
            continue
        for spot in focus:
            out.append(_absolute_scenario(
                "term", item, spot, severity, "absolute_term",
                {"borrow_bp": [0.0, 0.0, 0.0, 0.0],
                 "term_bp": item.get("vector")}))

    for item in absolute.get("index_borrow_bp", []):
        if not item.get("enabled", True):
            continue
        for spot in focus:
            out.append(_absolute_scenario(
                "index", item, spot, severity, "absolute_index",
                {"borrow_bp": item.get("vector")}))

    for item in absolute.get("basis_spot_bp", []):
        if not item.get("enabled", True):
            continue
        for spot in focus:
            out.append(_absolute_scenario(
                "basis", item, spot, severity, "absolute_basis_to_borrow",
                {"basis_spot_bp": item.get("vector")}))
    return out


def _base_extension(sid, name, key, subgroup, channel, severity, tags=None):
    return {
        "id": _scenario_id(("ext", subgroup, key), severity),
        "name": name,
        "group": "extensions",
        "subgroup": subgroup,
        "channel": channel,
        "spot_pct": [0.0, 0.0, 0.0, 0.0],
        "basis_level_pct": [0.0, 0.0, 0.0, 0.0],
        "term_curve_pct": [0.0, 0.0, 0.0, 0.0],
        "cross_index": [1.0, 1.0, 1.0, 1.0],
        "severity": float(severity),
        "tags": (tags or []) + ["extensions", subgroup],
        "enabled": True,
        "units": "explicit fields",
    }


def generate_extension_scenarios(ext, severity=1.0):
    """Generate separately-labelled extensions from config.

    Extensions cover isolated index shocks, spot-relative basis bp, direct
    futures points, financing, securities-lending adjustment, dividends,
    residual basis, convergence, and joint scenarios.
    """
    out = []
    severity = float(severity)

    for item in ext.get("index_shocks", []):
        if not item.get("enabled", True):
            continue
        index = item.get("index", "").upper()
        if index not in INDEX_ORDER:
            raise UserError("Unknown index in index_shocks: %s" % index)
        vector = [0.0, 0.0, 0.0, 0.0]
        vector[INDEX_ORDER.index(index)] = float(item.get("spot_pct", 0.0)) * severity
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "index_shock", "curve", severity)
        sc["spot_pct"] = vector
        sc["tags"].append("index:" + index)
        out.append(sc)

    for item in ext.get("basis_bp", []):
        if not item.get("enabled", True):
            continue
        vec = _vector(item.get("vector"), "basis_bp.vector")
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "basis_bp", "basis_bp", severity)
        sc["basis_bp"] = _scale(vec, severity)
        out.append(sc)

    for item in ext.get("direct_points", []):
        if not item.get("enabled", True):
            continue
        vec = _vector(item.get("tenor_points"), "direct.tenor_points")
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "direct_points", "direct", severity)
        sc["direct_tenor_points"] = _scale(vec, severity)
        sc["scale_by_spot"] = bool(item.get("scale_by_spot", True))
        out.append(sc)

    for item in ext.get("financing", []):
        if not item.get("enabled", True):
            continue
        vec = _vector(item.get("vector"), "financing.vector")
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "financing", "fundamental", severity)
        sc["financing_bp"] = _scale(vec, severity)
        out.append(sc)

    for item in ext.get("short_adjustment", []):
        if not item.get("enabled", True):
            continue
        vec = _vector(item.get("vector"), "short_adjustment.vector")
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "short_adjustment", "fundamental", severity)
        sc["short_adjust_bp"] = _scale(vec, severity)
        out.append(sc)

    for item in ext.get("dividends", []):
        if not item.get("enabled", True):
            continue
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "dividends", "fundamental", severity)
        if "change_pct_by_bucket" in item:
            sc["dividend_change_pct_by_bucket"] = _scale(
                _vector(item["change_pct_by_bucket"], "dividend.change_pct_by_bucket"),
                severity)
        if "bucket_changes" in item:
            sc["dividend_bucket_changes"] = _scale(
                _vector(item["bucket_changes"], "dividend.bucket_changes"), severity)
        out.append(sc)

    for item in ext.get("residual_basis", []):
        if not item.get("enabled", True):
            continue
        vec = _vector(item.get("vector"), "residual.vector")
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "residual_basis", "fundamental", severity)
        sc["residual_points"] = _scale(vec, severity)
        out.append(sc)

    for item in ext.get("convergence", []):
        if not item.get("enabled", True):
            continue
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "convergence", "convergence", severity)
        sc["converge_tenors"] = list(item.get("tenors", ["M1"]))
        sc["convergence_fraction"] = min(1.0, severity)
        out.append(sc)

    for item in ext.get("joint", []):
        if not item.get("enabled", True):
            continue
        channel = item.get("channel", "fundamental")
        sc = _base_extension(item["key"], item.get("name", item["key"]), item["key"],
                             "joint", channel, severity)
        sc["joint"] = True
        sc["spot_pct"] = _scale(_vector(item.get("spot_pct", [0, 0, 0, 0]),
                                        "joint.spot_pct"), severity)
        if "basis_level_pct" in item:
            sc["basis_level_pct"] = _scale(
                _vector(item["basis_level_pct"], "joint.basis_level_pct"), severity)
        if "term_curve_pct" in item:
            sc["term_curve_pct"] = _scale(
                _vector(item["term_curve_pct"], "joint.term_curve_pct"), severity)
        if "direct_tenor_points" in item:
            sc["direct_tenor_points"] = _scale(
                _vector(item["direct_tenor_points"], "joint.direct_tenor_points"), severity)
            sc["scale_by_spot"] = bool(item.get("scale_by_spot", True))
        if "financing_bp" in item:
            sc["financing_bp"] = _scale(
                _vector(item["financing_bp"], "joint.financing_bp"), severity)
        if "short_adjust_bp" in item:
            sc["short_adjust_bp"] = _scale(
                _vector(item["short_adjust_bp"], "joint.short_adjust_bp"), severity)
        if "dividend_change_pct" in item:
            sc["dividend_change_pct"] = float(item["dividend_change_pct"]) * severity
        if "dividend_change_pct_by_bucket" in item:
            sc["dividend_change_pct_by_bucket"] = _scale(
                _vector(item["dividend_change_pct_by_bucket"],
                        "joint.dividend_change_pct_by_bucket"), severity)
        if "dividend_bucket_changes" in item:
            sc["dividend_bucket_changes"] = _scale(
                _vector(item["dividend_bucket_changes"], "joint.dividend_bucket_changes"),
                severity)
        if "residual_points" in item:
            sc["residual_points"] = _scale(
                _vector(item["residual_points"], "joint.residual_points"), severity)
        for key in ("margin_rate_multiplier", "liquidation_days", "unfilled_leg",
                    "requires", "note"):
            if key in item:
                sc[key] = copy.deepcopy(item[key])
        out.append(sc)

    for item in ext.get("manual", []):
        if not item.get("enabled", True):
            continue
        sc = copy.deepcopy(item)
        sc.setdefault("group", "extensions")
        sc.setdefault("subgroup", "manual")
        sc.setdefault("severity", severity)
        sc.setdefault("tags", ["extensions", "manual"])
        sc.setdefault("cross_index", [1.0, 1.0, 1.0, 1.0])
        sc.setdefault("spot_pct", [0.0, 0.0, 0.0, 0.0])
        sc.setdefault("basis_level_pct", [0.0, 0.0, 0.0, 0.0])
        sc.setdefault("term_curve_pct", [0.0, 0.0, 0.0, 0.0])
        sc.setdefault("channel", "curve")
        sc["id"] = _scenario_id(("ext", "manual", sc.get("key", sc.get("id", "scenario"))),
                                severity)
        out.append(sc)
    return out


def generate_pair_spread_scenarios(base_points=20.0):
    """All 120 futures-leg pairs, both directions, three intensities.

    This optional extension is a direct-point scenario family, not the core
    grid.  It intentionally enumerates pairs, not the 5^16 leg box.
    """
    leg_keys = ["%s-%s" % (index, tenor)
                for index in INDEX_ORDER for tenor in TENOR_ORDER]
    out = []
    for i in range(len(leg_keys)):
        for j in range(i + 1, len(leg_keys)):
            a = leg_keys[i]
            b = leg_keys[j]
            for direction, sign in (("a_up_b_down", 1.0), ("a_down_b_up", -1.0)):
                for level, multiplier in (("1x", 1.0), ("2x", 2.0), ("3x", 3.0)):
                    points = base_points * multiplier
                    sc = _base_extension(
                        "%s_%s_%s" % (a, b, direction + "_" + level),
                        "Pair spread %s vs %s, %s, %s" % (a, b, direction, level),
                        "%s_%s_%s" % (a, b, direction + "_" + level),
                        "pair_spread", "direct", 1.0)
                    sc["leg_points"] = {a: sign * points, b: -sign * points}
                    sc["scale_by_spot"] = False
                    sc["pair"] = [a, b]
                    sc["intensity"] = level
                    out.append(sc)
    return out


def generate_five_state_grids(states=None):
    """Optional 5^4 term and 5^4 index grids; never 5^16.

    The grids are small, exhaustive boxes over four tenors or four indices,
    labelled as enumeration-only worst cases rather than global optima.
    """
    states = states or [-10.0, -5.0, 0.0, 5.0, 10.0]
    out = []
    for combo in itertools.product(states, repeat=4):
        term = list(combo)
        term_key = "_".join("%g" % x for x in term)
        sc = _base_extension(
            "term_" + term_key,
            "Five-state term grid " + str(term), "term_" + term_key, "grid_term", "curve", 1.0)
        sc["term_curve_pct"] = term
        sc["grid_note"] = "Exhaustive 5^4 term grid; not a global worst-case proof."
        out.append(sc)
    for combo in itertools.product(states, repeat=4):
        spot = list(combo)
        spot_key = "_".join("%g" % x for x in spot)
        sc = _base_extension(
            "spot_" + spot_key,
            "Five-state index grid " + str(spot), "spot_" + spot_key, "grid_spot", "curve", 1.0)
        sc["spot_pct"] = spot
        sc["grid_note"] = "Exhaustive 5^4 index grid; not a global worst-case proof."
        out.append(sc)
    return out


def validate_scenario(sc):
    if not sc.get("id"):
        raise UserError("Scenario is missing id.")
    if sc.get("channel") not in VALID_CHANNELS:
        raise UserError("Scenario %s has invalid channel %r."
                        % (sc.get("id"), sc.get("channel")))
    for field in ("spot_pct", "basis_level_pct", "term_curve_pct", "cross_index"):
        if field in sc:
            _vector(sc[field], "%s.%s" % (sc["id"], field))
    for field in ("basis_bp", "financing_bp", "short_adjust_bp", "residual_points",
                  "direct_tenor_points", "dividend_change_pct_by_bucket",
                  "dividend_bucket_changes", "borrow_bp", "borrow_rel_pct",
                  "term_bp", "basis_spot_bp"):
        if field in sc:
            _vector(sc[field], "%s.%s" % (sc["id"], field))
    if sc.get("channel") == "direct" and "direct_tenor_points" not in sc and "leg_points" not in sc:
        raise UserError("Direct scenario %s needs direct_tenor_points or leg_points."
                        % sc["id"])
    if sc.get("channel") == "borrow":
        drivers = [f for f in ("borrow_bp", "borrow_rel_pct", "basis_spot_bp")
                   if f in sc]
        if len(drivers) != 1:
            raise UserError("Borrow scenario %s needs exactly one of borrow_bp, "
                            "borrow_rel_pct, basis_spot_bp." % sc["id"])
    return sc


def build_scenario_set(scenarios_config, groups=None, severity=None,
                       include_pairs=False, include_grids=False,
                       validate=True):
    """Assemble core + selected extensions and return (list, metadata)."""
    if groups is None:
        groups = scenarios_config.get("default_scenario_groups", ["core", "extensions"])
    if isinstance(groups, str):
        groups = [g.strip() for g in groups.split(",") if g.strip()]
    active_severity = (float(scenarios_config.get("active_severity", 1.0))
                       if severity is None else float(severity))
    if active_severity <= 0:
        raise UserError("Scenario severity must be positive.")
    out = []
    core_meta = None
    if "core" in groups:
        core = copy.deepcopy(scenarios_config.get("core", {}))
        if not core.get("enabled", True):
            raise UserError("Core scenario group is disabled in scenarios.json.")
        core_meta = _core_meta(core)
        if core.get("expected_count") and not core_meta["matches_declared"]:
            core_meta["warning"] = (
                "Core count is %d, config declares %d. Edits to shape lists change the grid."
                % (core_meta["calculated_count"], core_meta["declared_expected_count"]))
        out.extend(list(generate_core_scenarios(core, active_severity)))
    abs_meta = None
    if "absolute" in groups:
        absolute = copy.deepcopy(scenarios_config.get("absolute", {}))
        abs_scenarios = generate_absolute_scenarios(absolute, active_severity)
        out.extend(abs_scenarios)
        abs_meta = {"count": len(abs_scenarios),
                    "expected_count": absolute.get("expected_count"),
                    "matches_declared": (absolute.get("expected_count") is None or
                                         len(abs_scenarios) == absolute.get("expected_count"))}
        if not abs_meta["matches_declared"]:
            abs_meta["warning"] = (
                "Absolute group count is %d, config declares %s."
                % (len(abs_scenarios), absolute.get("expected_count")))
    ext_meta = None
    if "extensions" in groups:
        ext = copy.deepcopy(scenarios_config.get("extensions", {}))
        if ext.get("enabled", True):
            ext_scenarios = generate_extension_scenarios(ext, active_severity)
            out.extend(ext_scenarios)
            ext_meta = {"count": len(ext_scenarios)}
        else:
            ext_meta = {"count": 0, "disabled": True}
    if "manual" in groups:
        manual = copy.deepcopy(scenarios_config.get("manual_scenarios", []))
        out.extend(manual)
    if include_pairs:
        pairs = generate_pair_spread_scenarios()
        out.extend(pairs)
        if ext_meta is None:
            ext_meta = {"count": 0}
        ext_meta["pair_count"] = len(pairs)
    if include_grids:
        grids = generate_five_state_grids()
        out.extend(grids)
        if ext_meta is None:
            ext_meta = {"count": 0}
        ext_meta["grid_count"] = len(grids)
    seen = set()
    unique = []
    for sc in out:
        if not sc.get("enabled", True):
            continue
        if validate:
            validate_scenario(sc)
        if sc["id"] in seen:
            raise UserError("Duplicate scenario id: %s" % sc["id"])
        seen.add(sc["id"])
        unique.append(sc)
    counts = {}
    channels = {}
    subgroups = {}
    for sc in unique:
        counts[sc.get("group", "?")] = counts.get(sc.get("group", "?"), 0) + 1
        channels[sc.get("channel", "?")] = channels.get(sc.get("channel", "?"), 0) + 1
        subgroups[sc.get("subgroup", "?")] = subgroups.get(sc.get("subgroup", "?"), 0) + 1
    meta = {
        "total_count": len(unique),
        "group_counts": counts,
        "by_group": counts,
        "channel_counts": channels,
        "subgroup_counts": subgroups,
        "core": core_meta,
        "extensions": ext_meta,
        "absolute": abs_meta,
        "severity": active_severity,
        "requested_groups": groups,
    }
    return unique, meta


def scenario_set_summary(meta):
    lines = []
    lines.append("Scenario set: %d scenarios" % meta["total_count"])
    if meta.get("core"):
        core = meta["core"]
        lines.append("  Core grid: %d = %d spot x %d basis x (1 + %d term x %d cross)" % (
            core["calculated_count"], core["spot_shapes"], core["basis_shapes"],
            core["term_shapes"], core["cross_patterns"]))
        if core.get("warning"):
            lines.append("  WARNING: " + core["warning"])
    if meta.get("absolute"):
        lines.append("  Absolute borrow group: %s" % meta["absolute"])
    if meta.get("extensions"):
        lines.append("  Extensions: %s" % meta["extensions"])
    lines.append("  By group: %s" % meta["group_counts"])
    lines.append("  By channel: %s" % meta["channel_counts"])
    return "\n".join(lines)
