"""Historical data loading and joint-window replay.

Two CSV layouts are accepted:

* wide  - one row per trading day with ``spot_IH`` ... ``borrow_IM_9M``.
* long  - one row per date/index/node with ``date,index,node,spot,borrow``.

The replay freezes today's DTE, position and FX and extracts only the joint
shock over a historical window.  It never stitches per-leg worst days into a
fake historical scenario, never square-root scales a one-day move, and never
fills a missing necessary node with zero.
"""
import csv
import datetime
import math
import os
import random

from .pricing import INDEX_ORDER, TENOR_ORDER, interpolate_curve
from .utils import (UserError, ensure_dir, parse_date, read_csv, write_csv,
                    fmt_pct)

NODE_LABELS = ("1M", "2M", "3M", "6M", "9M")
NODE_DAYS = (30, 60, 90, 180, 270)
NODE_BY_LABEL = dict(zip(NODE_LABELS, NODE_DAYS))
LABEL_BY_NODE = dict(zip(NODE_DAYS, NODE_LABELS))
WIDE_SPOT = dict((idx, "spot_" + idx) for idx in INDEX_ORDER)
WIDE_BORROW = dict(((idx, n), "borrow_%s_%s" % (idx, LABEL_BY_NODE[n]))
                   for idx in INDEX_ORDER for n in NODE_DAYS)


def _norm_header(h):
    return (h or "").strip().lower().replace(" ", "_").replace("-", "_")


def _canon_index(value):
    v = (value or "").strip().upper()
    aliases = {
        "IH": "IH", "SSE50": "IH", "SSE_50": "IH", "上证50": "IH",
        "IF": "IF", "CSI300": "IF", "CSI_300": "IF", "沪深300": "IF",
        "IC": "IC", "CSI500": "IC", "CSI_500": "IC", "中证500": "IC",
        "IM": "IM", "CSI1000": "IM", "CSI_1000": "IM", "中证1000": "IM",
    }
    if v not in aliases:
        raise UserError("Historical CSV has unknown index %r; expected IH/IF/IC/IM." % value)
    return aliases[v]


def _canon_node(value):
    v = (value or "").strip().upper()
    if v in NODE_BY_LABEL:
        return NODE_BY_LABEL[v]
    try:
        n = int(float(v))
    except (TypeError, ValueError):
        raise UserError("Historical CSV has unknown tenor node %r; expected 1M/2M/3M/6M/9M "
                        "or days 30/60/90/180/270." % value)
    if n not in LABEL_BY_NODE:
        raise UserError("Historical CSV node %s days is not one of %s." % (n, list(NODE_DAYS)))
    return n


def _num(text, field, path, line):
    if text is None or str(text).strip() == "":
        return None
    try:
        v = float(str(text).strip().replace(",", ""))
    except ValueError:
        raise UserError("%s line %s: %s is not numeric: %r" % (path, line, field, text))
    if not math.isfinite(v):
        raise UserError("%s line %s: %s is not finite." % (path, line, field))
    return v


def _borrow_value(text, unit, path, line):
    v = _num(text, "borrow", path, line)
    if v is None:
        return None
    u = (unit or "%").strip().lower()
    if u in ("bp", "bps", "basis_point", "basis_points"):
        return v / 100.0
    if u in ("%", "pct", "percent", "pp", "percentage_point", "percentage_points"):
        return v
    raise UserError("%s line %s: unknown borrow unit %r (use %% or bp)." % (path, line, unit))


def load_history(path, node_days=NODE_DAYS):
    """Load wide or long history and return a validated dict."""
    if not os.path.exists(path):
        raise UserError("Historical CSV not found: %s" % path)
    rows = read_csv(path)
    if not rows:
        raise UserError("Historical CSV is empty: %s" % path)
    headers = [_norm_header(h) for h in rows[0].keys()]
    is_long = ("index" in headers or "product" in headers) and (
        "node" in headers or "tenor" in headers or "days" in headers) and (
        "borrow" in headers or "implied_borrow" in headers)
    if is_long:
        data, meta = _load_long(path, rows)
    else:
        data, meta = _load_wide(path, rows)
    _validate_history(data, path)
    dates = sorted(data.keys())
    meta.update({
        "path": os.path.abspath(path),
        "layout": "long" if is_long else "wide",
        "dates": len(dates),
        "first_date": dates[0],
        "last_date": dates[-1],
        "indices": {},
    })
    sources = set()
    for d in dates:
        for idx in INDEX_ORDER:
            if idx in data[d]:
                src = (data[d][idx].get("meta", {}).get("source") or "").strip()
                if src:
                    sources.add(src.upper())
    if any("SYNTHETIC" in s for s in sources):
        meta["source"] = "SYNTHETIC"
    elif sources:
        meta["source"] = sorted(sources)[0]
    for idx in INDEX_ORDER:
        days_with_spot = sum(1 for d in dates if idx in data[d] and data[d][idx].get("spot") is not None)
        node_cov = {}
        for n in NODE_DAYS:
            node_cov[LABEL_BY_NODE[n]] = sum(
                1 for d in dates if idx in data[d] and data[d][idx]["borrow"].get(n) is not None)
        meta["indices"][idx] = {"spot_days": days_with_spot, "node_coverage": node_cov}
    return {"dates": dates, "by_date": data, "meta": meta,
            "node_days": list(NODE_DAYS)}


def _new_index_record():
    return {"spot": None, "borrow": {}, "meta": {}}


def _load_wide(path, rows):
    data = {}
    warnings = []
    for lineno, raw in enumerate(rows, start=2):
        row = dict((_norm_header(k), v) for k, v in raw.items())
        d = parse_date(row.get("date") or row.get("valuation_date") or row.get("trade_date"))
        if d is None:
            raise UserError("%s line %s: missing/invalid date." % (path, lineno))
        iso = d.isoformat()
        day = data.setdefault(iso, {})
        source = (row.get("source") or "UNSPECIFIED").strip() or "UNSPECIFIED"
        price_type = (row.get("price_type") or "implied_borrow").strip() or "implied_borrow"
        unit = (row.get("unit") or "%").strip() or "%"
        interpolated = str(row.get("interpolated") or "").strip().lower() in ("1", "true", "yes", "y")
        for idx in INDEX_ORDER:
            rec = day.setdefault(idx, _new_index_record())
            spot = _num(row.get(_norm_header(WIDE_SPOT[idx])), WIDE_SPOT[idx], path, lineno)
            if spot is not None:
                rec["spot"] = spot
                rec["meta"]["spot_source"] = source
                rec["meta"]["spot_price_type"] = (row.get("spot_price_type") or "index_close").strip()
            for n in NODE_DAYS:
                b = _borrow_value(row.get(_norm_header(WIDE_BORROW[(idx, n)])), unit, path, lineno)
                if b is not None:
                    rec["borrow"][n] = b
                    rec["meta"]["source"] = source
                    rec["meta"]["price_type"] = price_type
                    rec["meta"]["unit"] = "%"
                    rec["meta"]["interpolated"] = interpolated
        if all((row.get(_norm_header(WIDE_SPOT[idx])) or "").strip() == "" for idx in INDEX_ORDER):
            warnings.append("line %s has no spot value" % lineno)
    meta = {"warnings": warnings, "source": "CSV", "price_type": "implied_borrow",
            "unit": "%"}
    return data, meta


def _load_long(path, rows):
    data = {}
    warnings = []
    for lineno, raw in enumerate(rows, start=2):
        row = dict((_norm_header(k), v) for k, v in raw.items())
        d = parse_date(row.get("date") or row.get("valuation_date") or row.get("trade_date"))
        if d is None:
            raise UserError("%s line %s: missing/invalid date." % (path, lineno))
        if not (row.get("index") or row.get("product")):
            raise UserError("%s line %s: long layout needs index/product." % (path, lineno))
        idx = _canon_index(row.get("index") or row.get("product"))
        iso = d.isoformat()
        rec = data.setdefault(iso, {}).setdefault(idx, _new_index_record())
        spot = _num(row.get("spot"), "spot", path, lineno)
        if spot is not None:
            rec["spot"] = spot
            rec["meta"]["spot_source"] = (row.get("source") or "UNSPECIFIED").strip()
            rec["meta"]["spot_price_type"] = (row.get("spot_price_type") or "index_close").strip()
        node_text = row.get("node") or row.get("tenor") or row.get("days")
        borrow_text = row.get("borrow") or row.get("implied_borrow")
        if (borrow_text or "").strip() != "":
            if not node_text:
                raise UserError("%s line %s: borrow needs node/tenor/days." % (path, lineno))
            n = _canon_node(node_text)
            rec["borrow"][n] = _borrow_value(borrow_text, row.get("unit"), path, lineno)
            rec["meta"]["source"] = (row.get("source") or "UNSPECIFIED").strip()
            rec["meta"]["price_type"] = (row.get("price_type") or "implied_borrow").strip()
            rec["meta"]["unit"] = "%"
            rec["meta"]["interpolated"] = str(row.get("interpolated") or "").strip().lower() in (
                "1", "true", "yes", "y")
        elif not node_text:
            warnings.append("line %s has no borrow node (spot-only row)" % lineno)
    meta = {"warnings": warnings, "source": "CSV", "price_type": "implied_borrow",
            "unit": "%"}
    return data, meta


def _validate_history(data, path):
    for iso in sorted(data.keys()):
        day = data[iso]
        for idx in INDEX_ORDER:
            rec = day.get(idx)
            if rec is None:
                continue
            if rec["spot"] is not None and rec["spot"] <= 0:
                raise UserError("%s %s %s: spot must be positive." % (path, iso, idx))
            for n, b in rec["borrow"].items():
                if b is None or b < -100 or b > 500:
                    raise UserError("%s %s %s %s: implied Borrow %.4f%% is outside [-100,500]%%."
                                    % (path, iso, idx, LABEL_BY_NODE[n], b))


def write_empty_templates(directory):
    ensure_dir(directory)
    wide = ["date"] + [WIDE_SPOT[i] for i in INDEX_ORDER] + [
        WIDE_BORROW[(i, n)] for i in INDEX_ORDER for n in NODE_DAYS
    ] + ["source", "price_type", "unit", "interpolated"]
    long_fields = ["date", "index", "node", "spot", "borrow", "source", "price_type",
                   "unit", "interpolated"]
    wide_path = os.path.join(directory, "history_wide_template.csv")
    long_path = os.path.join(directory, "history_long_template.csv")
    write_csv(wide_path, wide, [])
    write_csv(long_path, long_fields, [])
    return wide_path, long_path


def generate_synthetic_history(path, start="2015-01-05", end="2024-12-31", seed=42):
    """Create a clearly-labelled synthetic daily history for demos/tests.

    This is not market data.  It is a reproducible process with a common equity
    factor, a small-cap beta, and a Borrow curve that responds to the trailing
    20-day move.  The file records ``source=SYNTHETIC`` and is never presented
    as an observed history.
    """
    start_d = parse_date(start)
    end_d = parse_date(end)
    if start_d is None or end_d is None or end_d <= start_d:
        raise UserError("Synthetic history needs a valid start before end.")
    rng = random.Random(seed)
    spots = {"IH": 2600.0, "IF": 3800.0, "IC": 6500.0, "IM": 7200.0}
    betas = {"IH": 0.65, "IF": 1.0, "IC": 1.25, "IM": 1.45}
    base_borrow = {"IH": 3.6, "IF": 4.6, "IC": 6.4, "IM": 7.4}
    rows = []
    d = start_d
    ret_hist = dict((idx, []) for idx in INDEX_ORDER)
    while d <= end_d:
        if d.weekday() < 5:
            common = rng.gauss(0.0002, 0.0095)
            day_ret = {}
            for idx in INDEX_ORDER:
                r = betas[idx] * common + rng.gauss(0.0, 0.0055)
                r = max(-0.095, min(0.095, r))
                spots[idx] = max(100.0, spots[idx] * (1.0 + r))
                day_ret[idx] = r
                ret_hist[idx].append(r)
            row = {"date": d.isoformat()}
            for idx in INDEX_ORDER:
                row["spot_" + idx] = round(spots[idx], 2)
                trail = sum(ret_hist[idx][-20:])
                for n in NODE_DAYS:
                    # Term premium rises with tenor; stress lifts front-end borrow.
                    b = base_borrow[idx] + 0.35 * math.log(n / 30.0) - 18.0 * trail
                    b = max(-1.0, min(25.0, b))
                    row["borrow_%s_%s" % (idx, LABEL_BY_NODE[n])] = round(b, 4)
            row["source"] = "SYNTHETIC"
            row["price_type"] = "implied_borrow"
            row["unit"] = "%"
            row["interpolated"] = "false"
            rows.append(row)
        d += datetime.timedelta(days=1)
    fields = ["date"] + [WIDE_SPOT[i] for i in INDEX_ORDER] + [
        WIDE_BORROW[(i, n)] for i in INDEX_ORDER for n in NODE_DAYS
    ] + ["source", "price_type", "unit", "interpolated"]
    ensure_dir(os.path.dirname(os.path.abspath(path)))
    write_csv(path, fields, rows)
    return {"path": os.path.abspath(path), "rows": len(rows), "start": start,
            "end": end, "source": "SYNTHETIC", "seed": seed}


def _leg_mapping(dte_days, delta_by_node, mode):
    """Map node shocks to one leg's DTE, recording interpolation/extrapolation."""
    res = interpolate_curve(
        float(dte_days), list(NODE_DAYS), delta_by_node, mode)
    left = res.get("left")
    right = res.get("right")
    exact = (left is not None and right is not None
             and float(left) == float(dte_days) == float(right))
    return res.get("value"), res.get("extrapolated", False), exact, left, right


def build_historical_scenarios(history, market, config, window_lengths=None,
                               include_events=True, event_keys=None,
                               extrapolation=None, max_windows_per_length=None):
    """Build joint historical shock scenarios.

    Every scenario uses one start and one end date for all indices/tenors.
    Windows missing a necessary spot or Borrow node are skipped with a reason.
    """
    hist_cfg = config.get("scenarios", {}).get("historical", {})
    windows = window_lengths or hist_cfg.get("default_windows", [1, 5, 10])
    mode = extrapolation or hist_cfg.get("extrapolation", "flat")
    if mode == "none":
        mode = "none"
    dates = history["dates"]
    by_date = history["by_date"]
    scenarios = []
    skipped = []
    mapping_stats = {"legs": 0, "interpolated": 0, "extrapolated": 0, "exact": 0}

    def one_window(start_iso, end_iso, window_days, label, event_key=None):
        start = by_date[start_iso]
        end = by_date[end_iso]
        spot_returns = {}
        borrow_changes = {}
        mapping = []
        reason = None
        for idx in INDEX_ORDER:
            s0 = start.get(idx, {}).get("spot")
            s1 = end.get(idx, {}).get("spot")
            if s0 is None or s1 is None or s0 <= 0:
                reason = "missing spot for %s at %s or %s" % (idx, start_iso, end_iso)
                break
            spot_returns[idx] = s1 / s0 - 1.0
            changes = {}
            for n in NODE_DAYS:
                b0 = start.get(idx, {}).get("borrow", {}).get(n)
                b1 = end.get(idx, {}).get("borrow", {}).get(n)
                if b0 is None or b1 is None:
                    reason = "missing Borrow node %s for %s at %s or %s" % (
                        LABEL_BY_NODE[n], idx, start_iso, end_iso)
                    break
                changes[n] = b1 - b0
            if reason:
                break
            borrow_changes[idx] = {}
            for tenor in TENOR_ORDER:
                leg = market["legs"][idx][tenor]
                # Current DTE is frozen; only the historical shape is mapped.
                value, extrapolated, exact, left, right = _leg_mapping(
                    float(leg["dte_days"]), changes, mode)
                if value is None:
                    reason = "no finite mapped Borrow for %s %s (DTE %s, mode %s)" % (
                        idx, tenor, leg["dte_days"], mode)
                    break
                borrow_changes[idx][tenor] = value
                mapping_stats["legs"] += 1
                if extrapolated:
                    mapping_stats["extrapolated"] += 1
                elif exact:
                    mapping_stats["exact"] += 1
                else:
                    mapping_stats["interpolated"] += 1
                mapping.append({
                    "index": idx, "tenor": tenor, "dte_days": leg["dte_days"],
                    "delta_b": value, "mode": mode, "extrapolated": extrapolated,
                    "left_node": left, "right_node": right,
                })
            if reason:
                break
        if reason:
            skipped.append({"start": start_iso, "end": end_iso, "window_days": window_days,
                            "label": label, "reason": reason})
            return
        scenarios.append({
            "id": "hist:%s:%s" % (label, end_iso),
            "name": "Historical %s window ending %s" % (label, end_iso),
            "group": "historical", "subgroup": label,
            "channel": "historical_curve",
            "spot_returns": spot_returns,
            "borrow_changes": borrow_changes,
            "window": {"start": start_iso, "end": end_iso, "days": window_days,
                       "event_key": event_key, "label": label},
            "mapping": mapping,
            "source": "SYNTHETIC_HISTORY" if "SYNTHETIC" in str(
                history.get("meta", {}).get("source", "")).upper() else "HISTORICAL_CSV",
        })

    for w in windows:
        w = int(w)
        if w <= 0:
            continue
        count = 0
        for i in range(w, len(dates)):
            start_iso = dates[i - w]
            end_iso = dates[i]
            one_window(start_iso, end_iso, w, "w%d" % w)
            count += 1
            if max_windows_per_length and count >= int(max_windows_per_length):
                break
    if include_events:
        for ev in hist_cfg.get("events", []):
            if event_keys and ev.get("key") not in event_keys:
                continue
            in_range = [d for d in dates if ev.get("start", "") <= d <= ev.get("end", "")]
            if len(in_range) < 2:
                skipped.append({"start": ev.get("start"), "end": ev.get("end"),
                                "window_days": None, "label": "event:" + ev.get("key", ""),
                                "reason": "no/insufficient data coverage for event window"})
                continue
            one_window(in_range[0], in_range[-1], None,
                       "event:%s" % ev.get("key", ""), event_key=ev.get("key"))
    meta = {
        "scenarios": len(scenarios),
        "skipped": len(skipped),
        "skip_reasons": skipped[:200],
        "mapping_stats": mapping_stats,
        "mapping_ratio_interpolated": (mapping_stats["interpolated"] / float(mapping_stats["legs"])
                                       if mapping_stats["legs"] else 0.0),
        "mapping_ratio_extrapolated": (mapping_stats["extrapolated"] / float(mapping_stats["legs"])
                                       if mapping_stats["legs"] else 0.0),
        "extrapolation": mode,
        "window_lengths": list(windows),
        "date_start": dates[0],
        "date_end": dates[-1],
        "policy": hist_cfg.get("data_policy", ""),
    }
    return {"scenarios": scenarios, "meta": meta}


def time_decay_crossing(market, days):
    """Return legs whose expiry is crossed by a forward time path."""
    crossed = []
    for idx in INDEX_ORDER:
        for tenor in TENOR_ORDER:
            leg = market["legs"][idx][tenor]
            if int(leg["dte_days"]) <= int(days):
                crossed.append({"index": idx, "tenor": tenor,
                                "dte_days": leg["dte_days"],
                                "expiry": leg["expiry"]})
    return crossed


def write_history_summary_csv(path, meta):
    rows = []
    rows.append({"metric": "rows_dates", "value": meta.get("dates", "")})
    rows.append({"metric": "first_date", "value": meta.get("first_date", "")})
    rows.append({"metric": "last_date", "value": meta.get("last_date", "")})
    rows.append({"metric": "layout", "value": meta.get("layout", "")})
    for idx, info in sorted(meta.get("indices", {}).items()):
        rows.append({"metric": "spot_days_" + idx, "value": info.get("spot_days", "")})
        for label, count in sorted(info.get("node_coverage", {}).items()):
            rows.append({"metric": "node_%s_%s" % (idx, label), "value": count})
    write_csv(path, ["metric", "value"], rows)
    return path
