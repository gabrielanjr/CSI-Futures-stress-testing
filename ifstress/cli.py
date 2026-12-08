"""Command line interface for the A-share index-futures stress project.

Examples
--------
python -m ifstress.cli forward --strategy calendar_IF_M1_M2_long --notional-usd 10000000
python -m ifstress.cli reverse --limit-usd 5000000 --strategy single_IF_M1_long
python -m ifstress.cli history-import --csv examples/history_synthetic.csv
"""
import argparse
import datetime
import os
import sys

from . import __version__
from .config import (apply_run_overrides, build_market_state, default_path,
                     load_configs)
from .historical import (build_historical_scenarios, generate_synthetic_history,
                         load_history, time_decay_crossing, write_empty_templates,
                         write_history_summary_csv)
from .pricing import INDEX_ORDER, TENOR_ORDER, PricingError
from .report import (screen_summary, write_forward_artifacts,
                     write_sizing_artifacts, write_sizing_html)
from .scenarios import build_scenario_set, scenario_set_summary
from .sizing import size_strategy, sizing_report_lines
from .strategies import (build_custom_portfolio, build_portfolio, get_template,
                         load_strategy_templates, scale_to_notional,
                         template_catalog_rows)
from .utils import (UserError, ensure_dir, fmt_usd, make_run_id, parse_date,
                    read_csv, read_json, write_csv, write_json)
from .valuation import evaluate_scenarios


# --------------------------------------------------------------------------- #
# Argument parsing helpers
# --------------------------------------------------------------------------- #
def _parse_kv_list(items, field):
    out = {}
    for item in items or []:
        if "=" not in item:
            raise UserError("%s expects KEY=VALUE, got %r." % (field, item))
        key, value = item.split("=", 1)
        key = key.strip().upper()
        if not key:
            raise UserError("%s has an empty key." % field)
        out[key] = value.strip()
    return out


def _parse_expiries(items):
    common = {}
    per_index = {}
    for key, value in _parse_kv_list(items, "--expiries").items():
        if ":" in key:
            idx, tenor = key.split(":", 1)
            if idx not in INDEX_ORDER or tenor not in TENOR_ORDER:
                raise UserError("Expiry key %s expects INDEX:TENOR." % key)
            per_index.setdefault(idx, {})[tenor] = value
        else:
            if key not in TENOR_ORDER:
                raise UserError("Expiry tenor %s is not one of %s." % (key, list(TENOR_ORDER)))
            common[key] = value
    return common, per_index


def _parse_spots(items):
    out = {}
    for key, value in _parse_kv_list(items, "--spot").items():
        if key not in INDEX_ORDER:
            raise UserError("--spot index %s is not one of %s." % (key, list(INDEX_ORDER)))
        out[key] = float(value)
    return out


def _parse_borrow(items):
    out = {}
    for key, value in _parse_kv_list(items, "--borrow").items():
        if key not in INDEX_ORDER:
            raise UserError("--borrow index %s is not one of %s." % (key, list(INDEX_ORDER)))
        parts = [p.strip() for p in value.replace(";", ",").split(",") if p.strip()]
        if len(parts) != 5:
            raise UserError("--borrow %s needs five annualized percent values "
                            "(30/60/90/180/270d)." % key)
        out[key] = [float(p) for p in parts]
    return out


def _scenario_meta(counts, label):
    by_group = {}
    for name, n in counts.items():
        by_group[name] = by_group.get(name, 0) + int(n)
    return {"by_group": by_group, "total_count": sum(by_group.values()),
            "label": label}


def _merge_meta(parts):
    by_group = {}
    channels = {}
    for p in parts:
        for k, v in p.get("by_group", {}).items():
            by_group[k] = by_group.get(k, 0) + int(v)
        for k, v in p.get("channel_counts", {}).items():
            channels[k] = channels.get(k, 0) + int(v)
    return {"by_group": by_group, "channel_counts": channels,
            "total_count": sum(by_group.values())}


def _build_scenario_set(args, configs, market):
    """Return (scenarios, meta, historical_data, historical_meta)."""
    mode = getattr(args, "scenario_set", "hypothetical")
    group_value = getattr(args, "groups", None)
    if mode == "absolute":
        group_value = ["absolute"]
    if group_value is None:
        group_value = configs["scenarios"].get("default_scenario_groups", ["core", "extensions"])
    if isinstance(group_value, str):
        group_value = group_value.split(",")
    groups = [g.strip() for g in group_value if g and g.strip()]
    severity = getattr(args, "severity", None)
    scenarios = []
    metas = []
    hist = None
    hist_meta = None
    if mode in ("hypothetical", "combined", "absolute"):
        sc, meta = build_scenario_set(
            configs["scenarios"], groups=groups, severity=severity,
            include_pairs=bool(getattr(args, "include_pairs", False)),
            include_grids=bool(getattr(args, "include_grids", False)))
        scenarios.extend(sc)
        metas.append(meta)
    if mode in ("historical", "combined"):
        if not getattr(args, "history_csv", None):
            raise UserError("--scenario-set %s needs --history-csv." % mode)
        hist = load_history(args.history_csv)
        windows = None
        if getattr(args, "windows", None):
            windows = [int(x) for x in args.windows.split(",") if x.strip()]
        event_keys = None
        if getattr(args, "events", None):
            event_keys = [x.strip() for x in args.events.split(",") if x.strip()]
        built = build_historical_scenarios(
            hist, market, configs, window_lengths=windows,
            include_events=not bool(getattr(args, "no_events", False)),
            event_keys=event_keys, extrapolation=getattr(args, "extrapolation", None),
            max_windows_per_length=getattr(args, "max_history_windows", None))
        if not built["scenarios"]:
            reasons = "; ".join(s["reason"] for s in built["meta"]["skip_reasons"][:3])
            raise UserError("No historical windows could be built. %s" % reasons)
        scenarios.extend(built["scenarios"])
        hist_meta = built["meta"]
        metas.append(_scenario_meta({"historical": len(built["scenarios"])}, "historical"))
    if not scenarios:
        raise UserError("The selected scenario set is empty.")
    meta = _merge_meta(metas)
    meta["group_counts"] = dict(meta["by_group"])
    if mode in ("hypothetical", "combined") and metas:
        meta["core"] = metas[0].get("core")
        meta["extensions"] = metas[0].get("extensions")
    if mode == "absolute" and metas:
        meta["absolute"] = metas[0].get("absolute")
    meta["historical"] = hist_meta
    meta["mode"] = mode
    meta["requested_groups"] = groups
    return scenarios, meta, hist, hist_meta


def _base_market(args):
    if getattr(args, "config_dir", None):
        market_path = os.path.join(args.config_dir, "market.json")
        strategies_path = os.path.join(args.config_dir, "strategies.json")
        scenarios_path = os.path.join(args.config_dir, "scenarios.json")
    else:
        market_path = args.market or default_path("market")
        strategies_path = args.strategies or default_path("strategies")
        scenarios_path = args.scenarios or default_path("scenarios")
    configs = load_configs(market_path, strategies_path, scenarios_path)
    common, per_index = _parse_expiries(getattr(args, "expiries", None) or [])
    raw = apply_run_overrides(
        configs["market"],
        valuation_date=getattr(args, "valuation_date", None),
        fx=getattr(args, "fx", None),
        common_expiries=common, expiry_overrides=per_index,
        spot_overrides=_parse_spots(getattr(args, "spot", None) or []),
        borrow_overrides=_parse_borrow(getattr(args, "borrow", None) or []))
    market = build_market_state(raw, strict=bool(getattr(args, "strict", False)))
    configs["market"] = raw
    return configs, market


def _input_paths(args):
    out = {}
    for name in ("market", "strategies", "scenarios", "history_csv",
                 "custom_legs", "quotes_csv"):
        value = getattr(args, name, None)
        if value:
            out[name] = value
    if getattr(args, "config_dir", None):
        for name in ("market", "strategies", "scenarios"):
            out[name] = os.path.join(args.config_dir, name + ".json")
    return out


def _write_notes(path, text):
    with open(path, "w", encoding="utf-8", newline="") as fh:
        fh.write(text)
    return path


def _read_custom_legs(path):
    """Load a custom portfolio from JSON or from the CSV leg template."""
    if not str(path).lower().endswith(".csv"):
        return read_json(path)
    rows = read_csv(path)
    legs = []
    for raw in rows:
        row = dict((str(k).strip().lower(), v) for k, v in raw.items())
        kind = (row.get("kind") or "").strip().lower()
        if kind in ("future", "futures"):
            legs.append({"kind": "future", "index": (row.get("index") or "").strip().upper(),
                         "tenor": (row.get("tenor") or "").strip().upper(),
                         "quantity": row.get("quantity"),
                         "role": (row.get("role") or "custom").strip()})
        elif kind == "spot":
            leg = {"kind": "spot", "index": (row.get("index") or "").strip().upper(),
                   "role": (row.get("role") or "spot").strip()}
            if (row.get("notional_cny") or "").strip():
                leg["notional_cny"] = row["notional_cny"]
            elif (row.get("notional_usd") or "").strip():
                leg["notional_usd"] = row["notional_usd"]
            if (row.get("beta") or "").strip():
                leg["beta"] = row["beta"]
            legs.append(leg)
        else:
            raise UserError("Custom CSV line has invalid kind %r." % kind)
    return {"name": "custom CSV portfolio", "legs": legs}


def _build_custom(args, market, configs):
    spec = _read_custom_legs(args.custom_legs)
    return build_custom_portfolio(
        spec, market, configs, scale=args.scale or 1.0,
        name=spec.get("name", "custom"), template_id="custom")


# --------------------------------------------------------------------------- #
# Commands
# --------------------------------------------------------------------------- #
def cmd_forward(args):
    configs, market = _base_market(args)
    scenarios, meta, hist, hist_meta = _build_scenario_set(args, configs, market)
    if not args.quiet:
        print(scenario_set_summary(meta) if meta.get("mode") == "hypothetical"
              else "Scenario set: %d (%s)" % (len(scenarios), meta.get("mode")))
        for w in market.get("warnings", []):
            print("WARNING: " + w)
    if args.custom_legs:
        portfolio = _build_custom(args, market, configs)
    else:
        if not args.strategy:
            raise UserError("forward needs --strategy or --custom-legs.")
        template = get_template(configs["strategies"], args.strategy)
        scale = float(args.scale or 1.0)
        if args.notional_usd is not None:
            scale = scale_to_notional(template, market, configs, args.notional_usd,
                                      integer_scale=bool(args.integer))
        portfolio = build_portfolio(
            template, market, configs, scale=scale, integer_scale=bool(args.integer),
            delta_bias_pct=args.delta_bias_pct, delta_bias_usd=args.delta_bias_usd)
    if args.notional_usd is not None and not args.strategy:
        # Custom legs already carry CNY notionals; scale is the only size input.
        pass
    results, top = evaluate_scenarios(portfolio, scenarios, market, configs)
    run_id = make_run_id("forward")
    out_dir = os.path.abspath(args.out_dir or os.path.join("outputs", run_id))
    ensure_dir(out_dir)
    command = " ".join(sys.argv)
    paths = write_forward_artifacts(
        out_dir, run_id, market, meta, results, portfolio, configs,
        input_files=_input_paths(args), command=command)
    report_text = screen_summary(market, meta, results, portfolio,
                                 historical_meta=hist_meta)
    paths["screen_summary"] = _write_notes(os.path.join(out_dir, "screen_summary.txt"),
                                           report_text)
    if hist_meta:
        paths["history_summary"] = write_history_summary_csv(
            os.path.join(out_dir, "history_summary.csv"), hist_meta)
    if not args.quiet:
        print(report_text)
        print("Artifacts: %s" % out_dir)
        for key, path in sorted(paths.items()):
            print("  %-22s %s" % (key, path))
    return 0


def cmd_reverse(args):
    configs, market = _base_market(args)
    scenarios, meta, hist, hist_meta = _build_scenario_set(args, configs, market)
    templates = load_strategy_templates(configs["strategies"])
    if args.strategy and args.strategy.lower() != "all":
        wanted = [s.strip() for s in args.strategy.split(",") if s.strip()]
        by_id = dict((t["id"], t) for t in templates)
        for w in wanted:
            if w not in by_id:
                raise UserError("Unknown strategy %r; use list-strategies." % w)
        templates = [by_id[w] for w in wanted]
    else:
        templates = [t for t in templates if not t.get("custom")]
    constraints = {
        "max_lots_per_leg": args.max_lots_per_leg,
        "max_lots_total": args.max_lots_total,
        "margin_budget_cny": args.margin_budget_cny,
        "delta_tolerance_usd": args.delta_tolerance_usd,
        "tenor_concentration_limit": args.tenor_concentration_limit,
        "adv_contracts_per_day": args.adv_contracts,
        "liquidation_days": args.liquidation_days,
        "max_gross_usd": args.max_gross_usd,
    }
    reports = []
    for t in templates:
        reports.append(size_strategy(
            t["id"], market, configs, scenarios, args.limit_usd,
            scenario_source=meta.get("mode", "hypothetical"),
            constraints=constraints,
            delta_bias_pct=args.delta_bias_pct,
            delta_bias_usd=args.delta_bias_usd,
            hard_cap=args.hard_cap))
    run_id = make_run_id("reverse")
    out_dir = os.path.abspath(args.out_dir or os.path.join("outputs", run_id))
    ensure_dir(out_dir)
    command = " ".join(sys.argv)
    paths = write_sizing_artifacts(out_dir, run_id, reports, configs, market,
                                   meta, command=command)
    paths["screen_summary"] = _write_notes(
        os.path.join(out_dir, "screen_summary.txt"),
        screen_summary(market, meta, [r["best"]["worst_result"] for r in reports if r["best"]],
                       reports[0]["best"]["portfolio"] if reports and reports[0]["best"]
                       else {"template_id": "none", "scale": 0,
                             "gross_notional_usd": 0.0, "net_notional_usd": 0.0},
                       sizing_reports=reports, historical_meta=hist_meta))
    paths["sizing_html"] = write_sizing_html(
        os.path.join(out_dir, "sizing.html"), reports, market, run_id)
    if not args.quiet:
        print("Reverse sizing | limit %s | scenarios %d (%s)" % (
            fmt_usd(args.limit_usd), len(scenarios), meta.get("mode")))
        for r in reports:
            print(sizing_report_lines(r))
            print("")
        print("Artifacts: %s" % out_dir)
        for key, path in sorted(paths.items()):
            print("  %-22s %s" % (key, path))
    return 0


def cmd_history_import(args):
    if args.synthetic_out:
        info = generate_synthetic_history(
            args.synthetic_out, start=args.synthetic_start, end=args.synthetic_end,
            seed=args.seed)
        print("Wrote SYNTHETIC history: %s (%d rows, %s..%s, seed %s)." % (
            info["path"], info["rows"], info["start"], info["end"], info["seed"]))
        print("This file is a simulation, not observed market history.")
        if not args.csv:
            return 0
    if not args.csv:
        wide, long = write_empty_templates(args.out_dir or "templates")
        print("Wrote empty templates:")
        print("  " + wide)
        print("  " + long)
        return 0
    hist = load_history(args.csv)
    summary_path = os.path.join(args.out_dir or "outputs", "history_summary.csv")
    ensure_dir(os.path.dirname(os.path.abspath(summary_path)))
    write_history_summary_csv(summary_path, hist["meta"])
    print("Loaded %s history: %d dates, %s..%s, layout=%s, source=%s" % (
        args.csv, hist["meta"]["dates"], hist["meta"]["first_date"],
        hist["meta"]["last_date"], hist["meta"]["layout"], hist["meta"]["source"]))
    for idx, info in sorted(hist["meta"]["indices"].items()):
        print("  %s spot days %d | nodes %s" % (
            idx, info["spot_days"], info["node_coverage"]))
    if hist["meta"].get("warnings"):
        for w in hist["meta"]["warnings"][:10]:
            print("WARNING: " + w)
    print("Summary CSV: %s" % summary_path)
    return 0


def cmd_list_strategies(args):
    configs = load_configs(args.market, args.strategies, args.scenarios)
    rows = template_catalog_rows(configs["strategies"])
    if args.csv:
        write_csv(args.csv, ["id", "name", "family", "weighting", "sizing_basis",
                             "needs_history", "custom", "legs"], rows)
        print("Wrote %s (%d templates)." % (args.csv, len(rows)))
    for r in rows:
        print("%-38s %-46s %s" % (r["id"], r["name"], r["family"]))
    return 0


def cmd_import_quotes(args):
    """Batch update the 16 futures quotes from a CSV."""
    path = args.market or default_path("market")
    market = read_json(path)
    rows = read_csv(args.quotes_csv)
    if not rows:
        raise UserError("Quotes CSV is empty.")
    headers = set(k.strip().lower() for k in rows[0].keys())
    needed = {"index", "tenor", "contract", "price"}
    if not needed.issubset(headers):
        raise UserError("Quotes CSV needs columns index,tenor,contract,price "
                        "(optional quote_time,price_type,source).")
    snapshot_id = args.snapshot_id or "USER-%s" % parse_date(
        args.snapshot_date or market["snapshot"]["valuation_date"]).isoformat()
    as_of = args.as_of or (parse_date(args.snapshot_date
                                      or market["snapshot"]["valuation_date"]).isoformat()
                           + "T15:00:00+08:00")
    updated = 0
    for i, raw in enumerate(rows, start=2):
        row = dict((str(k).strip().lower(), v) for k, v in raw.items())
        idx = (row.get("index") or "").strip().upper()
        tenor = (row.get("tenor") or "").strip().upper()
        if idx not in INDEX_ORDER or tenor not in TENOR_ORDER:
            raise UserError("Quotes CSV line %d: invalid index/tenor %r/%r." % (i, idx, tenor))
        price = float(str(row["price"]).replace(",", ""))
        if price <= 0:
            raise UserError("Quotes CSV line %d: price must be positive." % i)
        market["quotes"].setdefault(idx, {})[tenor] = {
            "contract": (row.get("contract") or "").strip(),
            "price": price,
            "price_type": (row.get("price_type") or "SETTLEMENT").strip(),
            "source": (row.get("source") or "USER_IMPORT").strip(),
            "as_of": (row.get("quote_time") or as_of).strip(),
            "snapshot_id": snapshot_id,
            "currency": "CNY",
            "unit": "index points",
            "data_status": "USER_INPUT",
        }
        updated += 1
    market["snapshot"]["snapshot_id"] = snapshot_id
    market["snapshot"]["status"] = "USER_INPUT"
    if args.snapshot_date:
        market["snapshot"]["valuation_date"] = parse_date(args.snapshot_date).isoformat()
    market["snapshot"]["data_label"] = "USER_IMPORTED_QUOTES"
    if args.in_place:
        write_json(path, market)
        print("Updated %d quotes in %s (snapshot %s)." % (updated, path, snapshot_id))
    else:
        out = args.out or "market_updated.json"
        write_json(out, market)
        print("Updated %d quotes; wrote %s (use --in-place to replace config)." % (updated, out))
    return 0


def cmd_init(args):
    out = args.out_dir or "."
    ensure_dir(out)
    wide, long = write_empty_templates(os.path.join(out, "templates"))
    print("Wrote empty history templates:")
    print("  " + wide)
    print("  " + long)
    configs = load_configs()
    rows = template_catalog_rows(configs["strategies"])
    write_csv(os.path.join(out, "templates", "strategy_catalog.csv"),
              ["id", "name", "family", "weighting", "sizing_basis",
               "needs_history", "custom", "legs"], rows)
    print("Wrote templates/strategy_catalog.csv (%d templates)." % len(rows))

    market = read_json(default_path("market"))
    quote_rows = []
    for idx in INDEX_ORDER:
        for tenor in TENOR_ORDER:
            q = market["quotes"][idx][tenor]
            quote_rows.append({"index": idx, "tenor": tenor,
                               "contract": q["contract"], "price": "",
                               "quote_time": "", "price_type": "SETTLEMENT",
                               "source": "USER_IMPORT"})
    write_csv(os.path.join(out, "templates", "quotes_template.csv"),
              ["index", "tenor", "contract", "price", "quote_time",
               "price_type", "source"], quote_rows)
    print("Wrote templates/quotes_template.csv (16 rows; fill price/quote_time).")

    custom_rows = [
        {"kind": "future", "index": "IF", "tenor": "M1", "quantity": "-100",
         "notional_cny": "", "beta": "", "role": "short_hedge"},
        {"kind": "future", "index": "IF", "tenor": "Q1", "quantity": "100",
         "notional_cny": "", "beta": "", "role": "long_hedge"},
        {"kind": "spot", "index": "IF", "tenor": "", "quantity": "",
         "notional_cny": "10000000", "beta": "1.0", "role": "spot_long"},
    ]
    write_csv(os.path.join(out, "templates", "custom_portfolio_template.csv"),
              ["kind", "index", "tenor", "quantity", "notional_cny", "beta", "role"],
              custom_rows)
    print("Wrote templates/custom_portfolio_template.csv.")
    write_json(os.path.join(out, "templates", "custom_portfolio_example.json"), {
        "name": "Custom IF calendar plus spot",
        "pack_notional_usd": 1000000.0,
        "legs": [
            {"kind": "future", "index": "IF", "tenor": "M1", "quantity": -100,
             "role": "short_hedge"},
            {"kind": "future", "index": "IF", "tenor": "Q1", "quantity": 100,
             "role": "long_hedge"},
            {"kind": "spot", "index": "IF", "notional_cny": 10000000,
             "role": "spot_long"},
        ],
    })
    print("Wrote templates/custom_portfolio_example.json.")
    return 0


# --------------------------------------------------------------------------- #
# Parser
# --------------------------------------------------------------------------- #
def build_parser():
    parser = argparse.ArgumentParser(
        prog="ifstress",
        description="A-share index futures stress test and reverse sizing "
                    "(analytics only; no order routing).")
    parser.add_argument("--version", action="version", version="%(prog)s " + __version__)
    parser.add_argument("--debug", action="store_true", help="show a traceback on error")
    sub = parser.add_subparsers(dest="command")

    def common(p):
        p.add_argument("--debug", action="store_true", help=argparse.SUPPRESS)
        p.add_argument("--config-dir", help="directory holding market/strategies/scenarios JSON")
        p.add_argument("--market", help="market.json path")
        p.add_argument("--strategies", help="strategies.json path")
        p.add_argument("--scenarios", help="scenarios.json path")
        p.add_argument("--valuation-date", help="YYYY-MM-DD; defaults to market snapshot")
        p.add_argument("--fx", type=float, help="USDCNY; default from market.json")
        p.add_argument("--expiries", action="append",
                       help="M1=YYYY-MM-DD or IH:M1=YYYY-MM-DD (repeatable)")
        p.add_argument("--spot", action="append",
                       help="IH=2600 (repeatable; overrides the snapshot)")
        p.add_argument("--borrow", action="append",
                       help="IH=4.0,4.1,4.3,4.5,4.6 annualized %% at 30/60/90/180/270d")
        p.add_argument("--scenario-set", default="hypothetical",
                       choices=["hypothetical", "historical", "combined", "absolute"],
                       help="absolute selects the opt-in absolute borrow/basis group")
        p.add_argument("--groups", default=None,
                       help="hypothetical groups, e.g. core,extensions,absolute (default from config)")
        p.add_argument("--severity", type=float, help="scenario strength multiplier")
        p.add_argument("--include-pairs", action="store_true",
                       help="add 120 two-leg spread scenarios")
        p.add_argument("--include-grids", action="store_true",
                       help="add 2 x 5^4 five-state grids")
        p.add_argument("--history-csv", help="wide or long historical CSV")
        p.add_argument("--windows", help="historical window lengths in trading days, e.g. 1,5,10")
        p.add_argument("--events", help="comma-separated event keys")
        p.add_argument("--no-events", action="store_true")
        p.add_argument("--extrapolation", choices=["flat", "nearest", "linear", "none"])
        p.add_argument("--max-history-windows", type=int, default=None,
                       help="cap windows per length (useful for a quick check)")
        p.add_argument("--strict", action="store_true",
                       help="reject multiplier or snapshot inconsistencies")
        p.add_argument("--quiet", action="store_true")

    f = sub.add_parser("forward", help="stress an existing portfolio")
    common(f)
    f.add_argument("--strategy", help="strategy template id")
    f.add_argument("--custom-legs", help="JSON file with exact signed legs")
    g = f.add_mutually_exclusive_group()
    g.add_argument("--scale", type=float, help="packs of the template")
    g.add_argument("--notional-usd", type=float,
                   help="target USD notional; converted to packs (gross by default)")
    f.add_argument("--integer", action="store_true", help="round futures lots")
    f.add_argument("--delta-bias-pct", type=float)
    f.add_argument("--delta-bias-usd", type=float)
    f.add_argument("--out-dir", help="artifact directory")
    f.set_defaults(func=cmd_forward)

    r = sub.add_parser("reverse", help="largest verified size under a loss limit")
    common(r)
    r.add_argument("--limit-usd", type=float, required=True)
    r.add_argument("--strategy", default="all",
                   help="template id(s), comma separated, or all")
    r.add_argument("--delta-bias-pct", type=float)
    r.add_argument("--delta-bias-usd", type=float)
    r.add_argument("--max-lots-per-leg", type=float)
    r.add_argument("--max-lots-total", type=float)
    r.add_argument("--margin-budget-cny", type=float)
    r.add_argument("--delta-tolerance-usd", type=float)
    r.add_argument("--tenor-concentration-limit", type=float)
    r.add_argument("--adv-contracts", type=float)
    r.add_argument("--liquidation-days", type=float)
    r.add_argument("--max-gross-usd", type=float)
    r.add_argument("--hard-cap", type=int, help="maximum packs to test")
    r.add_argument("--out-dir", help="artifact directory")
    r.set_defaults(func=cmd_reverse)

    h = sub.add_parser("history-import", help="validate/import historical CSV")
    h.add_argument("--csv")
    h.add_argument("--out-dir", default="outputs/history")
    h.add_argument("--synthetic-out", help="write a labelled synthetic history CSV")
    h.add_argument("--synthetic-start", default="2015-01-05")
    h.add_argument("--synthetic-end", default="2024-12-31")
    h.add_argument("--seed", type=int, default=42)
    h.set_defaults(func=cmd_history_import)

    q = sub.add_parser("import-quotes", help="batch update the 16 futures quotes")
    q.add_argument("--quotes-csv", required=True)
    q.add_argument("--market")
    q.add_argument("--snapshot-date")
    q.add_argument("--snapshot-id")
    q.add_argument("--as-of")
    q.add_argument("--in-place", action="store_true")
    q.add_argument("--out")
    q.set_defaults(func=cmd_import_quotes)

    l = sub.add_parser("list-strategies", help="list configured and generated templates")
    l.add_argument("--market")
    l.add_argument("--strategies")
    l.add_argument("--scenarios")
    l.add_argument("--csv")
    l.set_defaults(func=cmd_list_strategies)

    i = sub.add_parser("init", help="write empty templates and a strategy catalog")
    i.add_argument("--out-dir", default=".")
    i.set_defaults(func=cmd_init)
    return parser


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "command", None):
        parser.print_help()
        return 0
    try:
        return args.func(args)
    except (UserError, PricingError) as exc:
        sys.stderr.write("ERROR: %s\n" % exc)
        return 2
    except FileNotFoundError as exc:
        sys.stderr.write("ERROR: %s\n" % exc)
        return 2
    except Exception as exc:
        if getattr(args, "debug", False):
            raise
        sys.stderr.write("ERROR: %s: %s\n" % (type(exc).__name__, exc))
        sys.stderr.write("Re-run with --debug for a traceback.\n")
        return 3


if __name__ == "__main__":
    sys.exit(main())
