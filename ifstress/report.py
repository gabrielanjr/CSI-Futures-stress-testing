"""Reporting: CSV artifacts and an English screen summary.

All money columns carry an explicit unit suffix (``_usd``, ``_cny``).  Percent
and percentage-point fields are named ``_pct`` and ``_pp``; bp fields ``_bp``.
"""
import datetime
import os

from .pricing import INDEX_ORDER, TENOR_ORDER
from .utils import (ensure_dir, fmt_usd, fmt_cny, fmt_pct, fmt_num, sha256_file,
                    sha256_json, write_csv, write_json)

TOP_N = 10


def _shape(scenario):
    try:
        from .valuation import scenario_shape_text
        return scenario_shape_text(scenario)
    except Exception:
        return scenario.get("channel", "")


def _result_row(res):
    worst_leg = None
    if res.get("legs"):
        worst_leg = min(res["legs"], key=lambda l: l["pnl_cny"])
    gross = res.get("gross_pnl_cny", 0.0)
    interaction = res.get("interaction_cny", 0.0)
    return {
        "scenario_id": res["scenario_id"],
        "scenario_name": res["scenario_name"],
        "group": res.get("scenario_group", ""),
        "subgroup": res.get("subgroup", ""),
        "channel": res["channel"],
        "shape": res.get("shape", ""),
        "net_pnl_cny": round(res["net_pnl_cny"], 4),
        "net_pnl_usd": round(res["net_pnl_usd"], 4),
        "gross_pnl_cny": round(gross, 4),
        "stress_loss_cny": round(res["stress_loss_cny"], 4),
        "stress_loss_usd": round(res["stress_loss_usd"], 4),
        "fees_cny": round(res["fees_cny"], 4),
        "borrow_reval_pnl_cny": round(res.get("borrow_reval_pnl_cny", 0.0), 4),
        "borrow_reval_pnl_usd": round(res.get("borrow_reval_pnl_usd", 0.0), 4),
        "borrow_approx_pnl_cny": round(res.get("borrow_approx_pnl_cny", 0.0), 4),
        "borrow_approx_pnl_usd": round(res.get("borrow_approx_pnl_usd", 0.0), 4),
        "margin_required_cny": round(res["margin_required_cny"], 4),
        "worst_leg": ("%s %s %s" % (worst_leg["index"], worst_leg["tenor"], worst_leg["kind"])
                      if worst_leg else ""),
        "worst_leg_pnl_cny": round(worst_leg["pnl_cny"], 4) if worst_leg else 0.0,
        "source": res.get("scenario_group", ""),
    }


def _scenario_rows(results):
    return [_result_row(r) for r in results]


def _top_rows(results, n=TOP_N):
    ranked = sorted(results, key=lambda r: (-r["stress_loss_cny"], r["scenario_id"]))[:n]
    rows = []
    for i, r in enumerate(ranked, start=1):
        row = _result_row(r)
        row["rank"] = i
        rows.append(row)
    return rows


def _leg_rows(result):
    rows = []
    for l in result["legs"]:
        rows.append({
            "index": l["index"], "tenor": l["tenor"], "kind": l["kind"],
            "leg_key": l["leg_key"],
            "strategy": l.get("strategy", ""), "role": l.get("role", ""),
            "quantity": l["quantity"], "direction": (1 if l["quantity"] >= 0 else -1),
            "multiplier": l["multiplier"],
            "base_price": round(l["base_price"], 6),
            "stress_price": round(l["stress_price"], 6),
            "price_change": round(l["stress_price"] - l["base_price"], 6),
            "pnl_cny": round(l["pnl_cny"], 4),
            "pnl_usd": round(l["pnl_usd"], 4),
            "notional_cny": round(l["base_notional_cny"], 4),
            "borrow_mv_cny": round(l.get("borrow_mv_cny", 0.0), 4),
            "borrow_bpv_cny": round(l.get("borrow_bpv_cny", 0.0), 4),
            "borrow_delta_bp": round(l.get("borrow_delta_bp", 0.0), 6),
            "borrow_approx_pnl_cny": round(l.get("borrow_approx_pnl_cny", 0.0), 4),
            "delta_cny_per_point": round(l["quantity"] * l["multiplier"], 6),
        })
    return rows


def _top_leg_rows(top):
    rows = []
    for rank, result in enumerate(top, start=1):
        for row in _leg_rows(result):
            row["rank"] = rank
            row["scenario_id"] = result["scenario_id"]
            rows.append(row)
    return rows


def _leg_factor_rows(result):
    rows = []
    for leg in result.get("legs", []):
        for factor, value in leg.get("factor_pnl_cny", {}).items():
            rows.append({
                "index": leg["index"], "tenor": leg["tenor"], "kind": leg["kind"],
                "leg_key": leg["leg_key"], "strategy": leg.get("strategy", ""),
                "role": leg.get("role", ""), "factor": factor,
                "pnl_cny": round(value, 4),
                "pnl_usd": round(value / result["fx_usdcny"], 4),
            })
    return rows


def _attribution_rows(result):
    rows = []
    groups = result.get("factor_pnl_cny", {})
    gross = abs(result.get("gross_pnl_cny", 0.0))
    for name, value in groups.items():
        rows.append({
            "dimension": "factor", "bucket": name,
            "pnl_cny": round(value, 4), "pnl_usd": round(value / result["fx_usdcny"], 4),
            "share_of_gross_pct": round(value / gross * 100.0, 4) if gross else 0.0,
        })
    interaction = result.get("interaction_cny", 0.0)
    rows.append({
        "dimension": "factor", "bucket": "INTERACTION",
        "pnl_cny": round(interaction, 4),
        "pnl_usd": round(interaction / result["fx_usdcny"], 4),
        "share_of_gross_pct": round(interaction / gross * 100.0, 4) if gross else 0.0,
    })
    return rows


def _sizing_rows(sizing_reports, market):
    rows = []
    for r in sizing_reports:
        rows.append({
            "template_id": r["template_id"],
            "template_name": r["template_name"],
            "scenario_source": r["scenario_source"],
            "scenario_count": r["scenario_count"],
            "limit_usd": round(r["limit_usd"], 4),
            "limit_cny": round(r["limit_cny"], 4),
            "limit_usd_million": round(r["limit_usd"] / 1e6, 6),
            "worst_loss_per_pack_usd": round(r["worst_loss_per_pack_usd"], 4),
            "continuous_scale": ("" if r["continuous_scale"] is None
                                 else round(r["continuous_scale"], 6)),
            "continuous_gross_usd": ("" if r["continuous_gross_usd"] is None
                                     else round(r["continuous_gross_usd"], 4)),
            "verified_scale_integer": r["verified_scale_integer"],
            "verified_gross_usd": round(r["verified_gross_usd"], 4),
            "verified_gross_cny": round(r["verified_gross_cny"], 4),
            "verified_loss_usd": round(r["verified_loss_usd"], 4),
            "verified_loss_cny": round(r["verified_loss_cny"], 4),
            "borrow_mv_usd": (round(r["best"]["worst_result"]["borrow_mv_cny"]
                                    / market["fx_usdcny"], 4) if r["best"] else 0.0),
            "borrow_bpv_usd_per_bp": (round(r["best"]["worst_result"]["borrow_bpv_cny"]
                                            / market["fx_usdcny"], 6) if r["best"] else 0.0),
            "worst_borrow_reval_usd": (round(r["best"]["worst_result"]["borrow_reval_pnl_cny"]
                                             / market["fx_usdcny"], 4) if r["best"] else 0.0),
            "worst_borrow_approx_usd": (round(r["best"]["worst_result"]["borrow_approx_pnl_cny"]
                                              / market["fx_usdcny"], 4) if r["best"] else 0.0),
            "remaining_budget_usd": round(r["remaining_budget_usd"], 4),
            "status": r["status"],
            "binding_next_scale": r["binding"],
            "spot_leg_count": r["best"]["portfolio"]["spot_lots"] if r["best"] else 0,
            "spot_notional_cny": (round(r["best"]["portfolio"]["spot_abs_notional_cny"], 4)
                                  if r["best"] else 0.0),
            "spot_notional_usd": (round(r["best"]["portfolio"]["spot_abs_notional_cny"]
                                        / market["fx_usdcny"], 4) if r["best"] else 0.0),
            "future_lots": r["best"]["portfolio"]["future_lots"] if r["best"] else 0,
            "actual_delta_bias_pct": (round(r["best"]["portfolio"]["actual_delta_bias_pct"], 6)
                                      if r["best"] and
                                      r["best"]["portfolio"].get("actual_delta_bias_pct") is not None
                                      else ""),
            "worst_scenario": r["best"]["worst_scenario_id"] if r["best"] else "",
            "margin_required_cny": (round(r["best"]["worst_result"]["margin_required_cny"], 4)
                                    if r["best"] else 0.0),
            "margin_gap_cny": (round(r["best"]["worst_result"]["margin_gap_cny"], 4)
                               if r["best"] else 0.0),
            "next_scale": r["next_failure"]["scale"] if r["next_failure"] else "",
            "next_failure": ("; ".join(r["next_failure"]["violations"])
                             if r["next_failure"] else ""),
            "method": r["method"],
        })
    return rows


def _candidate_rows(sizing_reports):
    rows = []
    for r in sizing_reports:
        for c in r["tested_candidates"]:
            rows.append({
                "template_id": r["template_id"],
                "scale": c["scale"],
                "integer_scale": c["integer_scale"],
                "gross_usd": round(c["gross_notional_usd"], 4),
                "worst_loss_usd": round(c["worst_loss_usd"], 4),
                "worst_scenario": c["worst_scenario_id"],
                "loss_within_limit": c.get("loss_ok", ""),
                "feasible": c["feasible"],
                "violations": "; ".join(c["violations"]),
            })
    return rows


def write_forward_artifacts(output_dir, run_id, market, scenario_meta, results,
                            portfolio, configs, input_files=None, command=None):
    ensure_dir(output_dir)
    paths = {}
    paths["summary"] = os.path.join(output_dir, "summary.csv")
    paths["scenario_results"] = os.path.join(output_dir, "scenario_results.csv")
    paths["top10"] = os.path.join(output_dir, "top10.csv")
    paths["legs_worst"] = os.path.join(output_dir, "legs_worst.csv")
    paths["legs_top10"] = os.path.join(output_dir, "legs_top10.csv")
    paths["attribution_worst"] = os.path.join(output_dir, "attribution_worst.csv")
    paths["attribution_legs"] = os.path.join(output_dir, "attribution_legs_worst.csv")

    worst = min(results, key=lambda r: (-r["stress_loss_cny"], r["scenario_id"]))
    summary_rows = [
        {"metric": "run_id", "value": run_id},
        {"metric": "valuation_date", "value": market["valuation_date"]},
        {"metric": "snapshot_id", "value": market["snapshot"]["snapshot_id"]},
        {"metric": "snapshot_status", "value": market["snapshot"]["status"]},
        {"metric": "fx_usdcny", "value": market["fx_usdcny"]},
        {"metric": "scenario_count", "value": len(results)},
        {"metric": "scenario_groups", "value": str(scenario_meta.get("by_group", {}))},
        {"metric": "portfolio_template", "value": portfolio["template_id"]},
        {"metric": "scale", "value": portfolio["scale"]},
        {"metric": "gross_notional_usd", "value": round(portfolio["gross_notional_usd"], 4)},
        {"metric": "gross_notional_cny", "value": round(portfolio["gross_notional_cny"], 4)},
        {"metric": "net_notional_usd", "value": round(portfolio["net_notional_usd"], 4)},
        {"metric": "borrow_mv_cny", "value": round(worst.get("borrow_mv_cny", 0.0), 4)},
        {"metric": "borrow_mv_usd", "value": round(worst.get("borrow_mv_usd", 0.0), 4)},
        {"metric": "borrow_bpv_cny_per_bp", "value": round(worst.get("borrow_bpv_cny", 0.0), 6)},
        {"metric": "borrow_bpv_usd_per_bp", "value": round(worst.get("borrow_bpv_usd", 0.0), 6)},
        {"metric": "worst_scenario", "value": worst["scenario_id"]},
        {"metric": "worst_scenario_name", "value": worst["scenario_name"]},
        {"metric": "worst_stress_loss_usd", "value": round(worst["stress_loss_usd"], 4)},
        {"metric": "worst_stress_loss_cny", "value": round(worst["stress_loss_cny"], 4)},
        {"metric": "worst_net_pnl_usd", "value": round(worst["net_pnl_usd"], 4)},
        {"metric": "worst_borrow_reval_pnl_usd", "value": round(worst.get("borrow_reval_pnl_usd", 0.0), 4)},
        {"metric": "worst_borrow_approx_pnl_usd", "value": round(worst.get("borrow_approx_pnl_usd", 0.0), 4)},
        {"metric": "worst_borrow_reval_residual_usd", "value": round(worst.get("borrow_reval_residual_usd", 0.0), 6)},
        {"metric": "worst_margin_gap_cny", "value": round(worst["margin_gap_cny"], 4)},
        {"metric": "worst_execution_cost_cny", "value": round(worst.get("execution_cost_cny", 0.0), 4)},
        {"metric": "positive_scenarios", "value": sum(1 for r in results if r["stress_loss_cny"] > 0)},
        {"metric": "zero_loss_scenarios", "value": sum(1 for r in results if r["stress_loss_cny"] == 0)},
        {"metric": "command", "value": command or ""},
    ]
    write_csv(paths["summary"], ["metric", "value"], summary_rows)
    write_csv(paths["scenario_results"],
              ["scenario_id", "scenario_name", "group", "subgroup", "channel", "shape",
               "net_pnl_cny", "net_pnl_usd", "gross_pnl_cny", "stress_loss_cny", "stress_loss_usd",
               "fees_cny", "borrow_reval_pnl_cny", "borrow_reval_pnl_usd",
               "borrow_approx_pnl_cny", "borrow_approx_pnl_usd",
               "margin_required_cny", "worst_leg", "worst_leg_pnl_cny", "source"],
              _scenario_rows(results))
    write_csv(paths["top10"],
              ["rank", "scenario_id", "scenario_name", "group", "subgroup", "channel", "shape",
               "net_pnl_cny", "net_pnl_usd", "gross_pnl_cny", "stress_loss_cny", "stress_loss_usd",
               "fees_cny", "borrow_reval_pnl_cny", "borrow_reval_pnl_usd",
               "borrow_approx_pnl_cny", "borrow_approx_pnl_usd",
               "margin_required_cny", "worst_leg", "worst_leg_pnl_cny", "source"],
              _top_rows(results))
    write_csv(paths["legs_worst"],
              ["index", "tenor", "kind", "leg_key", "strategy", "role", "quantity",
               "direction", "multiplier", "base_price", "stress_price", "price_change",
               "pnl_cny", "pnl_usd", "notional_cny", "borrow_mv_cny", "borrow_bpv_cny",
               "borrow_delta_bp", "borrow_approx_pnl_cny", "delta_cny_per_point"],
              _leg_rows(worst))
    write_csv(paths["legs_top10"],
              ["rank", "scenario_id", "index", "tenor", "kind", "leg_key", "strategy",
               "role", "quantity", "direction", "multiplier", "base_price",
               "stress_price", "price_change", "pnl_cny", "pnl_usd", "notional_cny",
               "borrow_mv_cny", "borrow_bpv_cny", "borrow_delta_bp",
               "borrow_approx_pnl_cny", "delta_cny_per_point"],
              _top_leg_rows(sorted(results, key=lambda r: (-r["stress_loss_cny"],
                                                          r["scenario_id"]))[:10]))
    write_csv(paths["attribution_worst"],
              ["dimension", "bucket", "pnl_cny", "pnl_usd", "share_of_gross_pct"],
              _attribution_rows(worst))
    write_csv(paths["attribution_legs"],
              ["index", "tenor", "kind", "leg_key", "strategy", "role", "factor",
               "pnl_cny", "pnl_usd"],
              _leg_factor_rows(worst))
    paths["config_used_json"] = os.path.join(output_dir, "config_used.json")
    write_json(paths["config_used_json"], configs)
    paths["config_digest_json"] = os.path.join(output_dir, "config_digest.json")
    write_json(paths["config_digest_json"], {
        "run_id": run_id,
        "digests": dict((k, sha256_json(v)) for k, v in configs.items()),
        "snapshot": market["snapshot"],
    })
    paths["inputs_manifest_json"] = os.path.join(output_dir, "inputs_manifest.json")
    files = []
    for name, path in (input_files or {}).items():
        if path and os.path.exists(path):
            files.append({"name": name, "path": os.path.abspath(path),
                          "sha256": sha256_file(path), "bytes": os.path.getsize(path)})
    write_json(paths["inputs_manifest_json"], {"run_id": run_id, "files": files})
    return paths


def write_sizing_artifacts(output_dir, run_id, sizing_reports, configs, market,
                           scenario_meta, command=None):
    ensure_dir(output_dir)
    paths = {
        "sizing": os.path.join(output_dir, "sizing.csv"),
        "sizing_candidates": os.path.join(output_dir, "sizing_candidates.csv"),
        "sizing_config_used": os.path.join(output_dir, "sizing_config_used.json"),
    }
    write_csv(paths["sizing"],
              ["template_id", "template_name", "scenario_source", "scenario_count",
               "limit_usd", "limit_cny", "limit_usd_million", "worst_loss_per_pack_usd",
               "continuous_scale", "continuous_gross_usd", "verified_scale_integer",
               "verified_gross_usd", "verified_gross_cny", "verified_loss_usd",
               "verified_loss_cny", "borrow_mv_usd", "borrow_bpv_usd_per_bp",
               "worst_borrow_reval_usd", "worst_borrow_approx_usd",
               "remaining_budget_usd", "status", "binding_next_scale",
               "spot_leg_count", "spot_notional_cny", "spot_notional_usd",
               "future_lots", "actual_delta_bias_pct", "worst_scenario",
               "margin_required_cny", "margin_gap_cny", "next_scale", "next_failure", "method"],
              _sizing_rows(sizing_reports, market))
    write_csv(paths["sizing_candidates"],
              ["template_id", "scale", "integer_scale", "gross_usd", "worst_loss_usd",
               "worst_scenario", "loss_within_limit", "feasible", "violations"],
              _candidate_rows(sizing_reports))
    write_json(paths["sizing_config_used"], {
        "run_id": run_id, "valuation_date": str(market["valuation_date"]),
        "fx_usdcny": market["fx_usdcny"], "scenario_count": scenario_meta.get("total_count", 0),
        "scenario_groups": scenario_meta.get("by_group", {}),
        "command": command or "",
        "strategies": configs["strategies"],
        "sizing": configs["scenarios"].get("sizing", {}),
    })
    return paths


def write_sizing_html(path, sizing_reports, market, run_id):
    """Standalone HTML summary; optional and dependency-free."""
    import html
    rows = []
    for r in sizing_reports:
        rows.append(
            "<tr><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>" % (
                html.escape(r["template_id"]), fmt_usd(r["limit_usd"]),
                ("%d" % r["verified_scale_integer"]), fmt_usd(r["verified_loss_usd"]),
                html.escape(r["status"]), html.escape(r["binding"])))
    body = """<!doctype html><html><head><meta charset="utf-8">
<title>IF stress sizing %s</title>
<style>body{font-family:Segoe UI,Arial,sans-serif;margin:2rem}table{border-collapse:collapse}
td,th{border:1px solid #ccc;padding:6px 10px;text-align:left}th{background:#f2f2f2}</style>
</head><body><h1>IF futures reverse sizing</h1>
<p>Run %s; valuation date %s; USDCNY %.4f. Synthetic data is labelled SYNTHETIC.</p>
<table><tr><th>Template</th><th>Limit</th><th>Verified packs</th><th>Verified loss</th>
<th>Status</th><th>Binding</th></tr>%s</table></body></html>""" % (
        html.escape(run_id), html.escape(run_id), html.escape(str(market["valuation_date"])),
        market["fx_usdcny"], "".join(rows))
    with open(path, "w", encoding="utf-8", newline="") as fh:
        fh.write(body)
    return path


def screen_summary(market, scenario_meta, results, portfolio, sizing_reports=None,
                   historical_meta=None, top_n=5):
    lines = []
    lines.append("=" * 78)
    lines.append("A-share index futures stress test | valuation date %s" % market["valuation_date"])
    lines.append("Snapshot: %s (%s) | FX USDCNY %.4f" % (
        market["snapshot"]["snapshot_id"], market["snapshot"]["status"], market["fx_usdcny"]))
    lines.append("Data label: %s" % market["snapshot"].get("data_label", ""))
    lines.append("Portfolio: %s | scale %s | gross %s | net %s" % (
        portfolio["template_id"], portfolio["scale"],
        fmt_usd(portfolio["gross_notional_usd"]), fmt_usd(portfolio["net_notional_usd"])))
    if sizing_reports:
        lines.append("Scenarios: %d | source %s (reverse sizing pass)" % (
            sizing_reports[0]["scenario_count"], sizing_reports[0]["scenario_source"]))
    else:
        lines.append("Scenarios: %d | groups %s" % (
            len(results), scenario_meta.get("by_group", {})))
    if market.get("warnings"):
        lines.append("Warnings:")
        for w in market["warnings"][:12]:
            lines.append("  - " + w)
    worst = min(results, key=lambda r: (-r["stress_loss_cny"], r["scenario_id"]))
    lines.append("-" * 78)
    lines.append("Worst stress loss: %s / %s" % (
        fmt_usd(worst["stress_loss_usd"]), fmt_cny(worst["stress_loss_cny"])))
    lines.append("Scenario: %s | %s" % (worst["scenario_id"], worst["scenario_name"]))
    lines.append("Net P&L %s | gross %s | fees %s" % (
        fmt_usd(worst["net_pnl_usd"]), fmt_usd(worst["gross_pnl_usd"]),
        fmt_usd(worst["fees_cny"] / market["fx_usdcny"])))
    lines.append("Margin required %s | gap %s | execution stress %s" % (
        fmt_cny(worst["margin_required_cny"]), fmt_cny(worst["margin_gap_cny"]),
        fmt_cny(worst.get("execution_cost_cny", 0.0))))
    lines.append("Borrow exposure: signed futures MV %s | BPV %s per +1 bp" % (
        fmt_usd(worst.get("borrow_mv_usd", 0.0)),
        fmt_usd(worst.get("borrow_bpv_usd", 0.0))))
    if worst.get("channel") == "borrow":
        lines.append("Borrow P&L (full reval) %s | BPV approx %s | residual %s" % (
            fmt_usd(worst.get("borrow_reval_pnl_usd", 0.0)),
            fmt_usd(worst.get("borrow_approx_pnl_usd", 0.0)),
            fmt_usd(worst.get("borrow_reval_residual_usd", 0.0))))
    if sizing_reports:
        lines.append("Worst scenario at the verified size:")
    else:
        lines.append("Top %d scenarios by stress loss:" % top_n)
    ranked = sorted(results, key=lambda r: (-r["stress_loss_cny"], r["scenario_id"]))[:top_n]
    for i, r in enumerate(ranked, start=1):
        lines.append("  %2d. %-46s %16s  %s" % (
            i, r["scenario_id"][:46], fmt_usd(r["stress_loss_usd"]),
            r.get("shape", "")[:60]))
    lines.append("Attribution of worst scenario (factor; interaction reconciles to gross):")
    gross = worst.get("gross_pnl_cny", 0.0)
    for name, value in worst.get("factor_pnl_cny", {}).items():
        share = (value / abs(gross) * 100.0) if gross else 0.0
        lines.append("  %-22s %16s  %6.2f%%" % (
            name, fmt_usd(value / worst["fx_usdcny"]), share))
    interaction = worst.get("interaction_cny", 0.0)
    lines.append("  %-22s %16s  %6.2f%%" % (
        "INTERACTION", fmt_usd(interaction / worst["fx_usdcny"]),
        (interaction / abs(gross) * 100.0) if gross else 0.0))
    if historical_meta:
        lines.append("Historical replay: %d scenarios, %d skipped, interpolation %.2f%%, "
                     "extrapolation %.2f%% (%s)" % (
                         historical_meta.get("scenarios", 0), historical_meta.get("skipped", 0),
                         100.0 * historical_meta.get("mapping_ratio_interpolated", 0.0),
                         100.0 * historical_meta.get("mapping_ratio_extrapolated", 0.0),
                         historical_meta.get("extrapolation", "")))
    if sizing_reports:
        lines.append("-" * 78)
        lines.append("Reverse sizing (USD loss limit -> largest verified integer position):")
        lines.append("  %-34s %10s %8s %14s %-16s" % (
            "template", "limit", "packs", "worst loss", "status"))
        for r in sizing_reports:
            lines.append("  %-34s %10s %8d %14s %-16s" % (
                r["template_id"][:34], fmt_usd(r["limit_usd"]),
                r["verified_scale_integer"], fmt_usd(r["verified_loss_usd"]), r["status"]))
    lines.append("=" * 78)
    return "\n".join(lines)
