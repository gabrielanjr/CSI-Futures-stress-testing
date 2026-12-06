"""Acceptance and regression tests (Python 3.6 standard library only)."""
import datetime
import json
import math
import os
import shutil
import tempfile
import unittest

from ifstress.config import build_market_state, load_configs
from ifstress.historical import (NODE_DAYS, build_historical_scenarios,
                                 load_history, time_decay_crossing)
from ifstress.pricing import (INDEX_ORDER, model_futures, interpolate_curve,
                              tau_years)
from ifstress.scenarios import build_scenario_set
from ifstress.sizing import size_strategy
from ifstress.strategies import (build_custom_portfolio, build_portfolio,
                                 get_template, load_strategy_templates)
from ifstress.utils import UserError, write_csv
from ifstress.valuation import (evaluate_portfolio, independent_box_worst,
                                top_worst)


def _portfolio(legs):
    positions = []
    for index, tenor, qty in legs:
        positions.append({
            "kind": "future", "leg_key": "%s-%s" % (index, tenor),
            "index": index, "tenor": tenor, "quantity": qty,
            "strategy": "test", "role": "test",
        })
    return {"name": "test", "template_id": "test", "positions": positions}


def _curve(spot=None, basis=None, term=None, cross=None, sid="test:curve"):
    return {
        "id": sid, "name": sid, "channel": "curve",
        "spot_pct": spot or [0.0, 0.0, 0.0, 0.0],
        "basis_level_pct": basis or [0.0, 0.0, 0.0, 0.0],
        "term_curve_pct": term or [0.0, 0.0, 0.0, 0.0],
        "cross_index": cross or [1.0, 1.0, 1.0, 1.0],
    }


class Base(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.configs = load_configs()
        cls.market = build_market_state(cls.configs["market"])
        cls.core, cls.core_meta = build_scenario_set(
            cls.configs["scenarios"], groups=["core"])


class PricingAndZeroShock(Base):
    def test_zero_shock_every_leg_is_zero(self):
        portfolio = _portfolio([("IH", "M1", 3), ("IF", "Q1", -2),
                                ("IC", "M2", 5), ("IM", "Q2", -1)])
        result = evaluate_portfolio(portfolio, _curve(), self.market, self.configs)
        self.assertAlmostEqual(result["gross_pnl_cny"], 0.0, places=6)
        self.assertAlmostEqual(result["stress_loss_cny"], 0.0, places=6)
        for leg in result["legs"]:
            self.assertAlmostEqual(leg["stress_price"], leg["base_price"], places=9)
            self.assertAlmostEqual(leg["pnl_cny"], 0.0, places=6)
            for value in leg["factor_pnl_cny"].values():
                self.assertAlmostEqual(value, 0.0, places=6)

    def test_usd_cny_converted_once(self):
        portfolio = _portfolio([("IF", "M1", 10)])
        result = evaluate_portfolio(portfolio, _curve(spot=[0, -10, 0, 0]),
                                    self.market, self.configs, fx=7.1234)
        self.assertAlmostEqual(result["stress_loss_usd"] * 7.1234,
                               result["stress_loss_cny"], places=5)
        self.assertAlmostEqual(result["net_pnl_usd"] * 7.1234,
                               result["net_pnl_cny"], places=5)
        self.assertNotAlmostEqual(result["stress_loss_usd"],
                                  result["stress_loss_cny"], places=2)

    def test_borrow_up_lowers_simplified_futures(self):
        f_low = model_futures(3800.0, 0.05, 0.25)
        f_high = model_futures(3800.0, 0.065, 0.25)
        self.assertLess(f_high, f_low)
        self.assertAlmostEqual(f_low, 3800.0 * (1.0 - 0.05 * 0.25), places=9)

    def test_act365_tau(self):
        tau = tau_years(datetime.date(2026, 12, 4), datetime.date(2026, 12, 18))
        self.assertAlmostEqual(tau, 14.0 / 365.0, places=12)
        with self.assertRaises(UserError):
            tau_years(datetime.date(2026, 12, 4), datetime.date(2026, 12, 4))


class AcceptanceNumbers(Base):
    def setUp(self):
        self.if_legs = [("IF", "M1", -100), ("IF", "M2", 50),
                        ("IF", "Q1", 150), ("IF", "Q2", -100)]
        self.if_port = _portfolio(self.if_legs)

    def test_multiplier_300(self):
        self.assertEqual(self.market["legs"]["IF"]["M1"]["multiplier"], 300)

    def test_negative_butterfly_direct_points_loss(self):
        scenario = {
            "id": "test:direct", "name": "direct", "channel": "direct",
            "spot_pct": [0.0, 0.0, 0.0, 0.0], "scale_by_spot": False,
            "direct_tenor_points": [20.0, -40.0, -40.0, 20.0],
            "leg_points": {"IF-M1": 20.0, "IF-M2": -40.0,
                           "IF-Q1": -40.0, "IF-Q2": 20.0},
        }
        result = evaluate_portfolio(self.if_port, scenario, self.market, self.configs)
        self.assertAlmostEqual(result["gross_pnl_cny"], -3600000.0, delta=1e-6)
        self.assertAlmostEqual(result["stress_loss_cny"], 3600000.0, delta=1e-6)

    def test_independent_forty_point_box(self):
        box = independent_box_worst(self.if_port, self.market, self.configs, 40.0)
        self.assertAlmostEqual(box["worst_loss_cny"], 4800000.0, delta=1e-6)
        self.assertTrue(box["is_global_optimum"])

    def test_dividend_migration_q1_to_q2(self):
        portfolio = _portfolio([("IF", "Q1", -100), ("IF", "Q2", 100)])
        scenario = {
            "id": "test:div", "name": "dividend migration", "channel": "fundamental",
            "spot_pct": [0.0, 0.0, 0.0, 0.0],
            "financing_bp": [0.0, 0.0, 0.0, 0.0],
            "short_adjust_bp": [0.0, 0.0, 0.0, 0.0],
            "residual_points": [0.0, 0.0, 0.0, 0.0],
            "dividend_bucket_changes": [0.0, 0.0, -15.0, 15.0],
        }
        result = evaluate_portfolio(portfolio, scenario, self.market, self.configs)
        by_tenor = dict((l["tenor"], l) for l in result["legs"])
        self.assertAlmostEqual(by_tenor["Q1"]["stress_price"] -
                               by_tenor["Q1"]["base_price"], 15.0, places=6)
        self.assertAlmostEqual(by_tenor["Q2"]["stress_price"] -
                               by_tenor["Q2"]["base_price"], 0.0, places=6)
        self.assertAlmostEqual(result["gross_pnl_cny"], -450000.0, delta=1e-6)


class ScenarioAndHistory(Base):
    def test_core_count_is_13431(self):
        self.assertEqual(len(self.core), 13431)
        self.assertEqual(self.core_meta["core"]["calculated_count"], 13431)
        # 11 spot x 11 basis x (zero + 22 term x 5 cross)
        self.assertEqual(11 * 11 * (1 + 22 * 5), 13431)

    def test_top_ten_order_and_ties(self):
        results = []
        for i, loss in enumerate([5, 100, 100, 0, 50, 7, 7, 7, 3, 1, 999]):
            results.append({"stress_loss_cny": float(loss), "scenario_id": "s%02d" % i})
        top = top_worst(results, 10)
        self.assertEqual(len(top), 10)
        self.assertEqual(top[0]["scenario_id"], "s10")
        self.assertEqual([r["scenario_id"] for r in top[1:3]], ["s01", "s02"])
        self.assertTrue(all(top[i]["stress_loss_cny"] >= top[i + 1]["stress_loss_cny"]
                            for i in range(9)))

    def test_delta_b_direction(self):
        portfolio = _portfolio([("IF", "M1", 100)])
        scenario = {
            "id": "test:hist", "name": "hist", "channel": "historical_curve",
            "spot_returns": {"IH": 0.0, "IF": 0.0, "IC": 0.0, "IM": 0.0},
            "borrow_changes": dict((idx, dict((t, 1.0) for t in ("M1", "M2", "Q1", "Q2")))
                                   for idx in INDEX_ORDER),
        }
        result = evaluate_portfolio(portfolio, scenario, self.market, self.configs)
        self.assertLess(result["gross_pnl_cny"], 0.0)

    def test_interpolation_and_missing_node_skip(self):
        r = interpolate_curve(45.0, [30.0, 60.0], [1.0, 2.0], "linear")
        self.assertAlmostEqual(r["value"], 1.5, places=12)
        self.assertFalse(r["extrapolated"])
        flat = interpolate_curve(20.0, [30.0, 60.0], [1.0, 2.0], "flat")
        self.assertAlmostEqual(flat["value"], 1.0, places=12)
        self.assertTrue(flat["extrapolated"])
        none = interpolate_curve(20.0, [30.0, 60.0], [1.0, 2.0], "none")
        self.assertIsNone(none["value"])

        tmp = tempfile.mkdtemp()
        try:
            path = os.path.join(tmp, "history.csv")
            fields = ["date"]
            for idx in INDEX_ORDER:
                fields.append("spot_" + idx)
            for idx in INDEX_ORDER:
                for n in NODE_DAYS:
                    fields.append("borrow_%s_%s" % (
                        idx, {30: "1M", 60: "2M", 90: "3M", 180: "6M", 270: "9M"}[n]))
            fields += ["source", "price_type", "unit", "interpolated"]
            rows = []
            for d in ("2020-01-02", "2020-01-03"):
                row = {"date": d, "source": "TEST", "price_type": "implied_borrow",
                       "unit": "%", "interpolated": "false"}
                for idx in INDEX_ORDER:
                    row["spot_" + idx] = 1000.0
                    for n in NODE_DAYS:
                        label = {30: "1M", 60: "2M", 90: "3M",
                                 180: "6M", 270: "9M"}[n]
                        row["borrow_%s_%s" % (idx, label)] = 5.0
                row["borrow_IM_1M"] = ""  # make the joint window unusable
                rows.append(row)
            write_csv(path, fields, rows)
            hist = load_history(path)
            built = build_historical_scenarios(
                hist, self.market, self.configs, window_lengths=[1],
                include_events=False)
            self.assertEqual(len(built["scenarios"]), 0)
            self.assertGreaterEqual(built["meta"]["skipped"], 1)
            self.assertIn("missing", built["meta"]["skip_reasons"][0]["reason"])
        finally:
            shutil.rmtree(tmp)

    def test_expiry_crossing_and_no_negative_dte(self):
        crossed = time_decay_crossing(self.market, 30)
        self.assertTrue(any(x["index"] == "IH" and x["tenor"] == "M1" for x in crossed))
        self.assertEqual(time_decay_crossing(self.market, 5), [])
        with self.assertRaises(UserError):
            tau_years(self.market["legs"]["IF"]["M1"]["expiry"],
                      self.market["legs"]["IF"]["M1"]["expiry"])


class TemplatesAndSizing(Base):
    def test_every_non_custom_template_builds(self):
        templates = load_strategy_templates(self.configs["strategies"])
        built = 0
        for template in templates:
            if template.get("custom"):
                continue
            portfolio = build_portfolio(template, self.market, self.configs,
                                        scale=2, integer_scale=True)
            self.assertTrue(portfolio["positions"], template["id"])
            built += 1
        self.assertGreater(built, 100)

    def test_spot_loss_does_not_create_futures_margin_gap(self):
        spec = {"name": "spot only", "legs": [
            {"kind": "spot", "index": "IF", "notional_cny": 1000000}]}
        portfolio = build_custom_portfolio(spec, self.market, self.configs)
        result = evaluate_portfolio(portfolio, _curve(spot=[0, -10, 0, 0]),
                                    self.market, self.configs)
        self.assertAlmostEqual(result["spot_pnl_cny"], -100000.0, places=2)
        self.assertAlmostEqual(result["margin_required_cny"], 0.0, places=6)
        self.assertAlmostEqual(result["margin_gap_cny"], 0.0, places=6)

    def test_custom_spot_beta_scales_spot_pnl(self):
        spec = {"name": "beta test", "legs": [
            {"kind": "spot", "index": "IF", "notional_cny": 1000000, "beta": 1.2}]}
        portfolio = build_custom_portfolio(spec, self.market, self.configs)
        result = evaluate_portfolio(portfolio, _curve(spot=[0, 10, 0, 0]),
                                    self.market, self.configs)
        self.assertAlmostEqual(result["gross_pnl_cny"], 120000.0, places=2)

    def test_roll_roles_are_old_and_target(self):
        template = get_template(self.configs["strategies"], "roll_IF_M1_M2")
        portfolio = build_portfolio(template, self.market, self.configs, scale=3)
        roles = dict((p["role"], p) for p in portfolio["positions"])
        self.assertIn("old_leg", roles)
        self.assertIn("target_leg", roles)
        self.assertLess(roles["old_leg"]["quantity"] * roles["target_leg"]["quantity"], 0)
        self.assertEqual(abs(roles["old_leg"]["quantity"]), 3)
        self.assertNotIn("realized_pnl", portfolio)

    def test_integer_sizing_never_exceeds_limit(self):
        scenarios = self.core[:120]
        report = size_strategy("calendar_IF_M1_M2_long", self.market, self.configs,
                               scenarios, 1000000.0, scenario_source="test")
        best = report["best"]
        self.assertIsNotNone(best)
        self.assertLessEqual(best["worst_loss_usd"], 1000000.0 + 1e-6)
        for pos in best["portfolio"]["positions"]:
            self.assertAlmostEqual(pos["quantity"], round(pos["quantity"]), places=9)
        for cand in report["tested_candidates"]:
            if cand["scale"] > 0:
                for pos in cand["portfolio"]["positions"]:
                    self.assertAlmostEqual(pos["quantity"], round(pos["quantity"]), places=9)
        if report["next_failure"]:
            self.assertGreater(report["next_failure"]["worst_loss_usd"], 1000000.0)

    def test_empty_portfolio_and_zero_loss(self):
        with self.assertRaises(UserError):
            build_custom_portfolio({"legs": []}, self.market, self.configs)
        zero = _curve(sid="test:zero")
        report = size_strategy("single_IF_M1_long", self.market, self.configs,
                               [zero], 1000000.0, scenario_source="test")
        self.assertEqual(report["status"], "not_binding")
        self.assertEqual(report["verified_scale_integer"], 0)
        self.assertIsNone(report["continuous_scale"])


if __name__ == "__main__":
    unittest.main()
