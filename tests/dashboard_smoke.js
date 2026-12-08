/* Dashboard model smoke tests. Run: node tests/dashboard_smoke.js */
"use strict";
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");

const root = path.resolve(__dirname, "..");
const html = fs.readFileSync(path.join(root, "dashboard", "index.html"), "utf8");
const match = html.match(/\/\* CORE_START \*\/([\s\S]*?)\/\* CORE_END \*\//);
if (!match) throw new Error("CORE_START/CORE_END block not found in dashboard/index.html");

const sandbox = { window: {}, console: console };
vm.createContext(sandbox);
vm.runInContext(match[1], sandbox, { filename: "dashboard-core.js" });
const C = sandbox.window.StressCore;
if (!C) throw new Error("StressCore not exported");

let passed = 0;
function test(name, fn) {
  try {
    fn();
    passed++;
    console.log("ok " + name);
  } catch (err) {
    console.error("FAIL " + name + ": " + err.message);
    process.exitCode = 1;
  }
}
function close(a, b, tol, msg) {
  const t = tol === undefined ? 1e-6 : tol;
  assert.ok(Math.abs(a - b) <= t, (msg || "values differ") + " expected=" + b + " actual=" + a);
}
function qty() {
  return [[0, 0, 0, 0], [0, 0, 0, 0], [0, 0, 0, 0], [0, 0, 0, 0]];
}

const market = C.defaultMarket();

test("scenario counts are exact", () => {
  assert.strictEqual(C.makeScenarios("relative", market, 1).length, 561);
  assert.strictEqual(C.makeScenarios("absolute", market, 1).length, 781);
  assert.strictEqual(C.makeScenarios("basis", market, 1).length, 451);
});

test("zero shock has exactly zero P&L", () => {
  const q = qty();
  q[1][0] = 3;
  q[2][3] = -2;
  const r = C.evaluate(market, q, C.zeroScenario(market));
  close(r.pnlUsd, 0, 1e-9, "zero P&L");
  close(r.spotPnlUsd, 0, 1e-9);
  close(r.borrowPnlUsd, 0, 1e-9);
  close(r.interPnlUsd, 0, 1e-9);
  close(r.stressLoss, 0, 1e-12);
});

test("absolute +50 bp IF M1 matches BPV sign and magnitude", () => {
  const q = qty();
  q[1][0] = 1;
  const sc = C.manualScenario(market, [0, 0, 0, 0], [0, 50, 0, 0]);
  const r = C.evaluate(market, q, sc);
  const row = r.rows[1 * 4 + 0];
  const tau = 14 / 365;
  const f0 = 3800 * (1 - 0.047999 * tau);
  const f1 = 3800 * (1 - (0.047999 + 0.005) * tau);
  const expected = 300 * (f1 - f0) / 6.7;
  close(row.pnl, expected, 1e-9);
  assert.ok(row.pnl < 0, "Borrow up must lose for a long future");
  const bpv = -300 * f0 / 6.7 / 10000 * tau;
  close(row.bpv, bpv, 1e-12);
  close(row.approx, bpv * 50, 1e-9);
  assert.ok(row.approx < 0);
  assert.ok(Math.abs(row.pnl) > Math.abs(row.approx) * 0.95);
});

test("relative Borrow −10% is positive for a long future", () => {
  const q = qty();
  q[1][0] = 1;
  const sc = C.makeScenarios("relative", market, 1).filter(s =>
    s.spotKey === "neutral" && s.shockKey === "rel_m10" && s.crossKey === "same")[0];
  assert.ok(sc, "relative scenario found");
  const r = C.evaluate(market, q, sc);
  const row = r.rows[1 * 4 + 0];
  close(row.dbBp, -0.047999 * 10000 * 0.10, 1e-9);
  assert.ok(row.pnl > 0, "Borrow down must gain for a long future");
});

test("basis q=+100 spot bp converts via −q/tau", () => {
  const q = qty();
  q[1][0] = 1;
  const sc = C.makeScenarios("basis", market, 1).filter(s =>
    s.spotKey === "neutral" && s.shockKey === "q_p100" && s.crossKey === "same")[0];
  assert.ok(sc, "basis scenario found");
  const r = C.evaluate(market, q, sc);
  const row = r.rows[1 * 4 + 0];
  const tau = 14 / 365;
  close(row.dbBp, -100 / tau, 1e-9);
  assert.ok(row.pnl > 0, "Positive basis q must strengthen futures");
});

test("spot +10% is relative and uses model 1−bτ", () => {
  const q = qty();
  q[1][0] = 1;
  const sc = C.manualScenario(market, [0, 10, 0, 0], [0, 0, 0, 0]);
  const r = C.evaluate(market, q, sc);
  const row = r.rows[1 * 4 + 0];
  const tau = 14 / 365;
  const expected = 300 * 3800 * 0.10 * (1 - 0.047999 * tau) / 6.7;
  close(row.spotPnl, expected, 1e-9);
  close(row.pnl, expected, 1e-9);
});

test("spot + borrow + interaction reconciles to full revaluation", () => {
  const q = qty();
  q[0][0] = 2;
  q[1][1] = -3;
  q[3][2] = 5;
  const sc = C.manualScenario(market, [-7, -5, 4, 8], [30, 50, 20, 10]);
  const r = C.evaluate(market, q, sc);
  close(r.pnlUsd, r.spotPnlUsd + r.borrowPnlUsd + r.interPnlUsd, 1e-8);
  close(r.residualUsd, 0, 1e-8);
});

test("ranking puts the lowest P&L first and tie-breaks by id", () => {
  const q = qty();
  q[1][0] = 10;
  const scs = C.makeScenarios("absolute", market, 1);
  const evals = scs.map(sc => ({ scenario: sc, result: C.evaluate(market, q, sc) }));
  const top = C.rank(evals, 5);
  assert.strictEqual(top.length, 5);
  for (let i = 1; i < top.length; i++) {
    assert.ok(top[i - 1].result.pnlUsd <= top[i].result.pnlUsd);
  }
  const worst = evals.reduce((a, b) => a.result.pnlUsd <= b.result.pnlUsd ? a : b);
  assert.strictEqual(top[0].scenario.id, worst.scenario.id);
});

test("scenario ids are unique", () => {
  ["relative", "absolute", "basis"].forEach(mode => {
    const ids = C.makeScenarios(mode, market, 1).map(s => s.id);
    assert.strictEqual(new Set(ids).size, ids.length, mode + " duplicate id");
  });
});

test("severity scales spot and Borrow shocks linearly", () => {
  const sc1 = C.manualScenario(market, [10, 10, 10, 10], [50, 50, 50, 50]);
  const q = qty();
  q[1][0] = 1;
  const r1 = C.evaluate(market, q, sc1);
  const sc2 = C.manualScenario(market, [5, 5, 5, 5], [25, 25, 25, 25]);
  const r2 = C.evaluate(market, q, sc2);
  close(r2.pnlUsd, r1.pnlUsd / 2, 1.0);
});

console.log("\n" + passed + " dashboard tests passed");
