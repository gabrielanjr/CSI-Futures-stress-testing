"""Valuation primitives: ACT/365, basis, borrow, interpolation, dividends.

Sign conventions used everywhere in this project
------------------------------------------------
* ``a = (F / S - 1) / tau`` is the annualised relative basis.
* ``b = -a`` is the implied Borrow input.  Positive b means futures discount.
* ``F_model = S * (1 - b * tau)``.
* A "basis level/term" shock is quoted in annualised percentage points and is
  positive when futures strengthen.  It therefore DECREASES b.
* Direct-futures point shocks are index points added to the baseline contract.
* A dividend bucket is a point amount with ex-date in a contract's interval.
  Contract j carries the cumulative buckets 0..j.  Moving points from bucket i
  to a later bucket j raises contract i's futures price and leaves contract j
  and later contracts unchanged.
"""
import datetime as _dt
import math

from .utils import UserError, parse_date

INDEX_ORDER = ("IH", "IF", "IC", "IM")
TENOR_ORDER = ("M1", "M2", "Q1", "Q2")
INDEX_NAMES = {
    "IH": "SSE 50",
    "IF": "CSI 300",
    "IC": "CSI 500",
    "IM": "CSI 1000",
}
DEFAULT_MULTIPLIERS = {"IH": 300.0, "IF": 300.0, "IC": 200.0, "IM": 200.0}
ACT_365 = 365.0
BP = 0.0001


class PricingError(UserError):
    pass


def tau_years(valuation_date, expiry_date):
    """ACT/365 calendar-day year fraction; rejects expired contracts."""
    vd = parse_date(valuation_date, "valuation_date")
    ed = parse_date(expiry_date, "expiry_date")
    days = (ed - vd).days
    if days <= 0:
        raise PricingError(
            "Contract expiry %s is not after valuation date %s (%d calendar days)."
            % (ed.isoformat(), vd.isoformat(), days)
        )
    return days / ACT_365


def dte_days(valuation_date, expiry_date):
    vd = parse_date(valuation_date, "valuation_date")
    ed = parse_date(expiry_date, "expiry_date")
    days = (ed - vd).days
    if days <= 0:
        raise PricingError(
            "Contract expiry %s is not after valuation date %s (%d calendar days)."
            % (ed.isoformat(), vd.isoformat(), days)
        )
    return days


def model_futures(spot, borrow_decimal, tau):
    """Simplified model F = S * (1 - b * tau)."""
    price = float(spot) * (1.0 - float(borrow_decimal) * float(tau))
    if not math.isfinite(price) or price <= 0.0:
        raise PricingError(
            "Non-positive model futures price %.6f for spot %.6f, borrow %.6f, tau %.6f."
            % (price, float(spot), float(borrow_decimal), float(tau))
        )
    return price


def implied_borrow(spot, futures_price, tau):
    if float(spot) <= 0.0:
        raise PricingError("Spot must be positive to imply Borrow.")
    if float(futures_price) <= 0.0:
        raise PricingError("Futures price must be positive to imply Borrow.")
    if float(tau) <= 0.0:
        raise PricingError("tau must be positive to imply Borrow.")
    return (1.0 - float(futures_price) / float(spot)) / float(tau)


def annual_basis_decimal(spot, futures_price, tau):
    return (float(futures_price) / float(spot) - 1.0) / float(tau)


def bridge_futures(base_market_price, base_model_price, stressed_model_price):
    """Market-anchored bridge; zero model change returns the market price."""
    price = float(base_market_price) + float(stressed_model_price) - float(base_model_price)
    if not math.isfinite(price) or price <= 0.0:
        raise PricingError(
            "Bridge produced non-positive futures price %.6f "
            "(market %.6f, base model %.6f, stressed model %.6f)."
            % (price, float(base_market_price), float(base_model_price),
               float(stressed_model_price))
        )
    return price


def apply_basis_shock(borrow_base_decimal, basis_level_pct, term_pct, cross=1.0):
    """Convert futures-strength shocks in annual pp to a stressed Borrow.

    Positive basis/term shock = futures stronger = lower Borrow.
    """
    return (float(borrow_base_decimal)
            - float(basis_level_pct) / 100.0
            - float(term_pct) * float(cross) / 100.0)


def spot_bp_to_price(spot, basis_bp):
    """A basis move quoted as bp of spot; 100 bp = 1% of spot."""
    return float(spot) * float(basis_bp) * BP


def cumulative_buckets(buckets):
    total = 0.0
    out = []
    for value in buckets:
        total += float(value)
        out.append(total)
    return out


def migrate_dividend_buckets(buckets, source_index, target_index, points):
    """Move dividend points between maturity buckets without double counting.

    The total dividend amount is conserved.  Source insufficiency is an error,
    never a negative dividend bucket.
    """
    values = [float(x) for x in buckets]
    if len(values) != 4:
        raise PricingError("Expected four dividend buckets, got %d." % len(values))
    src = int(source_index)
    dst = int(target_index)
    amount = float(points)
    if not (0 <= src < len(values) and 0 <= dst < len(values)):
        raise PricingError("Dividend bucket index out of range.")
    if amount < 0.0:
        raise PricingError("Dividend migration points cannot be negative.")
    if src == dst or amount == 0.0:
        return values
    if values[src] + 1e-12 < amount:
        raise PricingError(
            "Dividend migration requests %.6f points from bucket %d, but only "
            "%.6f points are available."
            % (amount, src + 1, values[src])
        )
    new_values = list(values)
    new_values[src] -= amount
    new_values[dst] += amount
    if abs(sum(new_values) - sum(values)) > 1e-8:
        raise PricingError("Dividend migration is not total-conserving.")
    return new_values


def interpolate_curve(x, xs, ys, mode="none"):
    """Linear interpolation with explicit out-of-range policy.

    mode: ``none`` (return missing), ``flat`` (hold endpoint), ``nearest``
    (nearest endpoint), ``linear`` (linear extrapolation, flagged).
    Returns a dict with value, extrapolated, left, right and mode.
    """
    if isinstance(ys, dict):
        try:
            values = [ys[float(v)] for v in xs]
        except KeyError:
            values = [ys[v] for v in xs]
    else:
        values = list(ys)
    if len(xs) != len(values) or not xs:
        raise PricingError("Interpolation nodes and values must be non-empty and aligned.")
    pairs = sorted(zip([float(v) for v in xs], [float(v) for v in values]))
    x = float(x)
    if x < pairs[0][0]:
        if mode == "none":
            return {"value": None, "extrapolated": True, "left": None,
                    "right": pairs[0][0], "mode": mode}
        if mode in ("flat", "nearest"):
            return {"value": pairs[0][1], "extrapolated": True, "left": pairs[0][0],
                    "right": pairs[0][0], "mode": mode}
        if mode == "linear" and len(pairs) >= 2:
            x0, y0 = pairs[0]
            x1, y1 = pairs[1]
            slope = (y1 - y0) / (x1 - x0)
            return {"value": y0 + slope * (x - x0), "extrapolated": True,
                    "left": x0, "right": x1, "mode": mode}
        raise PricingError("Unknown interpolation mode %r." % mode)
    if x > pairs[-1][0]:
        if mode == "none":
            return {"value": None, "extrapolated": True,
                    "left": pairs[-1][0], "right": None, "mode": mode}
        if mode in ("flat", "nearest"):
            return {"value": pairs[-1][1], "extrapolated": True,
                    "left": pairs[-1][0], "right": pairs[-1][0], "mode": mode}
        if mode == "linear" and len(pairs) >= 2:
            x0, y0 = pairs[-2]
            x1, y1 = pairs[-1]
            slope = (y1 - y0) / (x1 - x0)
            return {"value": y1 + slope * (x - x1), "extrapolated": True,
                    "left": x0, "right": x1, "mode": mode}
        raise PricingError("Unknown interpolation mode %r." % mode)
    for i in range(len(pairs)):
        x_i, y_i = pairs[i]
        if abs(x - x_i) <= 1e-12:
            return {"value": y_i, "extrapolated": False, "left": x_i,
                    "right": x_i, "mode": mode}
        if i + 1 < len(pairs) and x_i < x < pairs[i + 1][0]:
            x_j, y_j = pairs[i + 1]
            weight = (x - x_i) / (x_j - x_i)
            value = y_i + weight * (y_j - y_i)
            return {"value": value, "extrapolated": False, "left": x_i,
                    "right": x_j, "mode": mode}
    raise PricingError("Interpolation failed for x=%r." % x)


def pct_point(value):
    return float(value) / 100.0


def bp_to_decimal(value):
    return float(value) / 10000.0


def decimal_to_bp(value):
    return float(value) * 10000.0


def offset_bucket_curve(buckets, percentages=None, absolute_points=None):
    """Apply either percentage changes or absolute point changes to buckets."""
    out = [float(x) for x in buckets]
    if percentages:
        out = [v * (1.0 + float(p) / 100.0) for v, p in zip(out, percentages)]
    if absolute_points:
        out = [v + float(p) for v, p in zip(out, absolute_points)]
    return out


def date_from_iso(value):
    return parse_date(value)


def days_between(start, end):
    return (parse_date(end) - parse_date(start)).days


def describe_tenor_days(expiry_dates, valuation_date):
    out = {}
    for tenor in TENOR_ORDER:
        out[tenor] = dte_days(valuation_date, expiry_dates[tenor])
    return out
