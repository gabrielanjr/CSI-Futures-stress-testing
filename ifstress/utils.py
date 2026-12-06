"""Shared helpers.  Standard library only; Python 3.6 compatible."""
import csv
import datetime as _dt
import hashlib
import json
import math
import os
import tempfile


class UserError(Exception):
    """A user-facing input/configuration error."""


def project_root():
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def ensure_dir(path):
    if path and not os.path.isdir(path):
        os.makedirs(path)
    return path


def read_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def write_json(path, obj, indent=2):
    ensure_dir(os.path.dirname(os.path.abspath(path)))
    text = json.dumps(obj, ensure_ascii=False, indent=indent, sort_keys=False)
    _atomic_write(path, text, "utf-8")
    return path


def _atomic_write(path, text, encoding):
    directory = os.path.dirname(os.path.abspath(path))
    ensure_dir(directory)
    fd, tmp = tempfile.mkstemp(prefix=".tmp_", dir=directory, text=True)
    try:
        with os.fdopen(fd, "w", encoding=encoding, newline="") as fh:
            fh.write(text)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def write_text(path, text, encoding="utf-8"):
    ensure_dir(os.path.dirname(os.path.abspath(path)))
    _atomic_write(path, text, encoding)
    return path


def write_csv(path, fieldnames, rows):
    """Write Excel-friendly UTF-8 CSV (BOM included)."""
    ensure_dir(os.path.dirname(os.path.abspath(path)))
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow({k: _csv_value(row.get(k, "")) for k in fieldnames})
    return path


def read_csv(path):
    with open(path, "r", encoding="utf-8-sig", newline="") as fh:
        return list(csv.DictReader(fh))


def _csv_value(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return ""
        return "{:.10g}".format(value)
    return value


def parse_date(value, field="date"):
    if isinstance(value, _dt.date) and not isinstance(value, _dt.datetime):
        return value
    if isinstance(value, _dt.datetime):
        return value.date()
    if value is None or str(value).strip() == "":
        raise UserError("Missing %s; expected YYYY-MM-DD." % field)
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y%m%d"):
        try:
            return _dt.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise UserError("Invalid %s %r; expected YYYY-MM-DD." % (field, value))


def parse_datetime(value, field="datetime"):
    if isinstance(value, _dt.datetime):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%dT%H:%M:%S%z", "%Y-%m-%dT%H:%M:%S",
                "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            parsed = _dt.datetime.strptime(text, fmt)
            return parsed
        except ValueError:
            pass
    raise UserError("Invalid %s %r; expected ISO-8601." % (field, value))


def fmt_date(value):
    if value is None:
        return ""
    if isinstance(value, _dt.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    return value.strftime("%Y-%m-%d")


def iso_now():
    return _dt.datetime.now().astimezone().replace(microsecond=0).isoformat()


def sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        while True:
            block = fh.read(1024 * 1024)
            if not block:
                break
            digest.update(block)
    return digest.hexdigest()


def sha256_json(obj):
    payload = json.dumps(obj, ensure_ascii=False, sort_keys=True,
                         separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def deep_merge(base, override):
    """Return a merged copy; dictionaries merge recursively, lists replace."""
    if not isinstance(base, dict):
        return json.loads(json.dumps(override, ensure_ascii=False))
    result = json.loads(json.dumps(base, ensure_ascii=False))
    if not override:
        return result
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = deep_merge(result[key], value)
        else:
            result[key] = json.loads(json.dumps(value, ensure_ascii=False))
    return result


def safe_div(numerator, denominator, default=None):
    if denominator in (0, 0.0, None):
        return default
    return float(numerator) / float(denominator)


def round_half_up(value):
    return int(math.floor(float(value) + 0.5))


def floor_int(value):
    return int(math.floor(float(value) + 1e-12))


def ceil_int(value):
    return int(math.ceil(float(value) - 1e-12))


def fmt_num(value, decimals=2, blank_zero=False):
    if value is None:
        return "n/a"
    try:
        value = float(value)
    except (TypeError, ValueError):
        return str(value)
    if blank_zero and abs(value) < 0.5 * 10 ** (-decimals):
        return "0"
    return ("{:,.%df}" % decimals).format(value)


def fmt_money(value, currency="USD", decimals=0, blank_zero=False):
    if value is None:
        return "n/a"
    return "%s %s" % (currency, fmt_num(value, decimals, blank_zero))


def fmt_usd(value, decimals=0):
    return fmt_money(value, "USD", decimals)


def fmt_cny(value, decimals=0):
    return fmt_money(value, "CNY", decimals)


def fmt_pct(value, decimals=2):
    """Format a decimal fraction as a percentage."""
    if value is None:
        return "n/a"
    return ("{:,.%df}%%" % decimals).format(100.0 * float(value))


def fmt_pct_point(value, decimals=2):
    """Format a value already expressed in percentage points."""
    if value is None:
        return "n/a"
    return ("{:,.%df} pp" % decimals).format(float(value))


def fmt_bp(value, decimals=1):
    if value is None:
        return "n/a"
    return ("{:,.%df} bp" % decimals).format(float(value))


def clamp(value, low, high):
    return max(low, min(high, value))


def unique_preserve(items):
    seen = set()
    out = []
    for item in items:
        if item not in seen:
            seen.add(item)
            out.append(item)
    return out


def make_run_id(prefix="run"):
    stamp = _dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    return "%s_%s" % (prefix, stamp)
