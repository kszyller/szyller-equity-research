"""Number formatting shared by every document."""


def _ok(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def money(x, dec=0):
    if not _ok(x): return "–"
    s = f"{abs(x):,.{dec}f}"
    return f"({s})" if x < 0 else s


def usd(x, dec=2):
    if not _ok(x): return "–"
    s = f"${abs(x):,.{dec}f}"
    return f"({s})" if x < 0 else s


def bn(x_mm, dec=1):
    return "–" if not _ok(x_mm) else f"${x_mm / 1000:,.{dec}f}bn"


def pct(x, dec=1):
    if not _ok(x): return "–"
    s = f"{abs(x) * 100:.{dec}f}%"
    return f"({s})" if x < 0 else s


def mult(x, dec=1):
    return "NM" if x == "NM" else ("–" if not _ok(x) else f"{x:.{dec}f}x")


def num(x, dec=2):
    return "–" if not _ok(x) else f"{x:,.{dec}f}"


def date(d):
    try:
        return d.strftime("%B %-d, %Y")
    except ValueError:
        return d.strftime("%B %#d, %Y")  # Windows
    except Exception:
        return str(d)


US_LONG_RUN_GROWTH = 0.04  # ~2% real + ~2% inflation: the long-run nominal growth of the U.S. economy


def price_implies(price, implied_g, implied_exit, base_g, base_exit):
    """Reverse DCF in plain English: what today's share price requires, against our base case.
    Returns (lead sentence, verdict) or (None, None) when the reverse DCF is not meaningful (e.g. negative cash flow)."""
    if not (_ok(price) and _ok(implied_exit) and implied_exit > 0):
        return None, None
    s = f"At {usd(price)}, investors are paying for {implied_exit:.1f}x EBITDA in year five on our forecasts"
    if _ok(base_exit) and base_exit > 0:
        s += f" (our base case assumes {base_exit:.1f}x)"
    if _ok(implied_g) and -0.05 < implied_g < 0.25:
        rel = ("faster than" if implied_g > US_LONG_RUN_GROWTH + 0.0025 else
               "slower than" if implied_g < US_LONG_RUN_GROWTH - 0.0025 else "in line with")
        s += (f", or free cash flow growing {implied_g:.1%} a year forever from next year, {rel} the ~4% long-run growth "
              "of the U.S. economy")
    s += "."
    verdict = None
    if _ok(base_exit) and base_exit > 0:
        r = implied_exit / base_exit
        verdict = ("The price asks for more than our base case delivers." if r > 1.08 else
                   "The price asks for less than our base case delivers, leaving room for upside if the forecast holds." if r < 0.92 else
                   "The price and our base case broadly agree.")
    return s, verdict
