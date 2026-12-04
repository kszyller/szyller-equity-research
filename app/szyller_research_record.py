"""Research data recorder (run on a machine with internet): fetches everything a point-in-time valuation needs, for
many companies and dates, and saves the replies (SZYLLER_RECORD folder) so the backtest can be re-run offline.
No Excel: each run stops right after the data is gathered and the model is filled.
Usage: python szyller_research_record.py <record folder> DATE [DATE ...] TICKER [TICKER ...]"""
import datetime as dt
import os
import re
import sys
import time

rec_dir = sys.argv[1]
os.environ["SZYLLER_RECORD"] = rec_dir

import szyller_backtest as B   # noqa: E402  (imports config, which installs the recorder)
import szyller_config as cfg   # noqa: E402
import szyller_pipeline as PL  # noqa: E402


class _Stop(Exception):
    pass


def _no_recalc(path, log=None):
    raise _Stop("recorded")


PL.recalc = _no_recalc
args = sys.argv[2:]
days = [B._trading_day(dt.date.fromisoformat(a)) for a in args if re.fullmatch(r"\d{4}-\d{2}-\d{2}", a)]
tickers = [a.upper() for a in args if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", a)]
root = cfg.ROOT / "cache" / "research_tmp"
settings = {"author": "Kacper Szyller", "purpose": "research", "fast": True}
t0 = time.time()
for day in days:
    end = min(day + dt.timedelta(days=365), dt.date.today() - dt.timedelta(days=1))
    try:
        B.total_return("SPY", day, end)
    except Exception as e:
        print("SPY", day, e)
    for i, t in enumerate(tickers, 1):
        status = "ok"
        try:
            with B.as_of(day):
                r = PL.run(t, settings=settings, valuation_date=day, output_root=root / day.isoformat())
            status = r.get("status") + " " + (r.get("message") or "")[:120]
        except _Stop:
            pass
        except Exception as e:
            status = f"error {e}"[:160]
        try:
            B.total_return(t, day, end)
        except Exception as e:
            status += f" | outcome error {e}"[:80]
        print(f"{day} [{i}/{len(tickers)}] {t}: {status}  ({time.time() - t0:.0f}s)", flush=True)
print("done")
