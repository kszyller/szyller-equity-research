"""Runs szyller_research_record.py in N parallel processes over a ticker list (research data recording).
Usage: python szyller_research_parallel.py <record folder> <N> DATE ... TICKER ..."""
import re, subprocess, sys, time
from pathlib import Path

rec, n, rest = sys.argv[1], int(sys.argv[2]), sys.argv[3:]
days = [a for a in rest if re.fullmatch(r"\d{4}-\d{2}-\d{2}", a)]
ticks = [a for a in rest if a not in days]
here = Path(__file__).resolve().parent
procs = []
for i in range(n):
    part = ticks[i::n]
    if not part:
        continue
    log = open(here.parent / "cache" / "jobs" / f"_par_{int(time.time())}_{i}.log", "w", encoding="utf-8")
    procs.append((subprocess.Popen([sys.executable, "-u", str(here / "szyller_research_record.py"), rec, *days, *part],
                                   cwd=str(here), stdout=log, stderr=subprocess.STDOUT), log))
    time.sleep(20)
for p, log in procs:
    p.wait()
    log.close()
print("all done")
