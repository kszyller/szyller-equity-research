"""Overnight worker: runs jobs that Claude queues in cache/jobs/ (only scripts inside this app folder).
Started by Szyller_Overnight_Worker.bat. Stop it by closing the window or creating cache/jobs/STOP."""
import datetime as dt, json, subprocess, sys, time, traceback
from pathlib import Path

APP = Path(__file__).resolve().parent
JOBS = APP.parent / "cache" / "jobs"
JOBS.mkdir(parents=True, exist_ok=True)


def beat(state):
    (JOBS / "_heartbeat.json").write_text(json.dumps({"time": dt.datetime.now().isoformat(timespec="seconds"), "state": state}))


def run(job_file: Path):
    job = json.loads(job_file.read_text())
    script = (APP / job["script"]).resolve()
    if script.parent != APP or not script.name.endswith(".py") or not script.exists():
        raise ValueError(f"not an app script: {job['script']}")
    running = job_file.with_suffix(".running")
    job_file.rename(running)
    log = job_file.with_suffix(".log")
    t0 = time.time()
    with open(log, "w", encoding="utf-8", errors="replace") as fh:
        p = subprocess.Popen([sys.executable, "-u", str(script), *map(str, job.get("args", []))], cwd=str(APP),
                             stdout=fh, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                             env={**__import__("os").environ, "PYTHONIOENCODING": "utf-8", "SZYLLER_NONINTERACTIVE": "1"})
        limit = float(job.get("timeout_min", 240)) * 60
        while p.poll() is None:
            beat(f"running {job_file.stem}")
            if time.time() - t0 > limit:
                p.kill(); fh.write("\n[worker] timed out\n")
            time.sleep(10)
    job_file.with_suffix(".done").write_text(json.dumps({"rc": p.returncode, "seconds": round(time.time() - t0)}))
    running.unlink(missing_ok=True)


print("Szyller overnight worker is running. Leave this window open; close it to stop.")
while not (JOBS / "STOP").exists():
    beat("idle")
    todo = sorted(JOBS.glob("*.job.json"))
    for f in todo[:1]:
        print(dt.datetime.now().strftime("%H:%M"), "running", f.stem)
        try:
            run(f)
        except Exception:
            (f.with_suffix(".done")).write_text(json.dumps({"rc": -1, "error": traceback.format_exc()}))
            try: f.rename(f.with_suffix(".failed"))
            except Exception: pass
        print(dt.datetime.now().strftime("%H:%M"), "finished", f.stem)
    time.sleep(15)
print("Stopped.")
