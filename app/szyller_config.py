"""Szyller Equity Research - settings, paths and logging."""
import datetime as dt
import logging
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent          # the "Szyller Equity Research" folder
TEMPLATES = ROOT / "templates"
OUTPUTS = ROOT / "outputs"
KEYS_FILE = ROOT / "Szyller_API_Keys.env"
AUTHOR_PREFIX = "Szyller"

TEMPLATE_MODEL = TEMPLATES / "Szyller_Valuation_Model_Template.xlsx"
TEMPLATE_REPORT = TEMPLATES / "Szyller_Equity_Research_Report_Template.docx"
TEMPLATE_DECK = TEMPLATES / "Szyller_Stock_Pitch_Template.pptx"          # firm style: forest green and gold
TEMPLATE_DECK_WBI = TEMPLATES / "Szyller_Stock_Pitch_Template_WBI.pptx"  # original WBI navy and blue
TEMPLATE_SOURCES = TEMPLATES / "Szyller_Sources_and_Methodology_Template.docx"


def load_keys() -> dict:
    """Read KEY=value lines from the private keys file. Never logs the values."""
    keys = {}
    if not KEYS_FILE.exists():
        raise FileNotFoundError(f"Keys file not found: {KEYS_FILE}")
    for line in KEYS_FILE.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        keys[k.strip()] = v.strip().strip('"').strip("'")
    return keys


def output_dir(ticker: str) -> Path:
    d = OUTPUTS / f"{AUTHOR_PREFIX}_{ticker.upper()}_{dt.date.today().isoformat()}"
    d.mkdir(parents=True, exist_ok=True)
    return d


def output_name(ticker: str, kind: str, ext: str) -> str:
    return f"{AUTHOR_PREFIX}_{ticker.upper()}_{kind}_{dt.date.today().isoformat()}.{ext}"


def reset_logger():
    """Close the previous run's log file (Windows keeps open files locked)."""
    log = logging.getLogger("szyller")
    for h in list(log.handlers):
        try:
            h.close()
        finally:
            log.removeHandler(h)


def get_logger(log_path: Path) -> logging.Logger:
    log = logging.getLogger("szyller")
    log.setLevel(logging.INFO)
    reset_logger()
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(logging.Formatter("%(asctime)s  %(levelname)-7s %(message)s", "%H:%M:%S"))
    sh = logging.StreamHandler()
    sh.setFormatter(logging.Formatter("%(message)s"))
    log.addHandler(fh)
    log.addHandler(sh)
    return log


# research runs: record or replay every network reply (see szyller_record.py); does nothing unless the variable is set
import szyller_record as _rec  # noqa: E402
_rec.install_from_env()
