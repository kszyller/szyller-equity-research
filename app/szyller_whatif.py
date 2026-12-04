"""What-if analysis: change the key assumptions of a finished model, recalculate it in Excel, read the results.
Works on a copy (..._WhatIf.xlsx), so the original model is never changed. All the maths stays in the Excel model."""
import shutil
from pathlib import Path

from openpyxl import load_workbook

from szyller_extract import read_model
from szyller_recalc import recalc

FC = ["I", "J", "K", "L", "M"]


def current_assumptions(model_path):
    """Active-case inputs as the sliders' starting values."""
    m = read_model(model_path)
    wb = load_workbook(model_path, data_only=True)
    A, I = wb["Assumptions"], wb["Inputs"]
    case = int(I["D15"].value or 2)
    start = 16 + 10 * (case - 1)
    return {"case": case, "growth": [A[f"{c}{start}"].value for c in FC], "gm": [A[f"{c}{start + 1}"].value for c in FC],
            "terminal": A[f"I{start + 4}"].value, "exit": A[f"I{start + 5}"].value, "wacc": m["wacc"]["wacc"],
            "pt": m["rec"]["pt"], "price": m["rec"]["price"], "rating": m["rec"]["rating"]}


def run_whatif(model_path, growth_shift=0.0, margin_shift=0.0, terminal=None, exit_mult=None, wacc_adj=0.0, log=None):
    model_path = Path(model_path)
    out = model_path.with_name(model_path.stem.replace("_Valuation_Model", "_WhatIf_Model") + model_path.suffix)
    shutil.copy(model_path, out)
    wb = load_workbook(out)
    A, I = wb["Assumptions"], wb["Inputs"]
    vals = load_workbook(model_path, data_only=True)  # current values (formulas such as terminal growth resolved)
    Av, Iv = vals["Assumptions"], vals["Inputs"]
    case = int(Iv["D15"].value or 2)
    start = 16 + 10 * (case - 1)
    for c in FC:
        A[f"{c}{start}"] = (Av[f"{c}{start}"].value or 0) + growth_shift
        A[f"{c}{start + 1}"] = (Av[f"{c}{start + 1}"].value or 0) + margin_shift
    A[f"I{start + 4}"] = terminal if terminal is not None else Av[f"I{start + 4}"].value
    if exit_mult is not None:
        A[f"I{start + 5}"] = exit_mult
    I["D95"] = wacc_adj
    A[f"C{start + 6}"] = (f"What-if: growth {growth_shift:+.1%}, gross margin {margin_shift:+.1%}, WACC {wacc_adj:+.2%}"
                          + (f", terminal growth {terminal:.2%}" if terminal is not None else "")
                          + (f", exit multiple {exit_mult:.1f}x" if exit_mult is not None else ""))
    wb.save(out)
    recalc(out, log)
    return out, read_model(out)
