"""Step 1 test: ticker -> SEC + market data -> filled copy of the Szyller valuation model."""
import sys
import traceback
import datetime as dt
from szyller_config import load_keys, output_dir, output_name, get_logger, TEMPLATE_MODEL
from szyller_sec import SecClient, Facts, build_financials, latest_balance_sheet
from szyller_market import Fmp, treasury_10y, damodaran_erp
from szyller_excel import fill_model


def run(query: str):
    import logging
    keys = load_keys()
    boot = logging.getLogger("szyller.boot")
    sec = SecClient(keys.get("SEC_USER_AGENT", ""), boot)
    cik, ticker, title = sec.lookup(query)
    out = output_dir(ticker)
    log = get_logger(out / output_name(ticker, "Log", "txt"))
    sec.log = log
    log.info(f"Szyller Equity Research - Step 1 data pull for '{query}' on {dt.date.today()}")
    log.info(f"SEC match: {title} ({ticker}), CIK {cik}")
    F = Facts(sec.company_facts(cik), cik)

    fin = build_financials(F, log)
    log.info(f"Fiscal years found: {', '.join(fin['period_ends'])}")
    for w in fin["warnings"]:
        log.warning(w)
    fy0 = fin["period_ends"][-1]
    r0 = fin["rows"][fy0]
    log.info(f"FY ending {fy0}: revenue ${r0['revenue']:,.0f}mm, EBIT ${(r0['ebit'] or 0):,.0f}mm, net income ${(r0['net_income'] or 0):,.0f}mm")

    bs = latest_balance_sheet(F, fy0)
    log.info(f"Latest balance sheet {bs['date']}: cash ${bs['cash']:,.0f}mm, debt ${bs['debt']:,.0f}mm, "
             f"basic shares {bs['basic_shares'] or 0:,.1f}mm")

    fmp = Fmp(keys.get("FMP_API_KEY"), log)
    mkt = fmp.profile(ticker)
    if not mkt or mkt.get("price") is None:
        raise RuntimeError("FMP returned no price. Check the FMP key, or the free plan may not cover this ticker.")
    log.info(f"Market: price ${mkt['price']:.2f}, beta {mkt['beta']}, 52-week {mkt['low52']}-{mkt['high52']}")
    pt = fmp.price_target_consensus(ticker)
    log.info(f"Analyst targets: {pt['low']}-{pt['high']}" if pt else "Analyst targets: not available on this FMP plan")

    rf = treasury_10y(keys.get("FRED_API_KEY"), log)
    log.info(f"Risk-free rate: {rf['value']:.2%} on {rf['date']} (FRED DGS10)")
    erp = damodaran_erp(log)
    log.info(f"Equity risk premium: {erp['value']:.2%} ({erp['source']})")

    model_path = out / output_name(ticker, "Valuation_Model", "xlsx")
    fill_model(TEMPLATE_MODEL, model_path, {"cik": cik, "ticker": ticker, "title": title, "facts": F},
               fin, bs, mkt, rf, erp, pt, log)
    log.info(f"Saved: {model_path}")
    log.info("Open it in Excel. Historicals, Inputs and a baseline forecast are filled; peers and real "
             "assumptions come in the research step, so the Checks tab will flag missing peers for now.")
    return model_path


if __name__ == "__main__":
    q = " ".join(sys.argv[1:]) or input("Enter a ticker or company name: ")
    try:
        run(q)
        print("\nDONE. Your files are in the 'outputs' folder.")
    except Exception as e:
        print("\nSomething went wrong:", e)
        traceback.print_exc()
        try:
            import logging
            logging.getLogger("szyller").error("FAILED: %s\n%s", e, traceback.format_exc())
        except Exception:
            pass
