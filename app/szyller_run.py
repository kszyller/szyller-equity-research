"""Command-line runner: type a ticker, get the model, report, deck and sources document."""
import os
import sys
from szyller_pipeline import run


def main():
    q = " ".join(sys.argv[1:]) or input("Enter a ticker or company name: ").strip()
    print()
    res = run(q, progress=lambda pct, text: print(f"  [{pct:3d}%] {text}"))
    print()
    if res["status"] == "done":
        s = res["summary"]
        print(f"RESULT: {s['rating']}  |  12-month target ${s['pt']:,.2f}  |  price ${s['price']:,.2f}  |  "
              f"expected total return {s['total_return']:.1%}  |  model checks: {s['checks']}")
        warns = [f for f in res["flags"] if f["severity"] in ("ERROR", "WARN")]
        if warns:
            print(f"\nData flags to review ({len(warns)}), also on the Data_Quality tab:")
            for f in warns:
                print(f"  - {f['severity']}: {f['message']}")
        print(f"\nFiles saved in: {res['folder']}")
        if sys.platform == "win32" and not os.environ.get("SZYLLER_NONINTERACTIVE"):
            os.startfile(res["folder"])
    elif res["status"] == "unsupported":
        print("NOT SUPPORTED YET:", res["message"])
    else:
        print("SOMETHING WENT WRONG:", res.get("message"))
        print("Claude can read the log file in:", res["folder"])


if __name__ == "__main__":
    main()
