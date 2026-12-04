"""PI Web API -> pandas -> Excel report.

Two modes:
  --mock   (default if no --url) uses SIMULATED data. No PI server needed.
  --url    talks to a real PI Web API server (see README: untested against a live server).

Examples:
    python pi_demo.py --mock -o pi_report.xlsx
    python pi_demo.py --url https://myserver/piwebapi --point "\\\\MYPIAF\\Reactor1.Temperature" --start "*-7d"
"""
import argparse
import os
import sys

import numpy as np
import pandas as pd


def mock_recorded(tag: str, days: int = 7) -> pd.DataFrame:
    """Simulated data shaped like the PI Web API 'recorded' response Items."""
    rng = np.random.default_rng(7)
    ts = pd.date_range("2025-01-01", periods=days * 24 * 6, freq="10min", tz="UTC")
    hrs = ts.hour + ts.minute / 60
    v = 85 + 4 * np.sin(2 * np.pi * hrs / 24) + rng.normal(0, 0.6, len(ts))
    return pd.DataFrame({"Timestamp": ts, "Value": v, "Good": True})


def live_recorded(url: str, point: str, start: str, end: str, max_count: int) -> pd.DataFrame:
    import requests

    s = requests.Session()
    user, pwd = os.environ.get("PI_USER"), os.environ.get("PI_PASSWORD")
    if user:
        s.auth = (user, pwd)  # basic auth; for Kerberos use requests-kerberos instead
    # 1) resolve the point path to a WebId
    r = s.get(f"{url}/points", params={"path": point}, timeout=30)
    r.raise_for_status()
    web_id = r.json()["WebId"]
    # 2) read recorded values
    r = s.get(
        f"{url}/streams/{web_id}/recorded",
        params={"startTime": start, "endTime": end, "maxCount": max_count},
        timeout=60,
    )
    r.raise_for_status()
    items = r.json()["Items"]
    df = pd.DataFrame(items)[["Timestamp", "Value", "Good"]]
    df["Timestamp"] = pd.to_datetime(df["Timestamp"])
    # digital states come back as dicts; keep numeric values only
    df["Value"] = pd.to_numeric(df["Value"], errors="coerce")
    return df


def report(df: pd.DataFrame, tag: str, out: str) -> None:
    good = df[df["Good"] & df["Value"].notna()].copy()
    good["Date"] = good["Timestamp"].dt.date
    daily = good.groupby("Date")["Value"].agg(Min="min", Max="max", Mean="mean", Count="count").round(2).reset_index()
    info = pd.DataFrame({"Item": ["Tag", "Points", "Good points", "Source"],
                         "Value": [tag, len(df), len(good), "SIMULATED" if report.mock else "PI Web API"]})
    with pd.ExcelWriter(out, engine="openpyxl") as xl:
        info.to_excel(xl, sheet_name="Info", index=False)
        daily.to_excel(xl, sheet_name="Daily", index=False)
        df.assign(Timestamp=df["Timestamp"].dt.tz_localize(None)).to_excel(xl, sheet_name="Raw", index=False)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--url", help="PI Web API base URL, e.g. https://server/piwebapi")
    ap.add_argument("--point", default="\\\\SERVER\\Reactor1.Temperature")
    ap.add_argument("--start", default="*-7d")
    ap.add_argument("--end", default="*")
    ap.add_argument("--max-count", type=int, default=10000)
    ap.add_argument("--mock", action="store_true")
    ap.add_argument("-o", "--output", default="pi_report.xlsx")
    a = ap.parse_args()

    report.mock = a.mock or not a.url
    if report.mock:
        print("Using SIMULATED data (no PI server).")
        df = mock_recorded(a.point)
    else:
        df = live_recorded(a.url.rstrip("/"), a.point, a.start, a.end, a.max_count)
    report(df, a.point, a.output)
    print(f"Wrote {a.output} ({len(df)} points)")


if __name__ == "__main__":
    sys.exit(main())
