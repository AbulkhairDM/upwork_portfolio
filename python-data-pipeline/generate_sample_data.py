"""Generate SIMULATED process-style sensor data (not from any real plant)."""
import argparse
import numpy as np
import pandas as pd

TAGS = {  # tag: (unit, base, daily swing, noise)
    "Reactor1.Temperature": ("degC", 85.0, 4.0, 0.6),
    "Reactor1.Pressure": ("bar", 12.0, 0.8, 0.15),
    "Pump3.FlowRate": ("m3/h", 140.0, 15.0, 3.0),
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="sample_data/process_data.csv")
    ap.add_argument("--days", type=int, default=7)
    ap.add_argument("--seed", type=int, default=42)
    a = ap.parse_args()
    rng = np.random.default_rng(a.seed)
    ts = pd.date_range("2025-01-01", periods=a.days * 24 * 6, freq="10min")  # 10-min data
    frames = []
    for tag, (unit, base, swing, noise) in TAGS.items():
        hours = ts.hour + ts.minute / 60
        v = base + swing * np.sin(2 * np.pi * hours / 24) + rng.normal(0, noise, len(ts))
        df = pd.DataFrame({"Timestamp": ts, "Tag": tag, "Value": v.round(3), "Unit": unit, "Quality": "Good"})
        n = len(df)
        df.loc[rng.choice(n, 6, replace=False), "Value"] = np.nan                      # missing values
        spikes = rng.choice(n, 4, replace=False)
        df.loc[spikes, "Value"] = (base * rng.choice([0.2, 3.0], 4)).round(3)           # sensor spikes
        df.loc[rng.choice(n, 8, replace=False), "Quality"] = "Bad"                      # bad quality flags
        frames.append(df)
    out = pd.concat(frames).sort_values(["Tag", "Timestamp"])
    out.to_csv(a.out, index=False)
    print(f"Wrote {len(out)} rows to {a.out}")


if __name__ == "__main__":
    main()
