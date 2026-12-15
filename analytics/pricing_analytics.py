"""Local pricing analytics for the NPD price snapshot data.

Pure pandas functions over the two CSV schemas in ``sample_data/`` so the
same business logic that runs in Apps Script can be exercised and tested
offline, deterministically, without live spreadsheet access.

- ``npd_daily``   : wide per-SKU/per-channel price matrix (Channel, SKU, ... , <dates>)
- ``tracking``    : product registry with Target SRP and latest channel prices
"""
from __future__ import annotations

import numpy as np
import pandas as pd

CHANNELS = ["Online Shopee", "Watsons", "Guardian", "Sociolla"]

ANOMALY_RULES = {
    "low_price_threshold": 30000,
    "shopee_min_benchmark": 75000,
    "extreme_low_pct": -0.7,
    "missing_zero_multiplier": 10,
}


def load_npd_daily(path) -> pd.DataFrame:
    df = pd.read_csv(path)
    meta = ["Channel", "SKU", "NPD Name", "Segment", "Isi (Ml/G)", "status_sku"]
    dates = [c for c in df.columns if c not in meta]
    out = df.melt(id_vars=meta, value_vars=dates, var_name="date", value_name="price")
    out["date"] = pd.to_datetime(out["date"], errors="coerce")
    out["price"] = pd.to_numeric(out["price"], errors="coerce")
    return out.dropna(subset=["date"])


def load_tracking(path) -> pd.DataFrame:
    df = pd.read_csv(path)
    for c in df.columns:
        if "Price" in c or "SRP" in c:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def latest_prices(npd_long: pd.DataFrame) -> pd.DataFrame:
    """Latest snapshot observation per Channel+SKU (zeros kept so they surface as anomalies)."""
    last = npd_long.sort_values("date").groupby(["Channel", "SKU"], as_index=False).tail(1)
    return last[["Channel", "SKU", "date", "price"]].reset_index(drop=True)


def price_gap_vs_shopee(latest: pd.DataFrame) -> pd.DataFrame:
    """Gap of each offline channel vs Shopee per SKU: absolute and percent."""
    shopee = latest[latest["Channel"] == "Online Shopee"][["SKU", "price"]].rename(columns={"price": "shopee_price"})
    offline = latest[latest["Channel"] != "Online Shopee"]
    out = offline.merge(shopee, on="SKU", how="left")
    out["gap"] = out["price"] - out["shopee_price"]
    out["gap_pct"] = out["gap"] / out["shopee_price"]
    return out


def srp_compliance(tracking: pd.DataFrame) -> pd.DataFrame:
    """Latest channel price vs Target SRP per SKU. status: below/within/above (±2%)."""
    rows = []
    for _, r in tracking.iterrows():
        srp = r["Target SRP"]
        for ch in ["Shopee", "Watsons", "Guardian", "Sociolla"]:
            price = r.get(f"{ch} Price")
            if pd.notna(srp) and pd.notna(price) and srp > 0:
                dev = (price - srp) / srp
                status = "within" if abs(dev) <= 0.02 else ("below" if dev < 0 else "above")
                rows.append({"SKU": r["SKU"], "Product": r["Product Name"], "channel": ch,
                             "price": price, "target_srp": srp, "deviation_pct": dev, "status": status})
    return pd.DataFrame(rows)


def price_anomalies(gaps: pd.DataFrame) -> pd.DataFrame:
    """Business rules mirrored from NPD Snapshot Daily.js: extreme-low gap,
    zero/non-numeric channel price, missing Shopee benchmark."""
    r = ANOMALY_RULES
    def reason(row):
        if pd.isna(row["shopee_price"]) or row["shopee_price"] <= 0:
            return "missing Shopee benchmark"
        if pd.isna(row["price"]) or row["price"] == 0:
            return "channel price 0 / missing"
        if row["gap_pct"] <= r["extreme_low_pct"]:
            return "extreme low vs Shopee"
        if row["price"] < r["low_price_threshold"] and row["shopee_price"] >= r["shopee_min_benchmark"]:
            return "potential missing zero"
        return ""
    gaps = gaps.copy()
    gaps["anomaly"] = gaps.apply(reason, axis=1)
    return gaps[gaps["anomaly"] != ""].sort_values("gap_pct")


def missing_skus(npd_long: pd.DataFrame, tracking: pd.DataFrame) -> pd.DataFrame:
    """Tracked SKUs with no snapshot rows at all."""
    snap = set(npd_long["SKU"].unique())
    return tracking[~tracking["SKU"].isin(snap)][["SKU", "Product Name", "Status"]]


def channel_summary(gaps: pd.DataFrame) -> pd.DataFrame:
    """Per-channel mean gap vs Shopee and share of SKUs listed."""
    return (
        gaps.groupby("Channel", as_index=False)
        .agg(mean_gap_pct=("gap_pct", "mean"),
             mean_gap=("gap", "mean"),
             listed_skus=("SKU", "nunique"))
        .sort_values("Channel")
    )


def run_all(npd_daily_csv, tracking_csv) -> dict[str, pd.DataFrame]:
    npd = load_npd_daily(npd_daily_csv)
    tracking = load_tracking(tracking_csv)
    latest = latest_prices(npd)
    gaps = price_gap_vs_shopee(latest)
    return {
        "latest": latest,
        "gaps": gaps,
        "srp_compliance": srp_compliance(tracking),
        "anomalies": price_anomalies(gaps),
        "missing": missing_skus(npd, tracking),
        "channel_summary": channel_summary(gaps),
    }
