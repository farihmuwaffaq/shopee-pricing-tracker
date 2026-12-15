import pandas as pd
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = (ROOT / "sample_data" / "npd_daily_sample.csv", ROOT / "sample_data" / "tracking_product_sample.csv")
DEMO = (ROOT / "data" / "npd_daily_demo.csv", ROOT / "data" / "tracking_product_demo.csv")


def test_sample_latest_shape():
    from pricing_analytics import run_all
    res = run_all(*SAMPLE)
    assert set(res["latest"]["Channel"]) <= {"Online Shopee", "Watsons", "Guardian", "Sociolla"}
    assert res["latest"]["SKU"].nunique() >= 2


def test_demo_latest_complete():
    from pricing_analytics import run_all
    res = run_all(*DEMO)
    # 24 SKUs x 5 channels = 120 latest rows
    assert len(res["latest"]) == 120
    assert set(res["latest"]["Channel"]) == {"Online Shopee", "Watsons", "Guardian", "Sociolla", "GT"}


def test_srp_compliance():
    from pricing_analytics import run_all
    out = run_all(*SAMPLE)["srp_compliance"]
    assert len(out) > 0
    assert "within" in set(out["status"])
    assert all(abs(r["deviation_pct"]) <= 0.02 for _, r in out.iterrows() if r["status"] == "within")


def test_anomaly_rules():
    from pricing_analytics import price_anomalies
    gaps = pd.DataFrame([
        {"Channel": "Watsons", "SKU": "A", "shopee_price": 200000, "price": 20000, "gap_pct": -0.9},   # extreme low
        {"Channel": "Guardian", "SKU": "B", "shopee_price": 200000, "price": 0, "gap_pct": -1.0},      # zero
        {"Channel": "Sociolla", "SKU": "C", "shopee_price": 200000, "price": 205000, "gap_pct": 0.025}, # normal
        {"Channel": "Watsons", "SKU": "D", "shopee_price": 80000, "price": 5000, "gap_pct": -0.9375},   # extreme low (missing-zero branch is shadowed; see docs)
        {"Channel": "Watsons", "SKU": "E", "shopee_price": None, "price": 50000, "gap_pct": None},        # missing Shopee benchmark
    ])
    out = price_anomalies(gaps)
    reasons = dict(zip(out["SKU"], out["anomaly"]))
    assert reasons["A"] == "extreme low vs Shopee"
    assert reasons["B"] == "channel price 0 / missing"
    assert "C" not in reasons
    assert reasons["D"] == "extreme low vs Shopee"
    assert reasons["E"] == "missing Shopee benchmark"


def test_missing_skus():
    from pricing_analytics import missing_skus, load_npd_daily, load_tracking
    npd = load_npd_daily(SAMPLE[0])
    tracking = load_tracking(SAMPLE[1]).copy()
    tracking = pd.concat([tracking, pd.DataFrame([{"SKU": "SKU-999", "Product Name": "Ghost", "Status": "Tracked"}])], ignore_index=True)
    out = missing_skus(npd, tracking)
    assert "SKU-999" in list(out["SKU"])


def test_demo_has_anomaly():
    from pricing_analytics import run_all
    res = run_all(*DEMO)
    assert len(res["anomalies"]) >= 1


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print("PASS", name)


# --- edge cases: data quality, thresholds, freshness, rerun -------------------

def test_duplicate_observations_use_latest():
    from pricing_analytics import latest_prices
    df = pd.DataFrame({
        "Channel": ["Watsons", "Watsons"], "SKU": ["A", "A"],
        "date": pd.to_datetime(["2025-10-01", "2025-10-03"]), "price": [100.0, 120.0],
    })
    out = latest_prices(df)
    assert len(out) == 1 and out.iloc[0]["price"] == 120.0


def test_invalid_timestamp_is_dropped():
    from pricing_analytics import load_npd_daily
    df = pd.DataFrame([{
        "Channel": "Online Shopee", "SKU": "A", "NPD Name": "x", "Segment": "s",
        "Isi (Ml/G)": 30, "status_sku": "ok", "2025-10-01": 100000, "not-a-date": 5,
    }])
    tmp = Path(__file__).parent / "_tmp_invalid_date.csv"
    df.to_csv(tmp, index=False)
    try:
        out = load_npd_daily(tmp)
        assert len(out) == 1 and out.iloc[0]["date"] == pd.Timestamp("2025-10-01")
    finally:
        tmp.unlink(missing_ok=True)


def test_missing_negative_zero_prices_flagged():
    from pricing_analytics import price_anomalies
    gaps = pd.DataFrame([
        {"Channel": "Watsons", "SKU": "NEG", "shopee_price": 100000, "price": -500, "gap_pct": -1.005},
        {"Channel": "Watsons", "SKU": "MISS", "shopee_price": 100000, "price": None, "gap_pct": None},
        {"Channel": "Watsons", "SKU": "ZERO", "shopee_price": 100000, "price": 0, "gap_pct": -1.0},
        {"Channel": "Watsons", "SKU": "OK", "shopee_price": 100000, "price": 99000, "gap_pct": -0.01},
    ])
    reasons = dict(zip(price_anomalies(gaps)["SKU"], price_anomalies(gaps)["anomaly"]))
    assert reasons["NEG"] == "negative price"
    assert reasons["MISS"] == "channel price 0 / missing"
    assert reasons["ZERO"] == "channel price 0 / missing"
    assert "OK" not in reasons


def test_anomaly_threshold_boundaries():
    from pricing_analytics import ANOMALY_RULES, price_anomalies
    r = ANOMALY_RULES
    gaps = pd.DataFrame([
        {"Channel": "Watsons", "SKU": "EDGE", "shopee_price": 200000, "price": 200000 * (1 + r["extreme_low_pct"]), "gap_pct": r["extreme_low_pct"]},
        {"Channel": "Watsons", "SKU": "NEAR", "shopee_price": 200000, "price": 200000 * (1 + r["extreme_low_pct"]) + 100, "gap_pct": r["extreme_low_pct"] + 0.0005},
    ])
    reasons = dict(zip(price_anomalies(gaps)["SKU"], price_anomalies(gaps)["anomaly"]))
    assert reasons["EDGE"] == "extreme low vs Shopee"
    assert "NEAR" not in reasons


def test_missing_price_or_unknown_sku_is_not_scored():
    from pricing_analytics import srp_compliance
    tr = pd.DataFrame([
        {"SKU": "A", "Product Name": "p", "Target SRP": 100000, "Shopee Price": 102000, "Watsons Price": None},
        {"SKU": "B", "Product Name": "q", "Target SRP": None, "Shopee Price": 50000},
    ])
    out = srp_compliance(tr)
    assert set(out["SKU"]) == {"A"}
    assert out.iloc[0]["status"] == "within"  # exactly 2% boundary


def test_freshness_and_snapshot_rerun_idempotent():
    from pricing_analytics import run_all
    a = run_all(*DEMO)
    b = run_all(*DEMO)
    assert a["latest"].equals(b["latest"]) and a["anomalies"].equals(b["anomalies"])
    assert a["freshness"]["latest_date"] is not None
    assert a["freshness"]["age_days"] >= 0


def test_ingestion_auth_mock_failure_and_recovery():
    import subprocess, shutil
    node = shutil.which("node")
    if not node:
        return
    proc = subprocess.run([node, str(ROOT / "tests" / "test-ingestion-security.js")], capture_output=True, text=True)
    assert proc.returncode == 0, proc.stdout + proc.stderr
    assert "PASS" in proc.stdout
