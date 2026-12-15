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
