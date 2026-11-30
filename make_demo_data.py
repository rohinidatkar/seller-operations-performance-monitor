"""TEST DATA ONLY: synthetic files in the Olist schema so the pipeline can be tested without the Kaggle download.
Do not report results from this data as Olist findings."""
import numpy as np, pandas as pd
rng = np.random.default_rng(5)
N_S, N_O = 400, 20_000
states = ["SP", "RJ", "MG", "PR", "RS", "SC", "BA", "GO", "DF", "PE"]
sellers = pd.DataFrame({"seller_id": [f"s{i:04d}" for i in range(N_S)],
                        "seller_zip_code_prefix": rng.integers(1000, 99999, N_S),
                        "seller_city": "city", "seller_state": rng.choice(states, N_S, p=[.45,.12,.1,.08,.07,.06,.04,.03,.03,.02])})
bad = rng.choice(N_S, 25, replace=False)
p_late = np.full(N_S, 0.07); p_late[bad] = 0.35
w = rng.gamma(1.5, 1, N_S); p = w / w.sum()
oid = [f"o{i:06d}" for i in range(N_O)]
purch = pd.Timestamp("2017-01-01") + pd.to_timedelta(rng.integers(0, 600 * 24 * 60, N_O), "min")
est = purch + pd.to_timedelta(rng.integers(10, 25, N_O), "D")
sel_idx = rng.choice(N_S, N_O, p=p)
late = rng.random(N_O) < p_late[sel_idx]
deliv = est + pd.to_timedelta(np.where(late, rng.integers(1, 12, N_O), -rng.integers(1, 8, N_O)), "D")
status = rng.choice(["delivered", "canceled", "shipped"], N_O, p=[.965, .015, .02])
deliv = pd.Series(deliv).where(status == "delivered")
orders = pd.DataFrame({"order_id": oid, "customer_id": [f"c{i}" for i in range(N_O)], "order_status": status,
                       "order_purchase_timestamp": purch.strftime("%Y-%m-%d %H:%M:%S"),
                       "order_delivered_customer_date": deliv.dt.strftime("%Y-%m-%d %H:%M:%S"),
                       "order_estimated_delivery_date": est.strftime("%Y-%m-%d %H:%M:%S")})
items = pd.DataFrame({"order_id": oid, "order_item_id": 1, "product_id": "p", "seller_id": sellers.seller_id.values[sel_idx],
                      "price": rng.lognormal(4.3, .7, N_O).round(2), "freight_value": 15.0})
score = np.clip(np.round(rng.normal(np.where(late, 2.6, 4.3), 1.0)), 1, 5).astype(int)
reviews = pd.DataFrame({"review_id": [f"r{i}" for i in range(N_O)], "order_id": oid, "review_score": score})
for n, d in [("sellers", sellers), ("orders", orders), ("order_items", items), ("order_reviews", reviews)]:
    d.to_csv(f"data/demo/olist_{n}_dataset.csv", index=False)
print("demo files written to data/demo/")
