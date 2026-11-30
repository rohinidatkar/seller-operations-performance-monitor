# Power BI dashboard: build guide

The pipeline exports two files that Power BI reads directly:
`outputs/seller_metrics_flagged.csv` (one row per seller, with flags and priority) and `outputs/regions.csv` (one row per state).

## Steps
1. **Get data > Text/CSV**: load both files. Set `seller_metrics_flagged` columns `late_rate`, `cancel_rate`, `recent_late_rate`, `prior_late_rate` to Decimal.
2. **Model view**: relate `regions[seller_state]` (one) to `seller_metrics_flagged[seller_state]` (many).
3. **Add the measures** below (Modeling > New measure).
4. **Build the pages** described below, then save the `.pbix` and export screenshots to `powerbi/screenshots/`.

## DAX measures
```dax
Seller-Orders = SUM ( seller_metrics_flagged[orders] )

Late Rate =
DIVIDE ( SUM ( seller_metrics_flagged[late_orders] ), SUM ( seller_metrics_flagged[delivered_orders] ) )

Cancel Rate =
DIVIDE ( SUM ( seller_metrics_flagged[cancelled_orders] ), SUM ( seller_metrics_flagged[orders] ) )

Avg Review =
DIVIDE (
    SUMX ( seller_metrics_flagged, seller_metrics_flagged[orders] * seller_metrics_flagged[avg_review_score] ),
    SUMX ( FILTER ( seller_metrics_flagged, NOT ISBLANK ( seller_metrics_flagged[avg_review_score] ) ),
           seller_metrics_flagged[orders] )
)

Flagged Sellers = CALCULATE ( COUNTROWS ( seller_metrics_flagged ), seller_metrics_flagged[flag_count] >= 1 )

High Priority Sellers = CALCULATE ( COUNTROWS ( seller_metrics_flagged ), seller_metrics_flagged[priority] = "High" )

Late Orders from Flagged Sellers % =
DIVIDE (
    CALCULATE ( SUM ( seller_metrics_flagged[late_orders] ), seller_metrics_flagged[flag_count] >= 1 ),
    SUM ( seller_metrics_flagged[late_orders] )
)

Late Rate vs Platform =
VAR plat = CALCULATE ( [Late Rate], ALL ( seller_metrics_flagged ) )
RETURN DIVIDE ( [Late Rate], plat )
```

## Suggested pages
- **Overview**: KPI cards (Seller-Orders, Late Rate, Cancel Rate, Avg Review, Flagged Sellers, High Priority Sellers); bar chart of Late Rate by `seller_state`; slicer on `priority`.
- **Seller watchlist**: table of sellers filtered to `flag_count >= 1` (seller_id, state, orders, late_rate, cancel_rate, avg_review_score, priority); conditional formatting on `late_rate`.
- **Early warning**: scatter of `prior_late_rate` (x) vs `recent_late_rate` (y), sized by orders; sellers above the diagonal are getting worse.

Note: flag thresholds are applied in the pipeline (and editable in the Excel workbook). To change them in Power BI, re-run the pipeline with new values in `src/run_pipeline.py`.
