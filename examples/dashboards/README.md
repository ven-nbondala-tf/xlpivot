# Dashboard examples

Two dashboards built from a spec file with `xlpivot build`. Each one has a Dashboard sheet with KPI tiles, charts and slicers, a Pivot data sheet with the pivots behind them, and a styled data sheet.

| Spec | Data | What it shows |
| --- | --- | --- |
| [finance-dashboard.yml](finance-dashboard.yml) | [gl.csv](gl.csv), 1,746 general ledger lines | Actual, budget and variance as tiles. Actual and budget by entity and by month, variance by cost center, and spend by account group. Slicers for entity and quarter. |
| [cost-dashboard.yml](cost-dashboard.yml) | [usage.csv](usage.csv), 540 Databricks usage lines | Total cost, DBUs and average line cost as tiles. Cost by workspace and by month, DBUs by SKU, and the share of cost by SKU. Slicers for workspace and SKU. |

Build one and check it:

    xlpivot build finance-dashboard.yml
    xlpivot check --strict finance-dashboard.xlsx

The finished workbooks, [finance-dashboard.xlsx](finance-dashboard.xlsx) and [cost-dashboard.xlsx](cost-dashboard.xlsx), are in this folder. Open one in Excel and click a slicer: the tiles and every chart change with it. Change a number on the data sheet and run `xlpivot refresh finance-dashboard.xlsx` to update the pivots and the tiles without Excel.

The spec keys are described under "Dashboards" in the [README](../../README.md#dashboards).
