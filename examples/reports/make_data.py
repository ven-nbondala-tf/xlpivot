"""Write the two sample data files used by the report specs in this folder."""

import csv
import datetime as dt
import random

random.seed(7)

with open("usage.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["Date", "Month", "Workspace", "SKU", "DBUs", "Cost"])
    for day in range(0, 180, 3):
        date = dt.date(2026, 7, 1) + dt.timedelta(days=day)
        for workspace in ("prod", "staging", "analytics"):
            for sku in ("JOBS_COMPUTE", "SQL_COMPUTE", "ALL_PURPOSE"):
                dbus = round(random.uniform(5, 120), 1)
                w.writerow(
                    [
                        date.isoformat(),
                        date.strftime("%Y-%m"),
                        workspace,
                        sku,
                        dbus,
                        round(dbus * random.choice((0.15, 0.22, 0.55)), 2),
                    ]
                )

with open("sales.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["Date", "Region", "Product", "Channel", "Units", "Revenue"])
    for day in range(0, 365, 2):
        date = dt.date(2026, 1, 1) + dt.timedelta(days=day)
        for region in ("East", "West", "North", "South"):
            product = random.choice(("Widget", "Gadget", "Gizmo"))
            units = random.randint(1, 40)
            w.writerow(
                [
                    date.isoformat(),
                    region,
                    product,
                    random.choice(("Online", "Retail")),
                    units,
                    round(units * random.choice((9.5, 14.0, 21.25)), 2),
                ]
            )
