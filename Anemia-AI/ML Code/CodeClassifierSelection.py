import sys
import pandas as pd
path = 'Path to the results folder'
INPUT = path + "results.xlsx"
OUTPUT = path + "results_summary.xlsx"
KEYS = ["Model", "Target_Condition"]

df = pd.read_excel(INPUT)

# *_Mean and *_SD columns: average only. test_* columns: average and SD.
cv_cols = [c for c in df.columns if c.endswith(("_Mean", "_SD"))]
test_cols = [c for c in df.columns if c.startswith("test_")]

agg = {c: (c, "mean") for c in cv_cols}
for c in test_cols:
    agg[f"{c}_avg"] = (c, "mean")
    agg[f"{c}_std"] = (c, "std")  # sample SD (n-1); use lambda x: x.std(ddof=0) for population SD

grouped = df.groupby(KEYS)
summary = grouped.agg(**agg)
summary.insert(0, "n_runs", grouped.size())
summary = summary.reset_index()

summary.to_excel(OUTPUT, index=False)
print(summary.to_string(index=False))
print(f"\nSaved to {OUTPUT}")