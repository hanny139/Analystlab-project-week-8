"""
Week 8 - Manufacturing Line Productivity (AnalystLab Africa, Track 1)
Reproduces the Power Query cleaning and the Power BI calculations in pandas.

Usage:
    python week8_cleaning_analysis.py <input_workbook.xlsx> <output_folder>
Requires: pandas, openpyxl
"""
import sys
from pathlib import Path
import pandas as pd


def minutes(t):
    """Clock time (datetime.time or datetime) -> minutes after midnight."""
    return t.hour * 60 + t.minute


def load(path):
    prod = pd.read_excel(path, "Products").dropna(how="all")
    fac = pd.read_excel(path, "Downtime factors").dropna(how="all")
    lp = pd.read_excel(path, "Line productivity").dropna(how="all")
    # Line downtime: row 1 is a banner ("Downtime factor"), row 2 holds the real headers
    ld = pd.read_excel(path, "Line downtime", header=1).dropna(how="all")
    return prod, fac, lp, ld


def clean(prod, fac, lp, ld):
    log = []

    # ---- Products / Factors -------------------------------------------------
    prod = prod.copy()
    prod["Min batch time"] = prod["Min batch time"].astype(int)
    fac = fac.copy()
    fac["Factor"] = fac["Factor"].astype(int)
    log.append(("Products", f"{len(prod)} rows, no blanks or duplicates"))
    log.append(("Downtime factors", f"{len(fac)} rows; Operator Error flag used as supplied (Yes/No)"))

    # ---- Line productivity --------------------------------------------------
    lp = lp.copy()
    lp["Date"] = pd.to_datetime(lp["Date"]).dt.date
    lp["Batch"] = lp["Batch"].astype(int)
    lp["Product"] = lp["Product"].astype(str).str.strip()
    lp["Operator"] = lp["Operator"].astype(str).str.strip()
    # End Time of batch 422148 is stored as a date+time (1900-01-01 01:05): keep the clock time only
    lp["Start Time"] = lp["Start Time"].apply(lambda t: t.replace(second=0, microsecond=0))
    start_m = lp["Start Time"].apply(minutes)
    end_m = lp["End Time"].apply(minutes)
    lp["Crosses Midnight"] = end_m < start_m
    lp["Actual Duration (min)"] = (end_m - start_m).where(end_m >= start_m, end_m - start_m + 1440).astype(int)
    lp["Start Time"] = lp["Start Time"].apply(lambda t: t.strftime("%H:%M"))
    lp["End Time"] = lp["End Time"].apply(lambda t: t.strftime("%H:%M"))
    assert lp["Batch"].is_unique, "duplicate batch IDs"
    log.append(("Line productivity", f"{len(lp)} rows, {lp['Batch'].is_unique and 0} duplicate batch IDs"))
    log.append(("Line productivity", "End Time for batch 422148 stored as 1900-01-01 01:05; clock time kept (01:05)"))
    log.append(("Line productivity", f"Batches crossing midnight: {', '.join(map(str, lp.loc[lp['Crosses Midnight'], 'Batch']))}; 1440 min added to duration"))
    log.append(("Line productivity", "Batch 422148 is dated 2024-09-03 but starts 22:55, directly after 422147 ended 22:55 on 2024-09-02; "
                                     "date left as supplied and flagged (duration unaffected)"))

    # ---- Line downtime: wide -> long ----------------------------------------
    ld = ld.rename(columns={c: (int(c) if str(c).isdigit() else c) for c in ld.columns})
    ld["Batch"] = ld["Batch"].astype(int)
    long = ld.melt(id_vars="Batch", var_name="Factor", value_name="Downtime Minutes").dropna(subset=["Downtime Minutes"])
    long["Factor"] = long["Factor"].astype(int)
    long["Downtime Minutes"] = long["Downtime Minutes"].astype(int)
    long = long.sort_values(["Batch", "Factor"]).reset_index(drop=True)
    log.append(("Line downtime", f"Banner row removed; unpivoted 12 factor columns -> {len(long)} rows (one per batch and factor)"))
    log.append(("Line downtime", "Blank cells treated as 'no downtime recorded' (assumption); Factor 1 (Emergency stop) has no recorded minutes"))

    # ---- Referential checks -------------------------------------------------
    assert set(long["Batch"]) <= set(lp["Batch"]) and set(ld["Batch"]) == set(lp["Batch"])
    assert set(lp["Product"]) <= set(prod["Product"]) and set(long["Factor"]) <= set(fac["Factor"])
    log.append(("Keys", "All batch, product and factor IDs match across tables"))
    return prod, fac, lp, long, log


def build(prod, fac, lp, long):
    # Batch-level table (one row per batch)
    batch = lp.merge(prod, on="Product", how="left")
    dt = long.groupby("Batch")["Downtime Minutes"].sum().rename("Total Downtime (min)")
    batch = batch.merge(dt, on="Batch", how="left")
    batch["Total Downtime (min)"] = batch["Total Downtime (min)"].fillna(0).astype(int)
    batch["Excess Time (min)"] = batch["Actual Duration (min)"] - batch["Min batch time"]
    batch["Downtime minus Excess"] = batch["Total Downtime (min)"] - batch["Excess Time (min)"]
    batch["Batch Efficiency %"] = (batch["Min batch time"] / batch["Actual Duration (min)"] * 100).round(1)

    # Batch x factor table (one row per downtime event, fully joined)
    detail = (long.merge(fac, on="Factor", how="left")
                  .merge(batch[["Batch", "Date", "Product", "Operator", "Flavor", "Size"]], on="Batch", how="left"))

    def kpis(g):
        return pd.Series({
            "Batches": g["Batch"].nunique(),
            "Actual Time (min)": g["Actual Duration (min)"].sum(),
            "Standard Time (min)": g["Min batch time"].sum(),
            "Efficiency %": round(g["Min batch time"].sum() / g["Actual Duration (min)"].sum() * 100, 1),
            "Avg Actual (min)": round(g["Actual Duration (min)"].mean(), 1),
            "Avg Excess (min)": round(g["Excess Time (min)"].mean(), 1),
            "Total Downtime (min)": g["Total Downtime (min)"].sum(),
        })

    by_op = batch.groupby("Operator").apply(kpis, include_groups=False).reset_index()
    by_prod = batch.groupby("Product").apply(kpis, include_groups=False).reset_index()
    op_rel = (detail[detail["Operator Error"] == "Yes"].groupby("Operator")["Downtime Minutes"].sum()
              .rename("Operator-Related Downtime (min)"))
    by_op = by_op.merge(op_rel, on="Operator", how="left")

    by_factor = (detail.groupby(["Factor", "Description", "Operator Error"])["Downtime Minutes"]
                 .agg(["sum", "count"]).reset_index()
                 .rename(columns={"sum": "Total Downtime (min)", "count": "Events"})
                 .sort_values("Total Downtime (min)", ascending=False))
    by_factor["% of Total"] = (by_factor["Total Downtime (min)"] / by_factor["Total Downtime (min)"].sum() * 100).round(1)

    op_factor = (detail[detail["Operator Error"] == "Yes"]
                 .pivot_table(index="Operator", columns="Description", values="Downtime Minutes",
                              aggfunc="sum", fill_value=0).reset_index())
    prod_factor = detail.pivot_table(index="Product", columns="Description", values="Downtime Minutes",
                                     aggfunc="sum", fill_value=0).reset_index()
    return batch, detail, by_op, by_prod, by_factor, op_factor, prod_factor


def main(src, out):
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    prod, fac, lp, ld = load(src)
    prod, fac, lp, long, log = clean(prod, fac, lp, ld)
    batch, detail, by_op, by_prod, by_factor, op_factor, prod_factor = build(prod, fac, lp, long)

    total_actual = batch["Actual Duration (min)"].sum()
    total_std = batch["Min batch time"].sum()
    log.append(("Check", f"Total batches {len(batch)}, actual {total_actual} min, standard {total_std} min, "
                         f"efficiency {total_std / total_actual * 100:.1f}%"))
    log.append(("Check", f"Total recorded downtime {long['Downtime Minutes'].sum()} min; total excess "
                         f"{batch['Excess Time (min)'].sum()} min; batches where downtime != excess: "
                         f"{int((batch['Downtime minus Excess'] != 0).sum())}"))
    log.append(("Method", "Production efficiency = total standard time / total actual time x 100 (not reversed). "
                          "Downtime is NOT added to duration, because elapsed time already includes it."))

    tables = {
        "Data Prep Log": pd.DataFrame(log, columns=["Area", "Note"]),
        "Products": prod, "Downtime Factors": fac,
        "Line Productivity": batch[["Date", "Product", "Batch", "Operator", "Start Time", "End Time",
                                     "Crosses Midnight", "Actual Duration (min)"]],
        "Line Downtime (long)": long,
        "Batch Summary": batch,
        "Downtime Detail": detail,
        "By Operator": by_op, "By Product": by_prod, "By Factor": by_factor,
        "Operator-Related by Operator": op_factor, "Downtime by Product x Factor": prod_factor,
    }
    with pd.ExcelWriter(out / "Cleaned Manufacturing Data.xlsx", engine="openpyxl") as xw:
        for name, df in tables.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for i, col in enumerate(df.columns, 1):
                width = max(len(str(col)), *(len(str(v)) for v in df[col].head(60))) + 2
                ws.column_dimensions[ws.cell(1, i).column_letter].width = min(width, 70)
            ws.freeze_panes = "A2"

    csv_dir = out / "csv"
    csv_dir.mkdir(exist_ok=True)
    for name in ["Products", "Downtime Factors", "Line Productivity", "Line Downtime (long)"]:
        tables[name].to_csv(csv_dir / (name.replace(" ", "_").replace("(", "").replace(")", "") + ".csv"), index=False)

    print("\n".join(f"[{a}] {n}" for a, n in log))
    pd.set_option("display.width", 220, "display.max_columns", 30)
    for k in ["By Operator", "By Product", "By Factor", "Operator-Related by Operator", "Downtime by Product x Factor"]:
        print("\n==", k); print(tables[k].to_string(index=False))
    top = batch.sort_values("Excess Time (min)", ascending=False).head(8)
    print("\n== Top excess batches"); print(top[["Batch", "Product", "Operator", "Actual Duration (min)", "Min batch time", "Excess Time (min)", "Batch Efficiency %"]].to_string(index=False))
    print("\nNo-downtime batches:", batch.loc[batch["Total Downtime (min)"] == 0, "Batch"].tolist())
    print("Median excess:", batch["Excess Time (min)"].median(), " Share of batches w/ excess>=50% of min:",
          int((batch["Excess Time (min)"] >= 0.5 * batch["Min batch time"]).sum()))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
