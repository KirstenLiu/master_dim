"""Compare master_dim.py output against Master Dimension_BITeamUsing.xlsx -> Items (KL testing).

Usage:
    python audit.py                         # run master_dim.py against Snowflake, then compare
    python audit.py --from-csv              # reuse script_output.csv from the last run (no Snowflake)
    python audit.py --show 50               # print up to 50 diff lines per column (default 10)

Writes script_output.csv (captured rows) and compare_report.xlsx (full diff list) next to this file.
"""
import argparse
import builtins
import os
import runpy

import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_MD = r"C:\Users\KirstenLiu\OneDrive - HV Randall Foods LLC\Desktop\kliu\proj\master_dimension\Master Dimension_BITeamUsing.xlsx"
SHEET = "Items (KL testing)"

# order of `result` in master_dim.py
COLUMNS = ["system", "item_id", "item_description", "merchandise_class", "product_class", "product_line", "species",
           "mfg_type", "meat_type", "price_uom", "purchase_uom", "forecast_group", "pack_type", "rm_product_class", "Bone",
           "brand_description", "category", "pricing_formula", "warehouse_id", "COMCODE", "COMCODE_DESCRIPTION",
           "item_type", "item_kind", "Purchase Category", "Operations Category", "Inventory KPI Category", "Lean Point",
           "Net Weight/Lb"]
# not filled by the script yet, so not compared
PLACEHOLDER = {"pricing_formula", "Purchase Category", "Operations Category", "Inventory KPI Category"}
NUMERIC_TOLERANCE = {"Net Weight/Lb": 0.01}


def run_script() -> pd.DataFrame:
    """Run master_dim.py unchanged and capture every `print(result, len(result))` row."""
    rows = []
    real_print = builtins.print

    def capture(*args, **kwargs):
        if args and isinstance(args[0], list) and len(args[0]) == len(COLUMNS):
            rows.append(args[0])
        else:
            real_print(*args, **kwargs)

    cwd = os.getcwd()
    os.chdir(HERE)  # master_dim.py reads ./config_deploy.toml
    builtins.print = capture
    try:
        runpy.run_path(os.path.join(HERE, "master_dim.py"), run_name="__main__")
    finally:
        builtins.print = real_print
        os.chdir(cwd)
    return pd.DataFrame(rows, columns=COLUMNS)


def norm(v) -> str:
    s = "" if v is None else str(v).strip()
    if s.lower() in ("nan", "none", "nat"):
        return ""
    try:
        f = float(s)
        return str(int(f)) if f.is_integer() else f"{f:.4f}"
    except ValueError:
        return s


def keyed(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    df = df.map(norm)
    df.index = df["system"] + "|" + df["item_id"]
    return df


def compare(out: pd.DataFrame, md: pd.DataFrame):
    cols = [c for c in COLUMNS if c in md.columns and c not in ("system", "item_id") and c not in PLACEHOLDER]
    diffs, missing = [], []
    for key, o in out.iterrows():
        if key not in md.index:
            missing.append({"system": o["system"], "item_id": o["item_id"], "item_description": o["item_description"]})
            continue
        f = md.loc[key]
        for c in cols:
            a, b = o[c], f[c]
            if a == b:
                continue
            if c in NUMERIC_TOLERANCE and a and b and abs(float(a) - float(b)) < NUMERIC_TOLERANCE[c]:
                continue
            kind = "file blank" if b == "" else "output blank" if a == "" else "both filled, differ"
            diffs.append({"system": o["system"], "item_id": o["item_id"], "column": c, "kind": kind,
                          "output_value": a, "file_value": b})
    return pd.DataFrame(diffs, columns=["system", "item_id", "column", "kind", "output_value", "file_value"]), \
        pd.DataFrame(missing, columns=["system", "item_id", "item_description"]), cols


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--from-csv", action="store_true", help="reuse script_output.csv instead of running master_dim.py")
    p.add_argument("--md", default=DEFAULT_MD, help="path to Master Dimension workbook")
    p.add_argument("--show", type=int, default=10, help="diff lines to print per column")
    args = p.parse_args()

    out_csv = os.path.join(HERE, "script_output.csv")
    if args.from_csv:
        out = pd.read_csv(out_csv, dtype=str, keep_default_na=False)
    else:
        out = run_script()
        out.to_csv(out_csv, index=False)
    out = keyed(out)
    md = keyed(pd.read_excel(args.md, sheet_name=SHEET, header=1, dtype=str))

    diffs, missing, cols = compare(out, md)

    pd.set_option("display.width", 250, "display.max_colwidth", 60, "display.max_rows", 1000)
    print("=" * 80)
    print(f"Script output rows:                     {len(out)}  ({out['system'].value_counts().to_dict()})")
    print(f"Master Dimension [{SHEET}] rows:  {len(md)}  ({md['system'].value_counts().to_dict()})")
    print(f"Output rows not found in file:          {len(missing)}")
    print(f"Output rows found in file:              {len(out) - len(missing)}")
    print(f"Rows with >=1 diff:                     {diffs['item_id'].nunique()}")
    print(f"Rows with >=1 real conflict:            {diffs.loc[diffs.kind == 'both filled, differ', 'item_id'].nunique()}")
    print(f"Cell diffs:                             {len(diffs)}")
    print(f"Columns compared ({len(cols)}): {', '.join(cols)}")
    print("=" * 80)

    if len(missing):
        print("\nOutput rows not found in file:")
        print(missing.to_string(index=False))

    if len(diffs):
        print("\nDiff rows per column (by kind):")
        table = pd.crosstab(diffs["column"], diffs["kind"])
        table["total"] = table.sum(axis=1)
        print(table.sort_values("total", ascending=False).to_string())

        for c, d in diffs.groupby("column", sort=False):
            print(f"\n--- {c}: {len(d)} rows differ")
            print(d[["item_id", "kind", "output_value", "file_value"]].head(args.show).to_string(index=False))
            if len(d) > args.show:
                print(f"    ... {len(d) - args.show} more in compare_report.xlsx")

    report = os.path.join(HERE, "compare_report.xlsx")
    with pd.ExcelWriter(report) as w:
        diffs.to_excel(w, sheet_name="Diffs", index=False)
        missing.to_excel(w, sheet_name="Missing from file", index=False)
    print(f"\nFull diff list: {report}")


if __name__ == "__main__":
    main()
