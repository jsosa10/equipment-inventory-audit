"""Audit an equipment inventory and report what needs attention.

Reads data/inventory.csv and data/lists.json, applies the review rules,
and writes:
  output/needs_review.csv   one row per record that breaks a rule
  output/summary.json       the counts behind the dashboard and the charts

Usage: python audit.py
"""
import json
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

HERE = Path(__file__).parent
STALE_AFTER_DAYS = 90


def load():
    lists = json.loads((HERE / "data" / "lists.json").read_text())
    df = pd.read_csv(HERE / "data" / "inventory.csv", dtype=str, keep_default_na=False)
    df["qty"] = df["qty"].astype(int)
    return df, lists


def on_list(series, allowed):
    """True where the value is one of the approved values. Case is ignored,
    the same way a spreadsheet lookup ignores it."""
    allowed = {a.casefold() for a in allowed}
    return series.str.casefold().isin(allowed)


def review_flags(df, lists):
    """One boolean column per rule. A record can break several rules."""
    real_serial = (df["serial"] != "") & (df["serial"] != "N/A")
    flags = pd.DataFrame(index=df.index)
    flags["No serial"] = df["serial"] == ""
    flags["Duplicate serial"] = real_serial & df["serial"].str.casefold().duplicated(keep=False)
    flags["Status unverified"] = df["status"] == "Unverified"
    flags["Missing"] = df["status"] == "Missing"
    flags["No site"] = df["site"] == ""
    flags["No location"] = df["location"] == ""
    flags["Not on lists"] = (
        ((df["category"] != "") & ~on_list(df["category"], lists["category"]))
        | ((df["status"] != "") & ~on_list(df["status"], lists["status"]))
        | ((df["site"] != "") & ~on_list(df["site"], lists["site"]))
    )
    return flags


def breakdown(df, column, allowed):
    """Items and units for each approved value, plus two catch-all rows so the
    total always equals the master list."""
    listed = on_list(df[column], allowed)
    rows = []
    for value in allowed:
        match = df[column].str.casefold() == value.casefold()
        rows.append({"name": value, "items": int(match.sum()), "units": int(df.loc[match, "qty"].sum())})
    off = (df[column] != "") & ~listed
    blank = df[column] == ""
    rows.append({"name": "(Not on lists)", "items": int(off.sum()), "units": int(df.loc[off, "qty"].sum())})
    rows.append({"name": "(Blank)", "items": int(blank.sum()), "units": int(df.loc[blank, "qty"].sum())})
    assert sum(r["items"] for r in rows) == len(df), f"{column} does not reconcile"
    return rows


def main():
    df, lists = load()
    as_of = date.fromisoformat(lists["as_of"])
    cutoff = (as_of - timedelta(days=STALE_AFTER_DAYS)).isoformat()

    flags = review_flags(df, lists)
    flagged = flags.any(axis=1)
    df["review_flags"] = flags.apply(lambda row: ", ".join(name for name, hit in row.items() if hit), axis=1)

    out = HERE / "output"
    out.mkdir(exist_ok=True)
    review = df.loc[flagged, ["asset_id", "item", "serial", "status", "site", "location", "review_flags", "notes"]]
    review.to_csv(out / "needs_review.csv", index=False)

    never = df["last_verified"] == ""
    recent = (~never) & (df["last_verified"] >= cutoff)
    stale = (~never) & ~recent

    by_site_verified = []
    for site in lists["site"]:
        at_site = df["site"].str.casefold() == site.casefold()
        total = int(at_site.sum())
        done = int((at_site & recent).sum())
        by_site_verified.append({"name": site, "items": total, "verified": done,
                                 "share": round(done / total, 3) if total else 0})

    summary = {
        "as_of": lists["as_of"],
        "line_items": int(len(df)),
        "units": int(df["qty"].sum()),
        "in_service_items": int((df["status"] == "In service").sum()),
        "needs_review": int(flagged.sum()),
        "never_verified": int(never.sum()),
        "verified_recent": int(recent.sum()),
        "verified_stale": int(stale.sum()),
        "no_owner": int((df["owner"] == "").sum()),
        "next_asset_id": f"EQ-{len(df) + 1:04d}",
        "flags": [{"name": name, "records": int(flags[name].sum())} for name in flags.columns],
        "by_status": breakdown(df, "status", lists["status"]),
        "by_site": breakdown(df, "site", lists["site"]),
        "by_category": breakdown(df, "category", lists["category"]),
        "verified_by_site": by_site_verified,
    }
    (out / "summary.json").write_text(json.dumps(summary, indent=2))

    print(f"{summary['line_items']} line items, {summary['units']} units")
    print(f"{summary['needs_review']} records need review")
    for f in sorted(summary["flags"], key=lambda f: -f["records"]):
        print(f"  {f['records']:>3}  {f['name']}")
    print(f"verification: {summary['verified_recent']} in the last {STALE_AFTER_DAYS} days, "
          f"{summary['verified_stale']} older, {summary['never_verified']} never")


if __name__ == "__main__":
    main()
