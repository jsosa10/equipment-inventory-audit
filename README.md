# Equipment inventory audit

A small, complete example of how I track equipment and check the records:
one master list, a set of review rules, a dashboard that reconciles to the
list, and a script that proves the spreadsheet and the code agree.

Everything here runs on sample data. Every item, brand, serial number and
date is invented, and no real equipment or organization appears.

![Dashboard tab of the sample workbook: six headline counts, tables by status, site and category that reconcile to the master list, flags by rule, and two charts that read from those tables](docs/dashboard.png)

## What it does

1. `make_sample_data.py` writes a fictional inventory of 480 line items with
   the kinds of problems a real tracker collects: serial numbers never
   recorded, the same serial on two rows, items with no site, values typed by
   hand in place of a dropdown choice.
2. `audit.py` applies seven review rules in pandas and writes the list of
   records that need attention, plus the counts behind the dashboard.
3. `build_workbook.py` builds the tracker as an Excel workbook. The same
   rules are written as formulas, so the workbook keeps working as rows are
   added or fixed. The dashboard counts flags by rule and draws two charts
   from its own tables. It opens in Excel, Google Sheets and LibreOffice.
4. `check_workbook.py` recalculates the workbook, reads the results back and
   fails if any count or flag differs from the pandas audit.

## The review rules

| Rule | A record is flagged when |
| --- | --- |
| No serial | the serial number is blank (items with none use N/A) |
| Duplicate serial | the same serial number appears on more than one row |
| Status unverified | nobody has confirmed the status |
| Missing | someone looked for the item and did not find it |
| No site | the site is blank |
| No location | the location inside the site is blank |
| Not on lists | a category, status or site was typed and is not an approved value |

A record can break several rules. Fixing the row clears the flag. Nobody can
mark a record as fine by hand.

## Results on the sample data

| Measure | Value |
| --- | --- |
| Line items | 480 |
| Units | 659 |
| Records that need review | 58 |
| Never verified | 150 |
| Verified in the last 90 days | 221 |
| No owner assigned | 60 |

Every dashboard table has two extra rows, "(Not on lists)" and "(Blank)", so
each total equals the master list.

![Needs Review tab of the sample workbook, listing each flagged record with the rules it breaks](docs/needs-review.png)

## Run it

```bash
pip install -r requirements.txt
python make_sample_data.py
python audit.py
python build_workbook.py
python check_workbook.py     # needs LibreOffice installed (soffice)
```

Outputs land in `output/`: `needs_review.csv`, `summary.json` and
`equipment_tracker_sample.xlsx`.

## Design choices

- One row per asset with a permanent ID. Items are moved, repaired or retired
  by editing the row. Rows are never deleted or renumbered.
- Unverified and Missing are different statuses. One means nobody checked.
  The other means someone checked and it was not there.
- A value outside the approved lists is accepted and then reported. Blocking
  entry pushes people back to private notes.
- The generator is seeded, so the data and every number above are the same on
  each run.

## License

MIT. See `LICENSE`.
