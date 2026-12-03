"""Generate a fictional equipment inventory with realistic data problems.

Every item, brand, serial number and date in the output is invented.
The generator is seeded, so each run produces the same file.

Usage: python make_sample_data.py
Writes: data/inventory.csv and data/lists.json
"""
import csv
import json
import random
from datetime import date, timedelta
from pathlib import Path

SEED = 20261130
AS_OF = date(2026, 11, 30)
ROWS = 480

# Approved values. In the workbook these live on the Lists tab and feed
# every dropdown.
LISTS = {
    "category": [
        "Compute", "Camera", "Sensor", "Networking", "Power",
        "Test equipment", "Tools", "Display", "Audio", "Other",
    ],
    "status": [
        "In service", "In storage", "Testing", "Needs repair",
        "Out for repair", "In transit", "Missing", "Returned to vendor",
        "Retired", "Unverified",
    ],
    "site": ["Main lab", "Annex", "Offsite storage", "Vendor"],
    "location": {
        "Main lab": [f"Bay {n}" for n in range(1, 9)] + ["Work benches", "Server room"],
        "Annex": ["Studio A", "Studio B", "Annex storage"],
        "Offsite storage": ["Unit 1", "Unit 2"],
        "Vendor": ["Vendor"],
    },
    "owner": ["Lab operations", "Field team", "IT", "Facilities", "Research"],
}

# (item, invented brand, model, typical quantity range, has a serial number)
CATALOG = {
    "Compute": [
        ("Workstation", "Basalt Systems", "BX-900", (1, 1), True),
        ("Edge computer", "Basalt Systems", "Node 4", (1, 1), True),
        ("Laptop", "Alderwood", "Slate 14", (1, 1), True),
        ("Storage array", "Alderwood", "Vault 8", (1, 1), True),
    ],
    "Camera": [
        ("Depth camera", "Kestrel Optics", "KD-455", (1, 1), True),
        ("Wide camera", "Kestrel Optics", "KW-120", (1, 1), True),
        ("Stereo camera", "Lumen and Co", "Pair S2", (1, 1), True),
    ],
    "Sensor": [
        ("Force sensor", "Tessaro", "F-200", (1, 1), True),
        ("Temperature probe", "Tessaro", "T-10", (1, 4), False),
    ],
    "Networking": [
        ("Switch", "Harborline", "HS-24", (1, 1), True),
        ("Access point", "Harborline", "AP-6", (1, 1), True),
        ("Router", "Harborline", "HR-2", (1, 1), True),
    ],
    "Power": [
        ("Battery pack", "Voltline", "VP-300", (1, 8), False),
        ("Power supply", "Voltline", "PS-48", (1, 4), True),
        ("UPS", "Voltline", "Hold 1500", (1, 1), True),
    ],
    "Test equipment": [
        ("Oscilloscope", "Marlowe Bench", "MS-204", (1, 1), True),
        ("Multimeter", "Marlowe Bench", "MM-87", (1, 2), True),
    ],
    "Tools": [
        ("Torque driver", "Pikeworks", "TD-5", (1, 3), False),
        ("Soldering station", "Pikeworks", "SS-80", (1, 1), True),
    ],
    "Display": [
        ("Monitor", "Alderwood", "View 27", (1, 2), True),
        ("Tablet", "Alderwood", "Tab 11", (1, 1), True),
    ],
    "Audio": [
        ("Microphone", "Lumen and Co", "M-1", (1, 2), True),
    ],
    "Other": [
        ("Tripod", "Pikeworks", "TP-2", (1, 6), False),
        ("Equipment cart", "Pikeworks", "Cart L", (1, 2), False),
    ],
}

CATEGORY_WEIGHTS = {
    "Compute": 16, "Camera": 30, "Sensor": 8, "Networking": 9, "Power": 9,
    "Test equipment": 5, "Tools": 6, "Display": 8, "Audio": 3, "Other": 6,
}

STATUS_WEIGHTS = {
    "In service": 46, "In storage": 36, "Testing": 2, "Needs repair": 3,
    "Out for repair": 1, "In transit": 1, "Missing": 1,
    "Returned to vendor": 5, "Retired": 4, "Unverified": 1,
}


def pick(rng, weights):
    names = list(weights)
    return rng.choices(names, weights=[weights[n] for n in names])[0]


def site_for(rng, status):
    if status == "Returned to vendor" or status == "Out for repair":
        return "Vendor"
    if status in ("In storage", "Retired"):
        return rng.choices(["Offsite storage", "Main lab", "Annex"], weights=[55, 35, 10])[0]
    return rng.choices(["Main lab", "Annex"], weights=[78, 22])[0]


def make_rows():
    rng = random.Random(SEED)
    rows = []
    for n in range(1, ROWS + 1):
        category = pick(rng, CATEGORY_WEIGHTS)
        item, brand, model, (qmin, qmax), has_serial = rng.choice(CATALOG[category])
        status = pick(rng, STATUS_WEIGHTS)
        site = site_for(rng, status)
        location = rng.choice(LISTS["location"][site])
        qty = rng.randint(qmin, qmax)
        serial = f"{model.replace(' ', '')[:2].upper()}{rng.randint(100000, 999999)}" if has_serial else "N/A"

        # Verification history: some never checked, some stale, some recent.
        roll = rng.random()
        if roll < 0.30:
            verified, verified_by = "", ""
        else:
            days_ago = rng.randint(91, 240) if roll < 0.55 else rng.randint(0, 90)
            verified = (AS_OF - timedelta(days=days_ago)).isoformat()
            verified_by = rng.choice(["Auditor A", "Auditor B", "Auditor C"])

        installed = (AS_OF - timedelta(days=rng.randint(120, 900))).isoformat()
        owner = "" if rng.random() < 0.12 else rng.choice(LISTS["owner"])

        rows.append({
            "asset_id": f"EQ-{n:04d}", "category": category, "item": item,
            "manufacturer": brand, "model": model, "serial": serial, "qty": qty,
            "status": status, "site": site, "location": location, "owner": owner,
            "install_date": installed, "last_verified": verified,
            "verified_by": verified_by, "notes": "",
        })

    # Problems a real tracker collects over time. Each one is planted on
    # purpose so the audit has something to find.
    with_serial = [r for r in rows if r["serial"] != "N/A"]
    for r in rng.sample(with_serial, 17):
        r["serial"] = ""                                   # serial never recorded
    donors = rng.sample([r for r in with_serial if r["serial"]], 12)
    for a, b in zip(donors[:6], donors[6:]):
        b["serial"] = a["serial"]                          # same serial on two rows
        b["notes"] = "Possible double entry"
    for r in rng.sample(rows, 5):
        r["site"], r["location"] = "", ""                  # nobody knows where it is
    for r in rng.sample([r for r in rows if r["site"]], 9):
        r["location"] = ""                                 # site known, spot unknown
    typos = [("status", "In-Service"), ("site", "Main Lab Bldg"),
             ("category", "Camara"), ("site", "Storage (offsite)")]
    for r, (field, value) in zip(rng.sample([r for r in rows if r["site"]], 4), typos):
        r[field] = value                                   # typed by hand, not picked
    return rows


def main():
    out = Path(__file__).parent / "data"
    out.mkdir(exist_ok=True)
    rows = make_rows()
    with open(out / "inventory.csv", "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    (out / "lists.json").write_text(json.dumps({"as_of": AS_OF.isoformat(), **LISTS}, indent=2))
    print(f"wrote {len(rows)} rows to {out / 'inventory.csv'}")


if __name__ == "__main__":
    main()
