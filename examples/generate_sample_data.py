"""Generate fake sample data for mdm_branch_report.py.

Creates two workbooks in the output directory (the current directory by
default):

  Monthly Employee Report.xlsx  - sample MDM export with the
                                  "Monthly EE Data", "Long Inactivity" and
                                  "Location Fix" sheets
  Branch_Config.xlsx            - sample branch/department recipient config

All names, devices and email addresses are fictional. Emails use the
reserved example.com domain.

Usage:
    python examples/generate_sample_data.py [output_dir]
"""

import os
import sys

import pandas as pd

SOURCE_FILE = "Monthly Employee Report.xlsx"
CONFIG_FILE = "Branch_Config.xlsx"

# Employee roster: (employee name, branch)
EMPLOYEES = [
    ("Michael Exampleton", 1),
    ("Rebecca Sampleton", 1),
    ("Christopher Placeholder", 2),
    ("Jennifer Demoville", 2),
    ("William Fakeson", 3),
    ("Elizabeth Mockley", 3),
    ("David Testwell", 4),
    ("Susan Dummyfield", 4),
    ("Alex Example", 2),      # HR staff, redirected to the HR department bucket
    ("Jordan Sample", 3),    # HR staff
    ("Taylor Placeholder", 1),  # IT Data Admin staff
    ("Morgan Demo", 4),      # IT Data Admin staff
]

# Long Inactivity: devices not checking in recently
LONG_INACTIVITY = [
    # Device Name, Platform, OS Version, Last Check-in, Days Inactive
    ("Mike Exampleton", "Windows", "10.0.19045", "2026-11-20", 21),
    ("BR1-KIOSK-02", "iOS", "26.5.3 (22F77)", "2026-11-18", 23),
    ("Chris Placeholder", "iOS", "18.6.1", "2026-11-25", 16),
    ("Jenny Demoville", "Windows", "10.0.22631", "2026-11-22", 19),
    ("Bill Fakeson", "iOS", "26.6", "2026-11-27", 14),
    ("Liz Mockley", "Windows", "10.0.19045", "2026-11-15", 26),
    ("Dave Testwell Jr.", "iOS", "26.5.2", "2026-11-24", 17),
    ("Susie Dummyfield", "Windows", "10.0.22631", "2026-11-26", 15),
    ("Jordan Sample", "Windows", "10.0.19045", "2026-11-21", 20),
    ("Morgan Demo", "iOS", "26.5.3", "2026-11-19", 22),
    ("JDOE-LAPTOP", "Windows", "10.0.19045", "2026-11-23", 18),  # manual override
    ("Unknown Device 7", "iOS", "17.5", "2026-11-10", 31),        # stays "Not Found"
]

# Location Fix: iOS devices with location services off / outdated
LOCATION_FIX = [
    # Device Name, Platform, OS Version, Location Service Status, Model, Last Check-in
    ("Rebecca Sampleton", "iOS", "18.6.1", "Disabled", "iPad", "2026-12-08"),
    ("BRANCH-02 Tablet", "iOS", "26.5.3", "While Using", "iPad", "2026-12-09"),
    ("Jennifer Demoville", "iOS", "26.6.1", "Disabled", "iPhone", "2026-12-10"),
    ("Elizabeth Mockley", "iOS", "17.7", "Never", "iPhone", "2026-12-07"),
    ("David Testwell", "iOS", "26.5.3", "While Using", "iPad", "2026-12-10"),
    ("Alex Example", "iOS", "18.5", "Disabled", "iPhone", "2026-12-09"),
    ("Taylor Placeholder", "iOS", "26.5.1", "Never", "iPad", "2026-12-08"),
    ("SHOP-KIOSK-01", "iOS", "26.6", "Disabled", "iPad", "2026-12-06"),  # manual override
]

BRANCH_CONFIG = [
    # Branch_ID, Branch_Name, Recipients, CC_Recipients
    ("1", "Branch_1", "branch1.manager@example.com", "it.support@example.com"),
    ("2", "Branch_2", "branch2.manager@example.com", "it.support@example.com"),
    ("3", "Branch_3", "branch3.manager@example.com", "it.support@example.com"),
    ("4", "Branch_4", "branch4.manager@example.com", "it.support@example.com"),
    ("HR", "HR Department", "hr.manager@example.com", "it.support@example.com"),
    ("ITDataAdmin", "IT Data Admin", "itdataadmin.lead@example.com", "it.support@example.com"),
]


def main():
    out_dir = sys.argv[1] if len(sys.argv) > 1 else "."
    os.makedirs(out_dir, exist_ok=True)

    df_ee = pd.DataFrame(EMPLOYEES, columns=["Employee Name", "Branch"])

    df_inact = pd.DataFrame(
        LONG_INACTIVITY,
        columns=["Device Name", "Platform", "OS Version", "Last Check-in", "Days Inactive"],
    )
    df_inact["Branch Number"] = ""  # filled in by the report script

    df_loc = pd.DataFrame(
        LOCATION_FIX,
        columns=[
            "Device Name", "Platform", "OS Version",
            "Location Service Status", "Model", "Last Check-in",
        ],
    )
    df_loc["Branch Number"] = ""  # filled in by the report script

    source_path = os.path.join(out_dir, SOURCE_FILE)
    with pd.ExcelWriter(source_path, engine="openpyxl") as writer:
        df_ee.to_excel(writer, sheet_name="Monthly EE Data", index=False)
        df_inact.to_excel(writer, sheet_name="Long Inactivity", index=False)
        df_loc.to_excel(writer, sheet_name="Location Fix", index=False)

    config_path = os.path.join(out_dir, CONFIG_FILE)
    df_cfg = pd.DataFrame(
        BRANCH_CONFIG,
        columns=["Branch_ID", "Branch_Name", "Recipients", "CC_Recipients"],
    )
    df_cfg.to_excel(config_path, index=False)

    print(f"Wrote {source_path}")
    print(f"Wrote {config_path}")


if __name__ == "__main__":
    main()
