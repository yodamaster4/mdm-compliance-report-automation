# MDM Compliance Report Automation

A Python script that turns a monthly MDM (mobile device management) device export into a separate, formatted Excel report for each branch, then prepares an Outlook email to each branch manager with that report attached. It replaces the manual work of sorting inactive devices by branch and writing follow-up emails every week.

## Problem

Company-issued laptops, iPads and iPhones are managed through IBM MaaS360. Devices that stay powered off or offline miss MDM check-ins, so they don't receive antivirus updates, OS patches or policy changes. iOS devices with location services turned off or not set to "Always" also stop updating correctly.

Each week, IT reviews the export and has to:

1. Work out which branch each flagged device belongs to. Device names are usually the employee's name, but they are often written as nicknames, misspelled, or formatted as `FIRST-LAST` or `BR3-...`.
2. Split the flagged devices into one report per branch.
3. Email each branch manager with the report and instructions for the users.

This script automates all three steps.

## Features

- Reads a single Excel export with the employee roster, the "Long Inactivity" list and the "Location Fix" list.
- Matches each device to a branch by device name, using branch codes, a nickname map, fuzzy name matching, manual overrides and department redirects (see [How matching works](#how-matching-works)).
- Writes the matched branch number back into the source workbook's `Branch Number` column, leaving all other data and formatting unchanged.
- Prints an audit list of device names that could not be matched (`Not Found`) so they can be reviewed or added to the overrides.
- Creates one workbook per branch in `Generated_Branch_Reports/`, named `<Branch_Name> Devices.xlsx`, with a "Long Inactivity" sheet and a "Location Fix" sheet.
- Formats each report: dark blue header row, frozen header, AutoFilter, alphabetical sorting and auto-sized columns. Location Fix rows are highlighted yellow, "Disabled" location service values are shown in red bold, and OS versions older than the configured minimum are shown in red.
- Skips branches that have no flagged devices.
- Builds an HTML Outlook email for each branch with the report attached and a summary of the Long Inactivity and Location Fix counts. The email includes step-by-step MaaS360 check-in and iOS location settings instructions, and inline images if `settings_icon.png` and `location_always.png` are present in the script folder.
- Supports department groups (for example HR) that receive their own report and email wording instead of being included in their branch.
- Reads recipients and CC recipients from `Branch_Config.xlsx`. If that file doesn't exist, the script creates a template with placeholder `@company.com` addresses.
- **Safety default:** emails are opened as Outlook drafts for review (`AUTO_SEND = False`). Nothing is sent unless `AUTO_SEND` is set to `True`.

## How matching works

Each device name in column A of the "Long Inactivity" and "Location Fix" sheets is matched in this order. The first rule that matches wins:

1. **Manual overrides.** If the device name exactly matches a key in `MANUAL_OVERRIDES`, the configured branch is used. This covers shared devices, kiosks and names that can't be matched reliably.
2. **Branch code in the device name.** A pattern such as `BR 1`, `BR17` or `BRANCH-02` assigns the device directly to that branch number.
3. **Name parsing.** The device name is lower-cased, punctuation (`.`, `-`, `_`) is removed, and suffixes or notes such as `jr`, `sr`, `ii`, `training` or `test` are stripped. The first word is treated as the first name and the last word as the last name. First names are mapped through the `NICKNAMES` dictionary (for example `mike` to `michael`, `becky` to `rebecca`). Nicknames that could map to more than one formal name are deliberately left out to avoid wrong matches.
4. **Department redirects.** If the parsed name matches someone listed under `DEPARTMENTS`, the device is assigned to that department's ID (for example `HR`) instead of a branch.
5. **Roster matching.** The parsed name is compared with the employee roster ("Monthly EE Data" sheet) through a cascade:
   - exact first and last name,
   - exact first name, with the last name within a Levenshtein distance of 2,
   - exact last name, with the first name within a Levenshtein distance of 1,
   - first name within 1 and last name within 2.

   First names are compared after nickname normalization. Edit distances are calculated with [rapidfuzz](https://github.com/rapidfuzz/RapidFuzz).
6. If nothing matches, the device is marked `Not Found` and listed in the console audit output.

## Requirements

- Windows (the email step uses the Outlook desktop application through COM)
- Microsoft Outlook desktop, installed and configured with a mail profile
- Python 3.10 or newer
- Python packages listed in `requirements.txt`: pandas, openpyxl, rapidfuzz, pywin32

## Setup

```powershell
git clone https://github.com/yodamaster4/mdm-compliance-report-automation.git
cd mdm-compliance-report-automation
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Then place these files in the same folder as `mdm_branch_report.py`:

- `Monthly Employee Report.xlsx`: the MDM export (see [Input workbook format](#input-workbook-format))
- `Branch_Config.xlsx`: branch names and recipients (see [Configuration file](#configuration-file))
- Optional: `settings_icon.png` and `location_always.png`, embedded inline in the email instructions

To try the script with fake data, generate sample workbooks first:

```powershell
python examples/generate_sample_data.py .
```

## Configuration

Settings at the top of `mdm_branch_report.py`:

| Setting | Default | Description |
| --- | --- | --- |
| `SOURCE_FILE` | `"Monthly Employee Report.xlsx"` | Input export workbook. |
| `OUTPUT_DIR` | `"./Generated_Branch_Reports"` | Folder for the per-branch reports. |
| `CONFIG_FILE` | `"Branch_Config.xlsx"` | Branch and recipient configuration. |
| `AUTO_SEND` | `False` | `False` opens each email as a draft for review. `True` sends immediately. |
| `MANUAL_OVERRIDES` | example entries | Exact device or employee name to branch number. |
| `DEPARTMENTS` | example entries | Department ID to list of employee names that should be reported separately. |
| `NICKNAMES` | built-in list | Nickname to formal first name. |

The example entries in `MANUAL_OVERRIDES` and `DEPARTMENTS` are placeholders. Replace them with your own.

### Configuration file

`Branch_Config.xlsx` has one row per branch or department, with these columns:

| Column | Description |
| --- | --- |
| `Branch_ID` | Branch number (for example `1`) or department key (for example `HR`, `ITDataAdmin`). Must match the branch values in the roster. |
| `Branch_Name` | Name used in the report file name and email subject (for example `Branch_1`). |
| `Recipients` | To addresses, separated by semicolons. |
| `CC_Recipients` | CC addresses, separated by semicolons. May be left blank. |

Example:

| Branch_ID | Branch_Name | Recipients | CC_Recipients |
| --- | --- | --- | --- |
| 1 | Branch_1 | branch1.manager@example.com | it.support@example.com |
| 2 | Branch_2 | branch2.manager@example.com | it.support@example.com |
| HR | HR Department | hr.manager@example.com | it.support@example.com |

Department rows use the department key from `DEPARTMENTS` as their `Branch_ID`.

## Input workbook format

The input is one Excel workbook. Sheets are found by name, so the sheet names only need to contain these phrases:

| Sheet name contains | Contents |
| --- | --- |
| `Monthly EE Data` | Employee roster. Column A is the employee name, column B is the branch number. |
| `Long Inactivity` | Devices that have not checked in recently. Column A is the device name. Columns A-F are copied to the branch report, and column C is treated as the OS version. |
| `Location Fix` | iOS devices with location or update issues. Column A is the device name. Columns A-G are copied to the branch report, column C is treated as the OS version, and column D is treated as the location service status. |

The "Long Inactivity" and "Location Fix" sheets need a column headed `Branch Number`. The script fills it in. If the column is missing, the script prints a warning and skips writing to that sheet. `examples/generate_sample_data.py` creates a workbook in this format with fictional data.

## Usage

1. Save the latest export as `Monthly Employee Report.xlsx` in the script folder.
2. Check that `Branch_Config.xlsx` has the right recipients.
3. Leave `AUTO_SEND = False` so emails open as drafts.
4. Run:

   ```powershell
   python mdm_branch_report.py
   ```

5. Review the "UNMATCHED / MISSED AUDIT" output. Add any unmatched devices to `MANUAL_OVERRIDES` if needed.
6. Review each Outlook draft, then send it manually.

> **Safety note:** `AUTO_SEND` defaults to `False`, so the script only displays drafts. Setting it to `True` sends an email to every branch with flagged devices without any further confirmation.

The script updates the `Branch Number` column in the source workbook in place, so keep a copy of the original export if you need it.

## Project structure

```
.
├── mdm_branch_report.py            # Main script
├── examples/
│   └── generate_sample_data.py     # Creates fake sample input and config workbooks
├── requirements.txt
├── LICENSE
└── README.md
```

## Skills demonstrated

- Python automation for a recurring IT operations task
- Data processing with pandas and Excel file handling with openpyxl
- Fuzzy string matching (Levenshtein distance) and rule-based name normalization
- Automating Microsoft Outlook through COM (pywin32), including attachments and inline images
- HTML email formatting
- MDM compliance follow-up with IBM MaaS360 device data

## Privacy

This repository contains no real employee, company or recipient data. The names in the script and in the sample data generator are placeholders, and the sample email addresses use the reserved `example.com` domain. Input exports, `Branch_Config.xlsx` and generated reports are excluded by `.gitignore`.

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE).
