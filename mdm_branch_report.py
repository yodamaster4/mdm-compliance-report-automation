import os
import re
import pandas as pd
import win32com.client as win32
from rapidfuzz.distance import Levenshtein
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook

# ==========================================
# CONFIGURATION
# ==========================================
SOURCE_FILE = "Monthly Employee Report.xlsx"
OUTPUT_DIR = "./Generated_Branch_Reports"
DEFAULT_BRANCH_COUNT = 10  # Used only to generate a starter Branch_Config.xlsx
CONFIG_FILE = "Branch_Config.xlsx"  # Maps Branch Number to Branch Name & Recipient Emails

# Set to True to send immediately; False will create Outlook drafts / display them
AUTO_SEND = False  

# Nickname dictionary. Deliberately excludes nicknames that could point to more
# than one formal name (e.g. "Alex" -> Alexander/Alexandra/Alexis, "Sam" -> Samuel/
# Samantha, "Pat" -> Patrick/Patricia) since forcing a single guess there risks a
# WRONG match rather than fixing a missed one. Those cases are instead handled by
# the unique-last-name fallback below, which only matches when there's no ambiguity.
# Note: earlier duplicate dict keys silently only kept the last value -- e.g. "alex"
# was defined twice and only mapped to "alexander", "steve" was defined three times
# and ended up mapping to itself (a no-op), and "becky" ended up not mapping to
# "rebecca" at all. This version has no duplicate keys.
NICKNAMES = {
    # Male
    "mike": "michael", "mikey": "michael", "mick": "michael", "mickey": "michael",
    "matt": "matthew", "matty": "matthew",
    "tony": "anthony",
    "joe": "joseph", "joey": "joseph",
    "chuck": "charles", "charlie": "charles",
    "jeff": "jeffrey",
    "brad": "bradley",
    "chris": "christopher",
    "rob": "robert", "robby": "robert", "bob": "robert", "bobby": "robert",
    "bill": "william", "will": "william", "billy": "william", "willy": "william",
    "greg": "gregory", "gregg": "gregory",
    "wes": "wesley",
    "steve": "steven", "stephen": "steven",  # unify spelling variants to one canonical
    "josh": "joshua",
    "zach": "zachary", "zack": "zachary",
    "tom": "thomas", "tommy": "thomas",
    "TJ": "thomas",
    "lenny": "leonard", "len": "leonard",
    "drew": "andrew",
    "nick": "nicholas", "nicky": "nicholas",
    "ron": "ronald", "ronnie": "ronald",
    "ed": "edward", "eddie": "edward",
    "ray": "raymond",
    "sam": "samuel",
    "fred": "frederick", "freddie": "frederick",
    "ken": "kenneth", "kenny": "kenneth",
    "tim": "timothy", "timmy": "timothy",
    "jim": "james", "jimmy": "james",
    "dick": "richard", "rich": "richard", "richie": "richard", "rick": "richard", "ricky": "richard",
    "gabe": "gabriel",
    "zeke": "ezekiel",
    "abe": "abraham",
    "hank": "henry",
    "lou": "louis", "louie": "louis",
    "marty": "martin",
    "russ": "russell",
    "stan": "stanley",
    "walt": "walter",
    "wally": "wallace",
    "woody": "woodrow",
    "vince": "vincent", "vinny": "vincent", "vinnie": "vincent",
    "manny": "manuel",
    "gus": "augustus",
    "art": "arthur", "artie": "arthur",
    "ben": "benjamin", "benny": "benjamin",
    "jack": "john", "johnny": "john",
    "pete": "peter", "petey": "peter",
    "phil": "philip", "phillip": "philip",  # unify spelling variants
    "dave": "david", "davey": "david",
    "dan": "daniel", "danny": "daniel",
    "frank": "francis", "frankie": "francis",
    "larry": "lawrence",
    "harry": "harold",
    "jerry": "gerald",

    # Female
    "becky": "rebecca",
    "deb": "deborah", "debbie": "deborah",
    "liz": "elizabeth", "beth": "elizabeth", "betty": "elizabeth", "libby": "elizabeth", "betsy": "elizabeth",
    "kathy": "katherine", "cathy": "katherine", "kate": "katherine", "katie": "katherine", "kay": "katherine",
    "kim": "kimberly",
    "jen": "jennifer", "jenny": "jennifer",
    "jess": "jessica", "jessie": "jessica",
    "abby": "abigail",
    "angie": "angela",
    "barb": "barbara", "barbie": "barbara",
    "carrie": "caroline",
    "cass": "cassandra", "cassie": "cassandra",
    "connie": "constance",
    "dot": "dorothy", "dottie": "dorothy", "dolly": "dorothy",
    "fran": "frances", "frannie": "frances",
    "gwen": "gwendolyn", "wendy": "gwendolyn",
    "jackie": "jacqueline",
    "judy": "judith",
    "laurie": "laura", "lori": "laura",
    "mandy": "amanda",
    "maggie": "margaret", "meg": "margaret", "peggy": "margaret",
    "mindy": "melinda",
    "nikki": "nicole",
    "patty": "patricia", "patti": "patricia",
    "penny": "penelope",
    "stacy": "anastasia", "staci": "anastasia",
    "sue": "susan", "susie": "susan", "suzy": "susan",
    "sylvie": "sylvia",
    "tammy": "tamara",
    "tina": "christina",
    "vicky": "victoria", "vickie": "victoria",
    "winnie": "winifred",
    "ginny": "virginia",
    "trudy": "gertrude",
}

# ==========================================
# MANUAL OVERRIDES (Known names/devices that fail fuzzy matching)
# Format: "Exact Device or Employee Name": "Branch Number"
# ==========================================
MANUAL_OVERRIDES = {
    # Example entries -- replace with your own device/employee names.
    "JDOE-LAPTOP": "1",
    "Jane Smith": "2",
    "SHOP-KIOSK-01": "3",
}

# ==========================================
# DEPARTMENT REDIRECTS
# Employees listed here are pulled OUT of their normal branch and routed to
# their department bucket instead, regardless of what branch they'd
# otherwise fuzzy-match to. Matched by parsed first/last name (same fuzzy
# logic as regular branch matching), so exact device-name formatting
# doesn't matter.
# Key = Branch_ID to use in Branch_Config.xlsx. To add a new department,
# just add another entry here -- no other code changes needed.
# ==========================================
DEPARTMENTS = {
    # Example entries -- replace with your own department rosters.
    "HR": [
        "Alex Example",
        "Jordan Sample",
    ],
    "ITDataAdmin": [
        "Taylor Placeholder",
        "Morgan Demo",
    ],
}

# ==========================================
# DEPARTMENT EMAIL COPY
# Wording used in place of the standard branch email for each department
# (looked up by the same key as DEPARTMENTS, upper-cased). Branches that
# aren't in this dict fall back to the default branch wording in main().
# ==========================================
DEPARTMENT_EMAIL_COPY = {
    "HR": {
        "intro_paragraph": (
            "It has come to our attention that a few company-issued devices belonging to "
            "HR staff are not regularly connecting for Mobile Device Management (MDM) "
            "check-ins. Attached to this email is the current list of HR employees who "
            "fall into this group."
        ),
        "summary_label": "HR Summary",
        "action_intro": (
            "To help ensure compliance and security, please review the item(s) below "
            "with your team members listed:"
        ),
        "connectivity_note": (
            "it is critical they "
            "<span style=\"background-color: yellow; color: #d32f2f; font-weight: bold;\">"
            "power on their laptop and connect to Wi-Fi (or a mobile hotspot) at least once per week.</span> "
            "We suggest a day between Tuesday and Friday since reports are gathered on Monday mornings. "
            "They must be utilizing their company-provided equipment, not older or personal devices. "
            "Regular network connectivity allows devices to:"
        ),
    },
    "ITDATAADMIN": {
        "intro_paragraph": (
            "It has come to our attention that a few company-issued devices belonging to "
            "IT Data Admin staff are not regularly connecting for Mobile Device Management "
            "(MDM) check-ins. Attached to this email is the current list of IT Data Admin "
            "employees who fall into this group."
        ),
        "summary_label": "IT Data Admin Summary",
        "action_intro": (
            "To help ensure compliance and security, please review the item(s) below "
            "with the employees listed:"
        ),
        "connectivity_note": (
            "it is critical they "
            "<span style=\"background-color: yellow; color: #d32f2f; font-weight: bold;\">"
            "power on their laptop and connect to Wi-Fi (or a mobile hotspot) at least once per week.</span> "
            "We suggest a day between Tuesday and Friday since reports are gathered on Monday mornings. "
            "They must be utilizing their company-provided equipment, not older or personal devices. "
            "Regular network connectivity allows devices to:"
        ),
    },
}

# ==========================================
# VBA NORMALIZATION & FUZZY LOGIC
# ==========================================
def clean_name(txt):
    if not isinstance(txt, str) or not txt.strip():
        return ""
    s = txt.lower().strip()
    for char in [".", "-", "_"]:
        s = s.replace(char, " ")
    s = f" {s} "
    
    # Remove common suffixes and keywords
    for token in [" jr ", " sr ", " ii ", " iii ", " iv ", " v ", " training", " test", " 2"]:
        s = s.replace(token, " ")
    
    return re.sub(r"\s+", " ", s).strip()

def normalize_first(first_name):
    fn = first_name.lower().strip()
    return NICKNAMES.get(fn, fn)

def parse_to_first_last(raw_name):
    cleaned = clean_name(raw_name)
    if not cleaned:
        return "", ""
    
    parts = re.split(r"[\s-]+", cleaned)
    if len(parts) >= 2:
        return normalize_first(parts[0]), parts[-1]
    return normalize_first(parts[0]), ""

def extract_branch_regex(raw_text):
    if not isinstance(raw_text, str):
        return None
    # Matches 'BR 1', 'BRANCH-02', 'BR17', etc.
    match = re.search(r"\b(?:BR|BRANCH)[\s-]*(\d+)", raw_text, re.IGNORECASE)
    return str(int(match.group(1))) if match else None

def first_names_match(fn1, fn2):
    n1 = normalize_first(clean_name(fn1))
    n2 = normalize_first(clean_name(fn2))
    return (n1 == n2) or (Levenshtein.distance(n1, n2) <= 1)

def last_names_match(ln1, ln2):
    l1 = clean_name(ln1)
    l2 = clean_name(ln2)
    return (l1 == l2) or (Levenshtein.distance(l1, l2) <= 2)

# Pre-parse each department's names once at startup: {"HR": [(f,l), ...], ...}
DEPARTMENTS_PARSED = {
    dept: [p for p in (parse_to_first_last(n) for n in names) if p[0]]
    for dept, names in DEPARTMENTS.items()
}


def match_department(dev_f, dev_l):
    """Runs the device's parsed name through the same match cascade used for
    branch matching, checked against every department list. Returns the
    department key (e.g. "HR") on a hit, or None."""
    for dept, parsed in DEPARTMENTS_PARSED.items():
        for f, l in parsed:
            if dev_f == f and dev_l == l:
                return dept
    for dept, parsed in DEPARTMENTS_PARSED.items():
        for f, l in parsed:
            if dev_f == f and last_names_match(dev_l, l):
                return dept
    if dev_l:
        for dept, parsed in DEPARTMENTS_PARSED.items():
            for f, l in parsed:
                if dev_l == l and first_names_match(dev_f, f):
                    return dept
    for dept, parsed in DEPARTMENTS_PARSED.items():
        for f, l in parsed:
            if first_names_match(dev_f, f) and last_names_match(dev_l, l):
                return dept
    return None


def match_device_to_branch(raw_device, hr_records):
    """
    Direct conversion of the VBA matching hierarchy:
    1. Regex for BR/BRANCH digits
    2. Exact / Nickname match
    3. Fuzzy First Name match (LevDist <= 1) & Last Name (LevDist <= 2)
    4. Last Name fallback
    5. Broad fuzzy scan
    """
    if pd.isna(raw_device):
        return "Not Found"

    raw_str = str(raw_device)
    
    # 0. Check Manual Overrides First
    if raw_str in MANUAL_OVERRIDES:
        return MANUAL_OVERRIDES[raw_str]

    # 1. Regex
    direct_br = extract_branch_regex(raw_str)
    if direct_br:
        return direct_br

    dev_f, dev_l = parse_to_first_last(raw_str)
    if not dev_f:
        return "Not Found"

    # Department redirect: these employees go to their department regardless
    # of what branch they'd otherwise match to
    dept = match_department(dev_f, dev_l)
    if dept:
        return dept
        
    # 2. Exact match on parsed names
    for hr_f, hr_l, branch in hr_records:
        if dev_f == hr_f and dev_l == hr_l:
            return branch

    # 3. First Name Bucket Fuzzy
    for hr_f, hr_l, branch in hr_records:
        if dev_f == hr_f and last_names_match(dev_l, hr_l):
            return branch

    # 4. Last Name Fallback
    if dev_l:
        for hr_f, hr_l, branch in hr_records:
            if dev_l == hr_l and first_names_match(dev_f, hr_f):
                return branch

    # 5. Broad scan
    for hr_f, hr_l, branch in hr_records:
        if first_names_match(dev_f, hr_f) and last_names_match(dev_l, hr_l):
            return branch

    return "Not Found"

# ==========================================
# MAIN EXECUTION PIPELINE
# ==========================================
def update_source_branch_numbers(source_file, sheet_updates):
    """
    Writes the computed Branch Number values back into the original source
    workbook, in place. sheet_updates is {sheet_name: pandas Series of branch
    numbers, in the same row order as read from that sheet}.
    Only the "Branch Number" column is touched -- everything else in the
    sheet (data, formatting, other columns) is left exactly as-is.
    """
    wb = load_workbook(source_file)
    for sheet_name, branch_series in sheet_updates.items():
        ws = wb[sheet_name]
 
        # Find the "Branch Number" column by header text, wherever it is
        header_col = None
        for col_idx in range(1, ws.max_column + 1):
            if str(ws.cell(row=1, column=col_idx).value).strip() == "Branch Number":
                header_col = col_idx
                break
 
        if header_col is None:
            print(f"Warning: 'Branch Number' column not found in '{sheet_name}', skipping.")
            continue
 
        for i, val in enumerate(branch_series, start=2):  # row 2 = first data row
            ws.cell(row=i, column=header_col, value=val)
 
    wb.save(source_file)

def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    
    print("Reading Excel sheets...")
    xls = pd.ExcelFile(SOURCE_FILE)
    
    # Load sheet names dynamically
    ee_sheet = [s for s in xls.sheet_names if "Monthly EE Data" in s][0]
    inact_sheet = [s for s in xls.sheet_names if "Long Inactivity" in s][0]
    loc_sheet = [s for s in xls.sheet_names if "Location Fix" in s][0]

    df_hr = pd.read_excel(xls, sheet_name=ee_sheet)
    df_inact = pd.read_excel(xls, sheet_name=inact_sheet)
    df_loc = pd.read_excel(xls, sheet_name=loc_sheet)

    # Clean HR Data into memory list: [(first_name, last_name, branch_str), ...]
    hr_records = []
    for _, row in df_hr.iterrows():
        emp_name = str(row.iloc[0]) # Column A
        branch_val = str(row.iloc[1]).strip() # Column B
        f, l = parse_to_first_last(emp_name)
        if f and l:
            # Normalize branch format (e.g., '1.0' -> '1')
            if branch_val.replace('.0', '').isdigit():
                branch_val = str(int(float(branch_val)))
            hr_records.append((f, l, branch_val))

    print("Matching branch numbers across sheets...")
    # Column A is Device Name in both sheets
    df_inact['Branch Number'] = df_inact.iloc[:, 0].apply(lambda x: match_device_to_branch(x, hr_records))
    df_loc['Branch Number'] = df_loc.iloc[:, 0].apply(lambda x: match_device_to_branch(x, hr_records))
    
    print("Writing Branch Number values back into source workbook...")
    update_source_branch_numbers(SOURCE_FILE, {
        inact_sheet: df_inact['Branch Number'],
        loc_sheet: df_loc['Branch Number'],
    })
    
    # --- DIAGNOSTIC PRINT ---
    missing_inact = df_inact[df_inact['Branch Number'] == 'Not Found'].iloc[:, 0].tolist()
    missing_loc = df_loc[df_loc['Branch Number'] == 'Not Found'].iloc[:, 0].tolist()
    
    #REMOVE THIS BEFORE FINAL
    print("\n--- UNMATCHED / MISSED AUDIT ---")
    unmatched_inact = df_inact[df_inact['Branch Number'] == 'Not Found']
    unmatched_loc = df_loc[df_loc['Branch Number'] == 'Not Found']
    
    print(f"Long Inactivity 'Not Found' count: {len(unmatched_inact)}")
    print(unmatched_inact.iloc[:, 0].tolist())
    
    print(f"\nLocation Fix 'Not Found' count: {len(unmatched_loc)}")
    print(unmatched_loc.iloc[:, 0].tolist())
    print("--------------------------------\n")
    #REMOVE END


    # Load or generate Branch Config
    if os.path.exists(CONFIG_FILE):
        config_df = pd.read_excel(CONFIG_FILE)
    else:
        # Fallback default configuration (DEFAULT_BRANCH_COUNT placeholder branches)
        config_df = pd.DataFrame([
            {"Branch_ID": str(i), "Branch_Name": f"Branch_{i}", "Recipients": "manager@company.com", "CC_Recipients": "manager@company.com"}
            for i in range(1, DEFAULT_BRANCH_COUNT + 1)
        ])
        config_df.to_excel(CONFIG_FILE, index=False)
        print(f"Generated default '{CONFIG_FILE}'. Please populate actual branch names & emails.")

    # Start Outlook COM dispatch
    outlook = win32.Dispatch("Outlook.Application")

    print("\nSplitting files and drafting/sending emails...")
    for _, cfg in config_df.iterrows():
        br_id = str(cfg['Branch_ID']).replace('.0', '').strip()
        br_name = str(cfg['Branch_Name']).strip()
        recipients = str(cfg['Recipients']).strip()

        # Filter both sheets for this specific branch
        b_inact = df_inact[df_inact['Branch Number'].astype(str) == br_id]
        b_loc = df_loc[df_loc['Branch Number'].astype(str) == br_id]
        
        # 1. Sort both DataFrames alphabetically by Device / Employee Name (Column A)
        b_inact = b_inact.sort_values(by=b_inact.columns[0], ascending=True)
        b_loc = b_loc.sort_values(by=b_loc.columns[0], ascending=True)
        
        # 2. Slice columns to exact required width
        # Long Inactivity: 6 columns (A-F), Location Fix: 7 columns (A-G)
        b_inact_export = b_inact.iloc[:, :6]
        b_loc_export = b_loc.iloc[:, :7]

        # Skip if branch has zero entries across both categories
        if b_inact.empty and b_loc.empty:
            print(f"Skipping {br_name} (Branch {br_id}): No matching devices found.")
            continue

        # Save Single branch report branch-specific file (e.g., "Branch_1 Devices.xlsx")
        report_filename = f"{br_name} Devices.xlsx"
        report_path = os.path.abspath(os.path.join(OUTPUT_DIR, report_filename))

        # Write BOTH filtered sheets into this single workbook
        with pd.ExcelWriter(report_path, engine='openpyxl') as writer:
            b_inact_export.to_excel(writer, sheet_name="Long Inactivity", index=False)
            b_loc_export.to_excel(writer, sheet_name="Location Fix", index=False)
            
            wb = writer.book

            # Define Blue Header Styling
            header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")  # Corporate Dark Blue
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")                   # White Bold Text
            header_align = Alignment(horizontal="center", vertical="center")
            
            # Yellow highlight fill for Location Fix rows
            yellow_fill = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid") # Standard Excel Yellow
            red_font = Font(name="Calibri", size=11, color="FF0000", bold="TRUE") # Red text for older OS versions

            # Apply formatting to both sheets
            for ws_name in ["Long Inactivity", "Location Fix"]:
                ws = wb[ws_name]

                # Freeze Top Row (Row 1)
                ws.freeze_panes = "A2"

                # Enable AutoFilter on full data range
                ws.auto_filter.ref = ws.dimensions

                # Format Header Row (Row 1) with Blue Fill & White Font
                for col_idx in range(1, ws.max_column + 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = header_align
                    
                # Specific formatting for Location Fix sheet
                if ws_name == "Location Fix":
                    # Highlight rows/cells in yellow (e.g., highlighting Column A or the whole row)
                    for row_idx in range(2, ws.max_row + 1):
                        # Option A: Highlight just Column A (Name), or Option B: Highlight all cells in the row
                        for col_idx in range(1, ws.max_column + 1):
                            ws.cell(row=row_idx, column=col_idx).fill = yellow_fill
                            
                # Column D (Location Service Status): if "Disabled", make it red bold font
                    # (applied on top of the yellow fill above, same as the OS version rule)
                    for row_idx in range(2, ws.max_row + 1):
                        cell_d = ws.cell(row=row_idx, column=4)  # Column D
                        val_str = str(cell_d.value or '').strip()
                        if val_str.lower() == "disabled":
                            cell_d.font = red_font
                            
                # Check Column C (OS Version) for versions older than 26 across both sheets
                # Assuming Column C is index 3 (Column letter 'C')
                for row_idx in range(2, ws.max_row + 1):
                    cell_c = ws.cell(row=row_idx, column=3) # Column C
                    val_str = str(cell_c.value or '')
                    
                    # Extract only the leading dotted version number (e.g. "26.5" out of
                    # "26.5 (20F66)"), so a build number in parentheses doesn't get
                    # misread as a bogus third version component.
                    match = re.search(r'(\d+(?:\.\d+){0,2})', val_str)
                    if match:
                        try:
                            # Convert found digits into a tuple of integers for accurate semantic comparison
                            # e.g., "26.5.1" becomes (26, 5, 1)
                            nums = [int(n) for n in match.group(1).split('.')]
                            while len(nums) < 3:
                                nums.append(0)
                                
                            version_tuple = tuple(nums[:3])
                            
                            # Target threshold: 26.5.2
                            target_threshold = (26, 5, 3)
                            
                            # If the device's version tuple is less than (26, 5, 3), make it red
                            if version_tuple < target_threshold:
                                cell_c.font = red_font
                                
                        except ValueError:
                            pass            

                # Auto-adjust column widths for clean readability
                for col in ws.columns:
                    col_letter = get_column_letter(col[0].column)
                    max_len = max(len(str(cell.value or '')) for cell in col)
                    ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
                     
        # Department rows (HR, ITDataAdmin, ...) get their own tone/wording
        # since they're a named list of individuals, not a branch full of technicians
        dept_key = br_id.strip().upper()
        is_department_email = dept_key in DEPARTMENT_EMAIL_COPY

        # Read recipient and CC details from config row
        recipients = str(cfg['Recipients']).strip()
         
        # Optional: check if your config has a CC column, otherwise leave blank
        cc_recipients = str(cfg['CC_Recipients']).strip() if 'CC_Recipients' in cfg and pd.notna(cfg['CC_Recipients']) else ""
         
        # Build and send/display email
        mail = outlook.CreateItem(0)
        mail.To = recipients
        mail.Importance = 2  # 0 = Low, 1 = Normal, 2 = High
        if cc_recipients and cc_recipients.lower() != "nan":
            mail.CC = cc_recipients
        mail.Subject = f"Company Issued Devices Not used within 7 days - Weekly Report for {br_name}"
         
        # 1. Attach the single combined Excel report
        mail.Attachments.Add(report_path)

        # 2. Attach Image 1 (Settings App Icon)
        icon_path = os.path.abspath("settings_icon.png")
        if os.path.exists(icon_path):
            img_att1 = mail.Attachments.Add(icon_path)
            img_att1.PropertyAccessor.SetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3712001F", 
                "settings_icon"
            )

        # 3. Attach Image 2 (MaaS360 Location Always Screenshot)
        loc_img_path = os.path.abspath("location_always.png")
        if os.path.exists(loc_img_path):
            img_att2 = mail.Attachments.Add(loc_img_path)
            img_att2.PropertyAccessor.SetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3712001F", 
                "location_always"
            )

        dept_copy = DEPARTMENT_EMAIL_COPY.get(dept_key)
        if dept_copy:
            intro_paragraph = dept_copy["intro_paragraph"]
            summary_label = dept_copy["summary_label"]
            action_intro = dept_copy["action_intro"]
            connectivity_note = dept_copy["connectivity_note"]
        else:
            intro_paragraph = (
                "It has come to our attention that some technicians are not regularly using or "
                "connecting their company-issued devices, causing them to miss critical Mobile "
                "Device Management (MDM) check-ins. Attached to this email, you will find a workbook with two lists "
                "of employees in your region, branch, or department who fall into this group."
            )
            summary_label = f"Branch Summary for {br_name}"
            action_intro = (
                "To help ensure compliance, security, and smooth operations, please review the "
                "two urgent action items below with your teams:"
            )
            connectivity_note = (
                "it is critical they "
                "<span style=\"background-color: yellow; color: #d32f2f; font-weight: bold;\">"
                "power on their laptops and connect to Wi-Fi (or a mobile hotspot) at least once per week.</span> "
                "We suggest a day between Tuesday and Friday since reports are gathered on Monday mornings. "
                "They must be utilizing their company-provided equipment, not their older or personal devices. "
                "Regular network connectivity allows devices to:"
            )

        mail.HTMLBody = f"""
        <div style="font-family: Calibri, Arial, sans-serif; font-size: 12pt; color: #000000; line-height: 1.4;">
            <p>Good Morning,</p>
            
            <p>{intro_paragraph}</p>

            <div style="background-color: #f2f4f7; border-left: 4px solid #0056b3; padding: 10px 14px; margin: 12px 0;">
                <strong>{summary_label}:</strong>
                <ul style="margin: 6px 0 0 0; padding-left: 20px;">
                    <li><strong>Long Inactivity count:</strong> {len(b_inact)}</li>
                    <li><strong>Location Fix count:</strong> {len(b_loc)}</li>
                </ul>
            </div>
            
            <p>{action_intro}</p>
            
            <p><strong>1. Device Connectivity & Weekly Check-Ins</strong><br>
            Many devices are falling out of compliance simply because they are turned off or not connected to the internet. Please remind {"the employees above" if is_department_email else "your technicians"} that {connectivity_note}</p>
            
            <ul style="margin-top: 4px; margin-bottom: 12px;">
                <li>Receive and install critical Antivirus updates</li>
                <li>Apply necessary Operating System and security patches</li>
                <li>Stay aligned with company IT policies and compliance requirements</li>
            </ul>
            
            <p><strong>2. MaaS360 Location Services Settings (iPads and iPhones)</strong><br>
            Additionally, we have identified a list of company devices with incorrect MaaS360 settings. Specifically, <span style="color: #d32f2f; font-weight: bold;">iOS updates</span> <span style="color: #d32f2f;">are</span> <span style="color: #d32f2f; font-weight: bold;">NOT</span> being installed and the <strong>location services are turned off</strong> or not set to "Always."</p>
            
            <p>Employees highlighted in <span style="background-color: yellow; font-weight: bold;">YELLOW</span> on the attached list <span style="color: #d32f2f; font-weight: bold;">NEED</span> to correct these settings immediately or reach out to ITHELP for assistance. Please direct them to follow these standard work instructions:</p>
            
            <ul style="margin-top: 4px; margin-bottom: 12px;">
                <li>Open the MaaS360 application from the home screen. If any prompts appear, select <strong>"Allow"</strong> for notifications and <strong>"Always"</strong> for location services.</li>
                <li>
                    If no prompts appear, open the main iPad <strong>"Settings" app</strong>.<br>
                    <img src="cid:settings_icon" width="36" height="36" style="margin-top: 6px; border-radius: 8px;" alt="Settings App Icon">
                </li>
                <li>Scroll down the left pane and select <strong>"Apps &gt; MaaS360"</strong>.</li>
                <li>
                    At the very top of the right pane, tap <strong>"Location"</strong> and set it to <strong>"Always"</strong>.<br>
                    <img src="cid:location_always" width="320" style="margin-top: 8px; border: 1px solid #d0d7de; border-radius: 6px;" alt="MaaS360 Location Always Setting">
                </li>
            </ul>
            
            <p>Keeping all company devices current and correctly configured is essential to maintaining our security standards and protecting both company and customer data.</p>
            
            <p>Thank you for your prompt attention, support, and cooperation in addressing {"this with the employees listed" if is_department_email else "these items with your teams"}. Please let us know if you have any questions.</p>
        </div>
        """

        if AUTO_SEND:
            mail.Send()
            print(f"? Sent report for {br_name} (Branch {br_id}) -> {recipients}")
        else:
            mail.Display()
            print(f"?? Displayed draft for {br_name} (Branch {br_id})")

    print("\nProcess finished successfully.")

if __name__ == "__main__":
    main()
