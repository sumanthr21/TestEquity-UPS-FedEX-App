"""Central settings. Edit this file when the team, task types or result labels change."""

# Path of the master workbook inside the repo
MASTER_PATH = "master/Equity_OS_Quotes_Master.xlsx"
QUOTE_SHEET = "Quote"

# Exact agent names as they appear in the master (Quote!E:E) and in the summary tabs
AGENTS = ["Mark Aldrian Castardo", "Randhel Bania"]

# Task names (written to Quote!F and Quote!J). Add new tasks here.
TASKS = ["Follow-up Email"]

# Result labels already used in the master (Quote!L). Unknown ones raise a WARNING, not an error.
RESULTS = ["No Reply", "Order Received", "Escalation", "For Escalation", "Quote Cancelled"]

# Header aliases found in the agents' EOD files (case-insensitive)
HEADER_ALIASES = {
    "date": ["date"],
    "name": ["name", "agent"],
    "task": ["task"],
    "oe": ["oe no.", "oe no", "oe number", "oe#", "oe"],
    "result": ["result", "results"],
    "comment": ["comment", "comments"],
}

# GitHub folders used by the automation
PROCESSED_DIR = "eod/processed"


# ---------------------------------------------------------------------------------------------
# UPS / FedEx TRACKING reports
# ---------------------------------------------------------------------------------------------
TRACKING = {
    "ups":   {"label": "UPS",   "master_path": "master/UPS_Tracking_Master.xlsx",   "sheet": "UPS Tracking"},
    "fedex": {"label": "FedEx", "master_path": "master/FedEx_Tracking_Master.xlsx", "sheet": "FedEx Tracking"},
}

# Name written to each master  ->  spellings accepted in agents' EOD files (case-insensitive).
# Unknown names are rejected, so add new team members here.
TRACKING_AGENTS = {
    "ups": {
        "Ivan Sanchez":            ["ivan sanchez", "ivan"],
        "Jithin Seal":             ["jithin seal", "jithin"],
        "Destiny Grace Santillan": ["destiny grace santillan", "destiny"],
        "Jonathan Canales":        ["jonathan canales", "jonathancanales", "jonathan"],
    },
    "fedex": {
        "Ivan Sanchez":            ["ivan sanchez", "ivan"],
        "JITHIN SEAL":             ["jithin seal", "jithin"],
        "Destiny Grace Santillan": ["destiny grace santillan", "destiny"],
        "Jonathan Canales":        ["jonathan canales", "jonathancanales", "jonathan"],
    },
}

TRACKING_STATUSES = ["Skip", "Tracking Already Exist", "Tracking Entered", "Question"]
DISPOSITIONS = ["Multiple Lines", "Multiple Quantity", "Closed PO", "High End", "No PO / Blank",
                "No PO", "Tequipment Order", "Other"]

# Typos seen in EOD files -> the label the masters use
DISPOSITION_ALIASES = {"po closed": "Closed PO", "others": "Other", "multiple line": "Multiple Lines",
                       "multiple quantities": "Multiple Quantity", "no po/blank": "No PO / Blank"}

TRACKING_HEADERS = {
    "date": ["date"], "name": ["name", "agent"], "task": ["task"],
    "tracking": ["tracking number", "tracking no", "tracking #", "tracking"],
    "ref": ["reference number(s)", "reference number", "reference numbers", "reference"],
    "tstatus": ["tracking status"], "disp": ["disposition for skip", "disposition"],
    "comments": ["comments", "comment"], "status": ["status"],
    "sched": ["scheduled delivery"], "shipper": ["shipper"], "service": ["service"],
    "manifest": ["manifest date"], "images": ["images", "image"], "shipto": ["ship to"],
    "questions": ["questions", "question"],
}

# Folders used by the optional GitHub Actions flow
INCOMING_QUOTES_DIR = "eod/incoming/quotes"
INCOMING_TRACKING_DIR = "eod/incoming/tracking"
