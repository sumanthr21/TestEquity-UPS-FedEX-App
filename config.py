"""UPS / FedEx tracking settings. Edit when the team or the status lists change."""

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

# Header names accepted in the agents' EOD files (case-insensitive)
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

INCOMING_DIR = "eod/incoming"      # used by the GitHub Actions flow
PROCESSED_DIR = "eod/processed"    # archive of every EOD file that was merged
