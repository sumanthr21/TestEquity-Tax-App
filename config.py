"""Settings you may need to edit. Everything else lives in tax_updater.py."""

# Everybody who can send an EOD. These names must match, character for character, the names in cells B7:F7 of the
# month sheet and in column E of the data sheets (note the invisible non-breaking space before "Abhinaya B").
AGENTS = [
    "Mahalakshmi Palanisamy",
    "\u00a0Abhinaya B",
    "Kuriakose Benson",
    "Jezcel Dupalco",
    "Kenneth Ojeno",
]

# Words in an EOD file name (lower-case) that suggest the person. Only a first guess - the app always lets you change it.
FILE_HINTS = {
    "recent": "Mahalakshmi Palanisamy",
    "version": "\u00a0Abhinaya B",
}

# Cell on each month sheet (e.g. Dec'26) that holds the report date the daily table counts for
MONTH_SHEET_DATE_CELL = "B6"

# The four daily data sheets. For each:
#   master  - sheet name in the master report
#   eod     - names the sheet can have in the EOD workbook (lower-case, spaces trimmed)
#   colmap  - EOD column number (A=0, B=1, ...) -> master column letter. Master columns A-E are
#             Month, Date, Week, (blank), Name and are filled by the app.
#   check   - EOD header keywords expected in those columns (only used to warn if a layout changed)
SHEETS = {
    "Invalid Report": {
        "master": "Invalid Report",
        "eod": ["invalid report"],
        "colmap": {1: "F", 2: "L", 3: "S", 4: "N"},       # CERT number, Customer account, State, Issue type
        "check": {1: "cert", 2: "customer", 3: "state"},
    },
    "T-Hold": {
        "master": "Tax Certificate Upload - T-hold",
        "eod": ["t-hold", "t hold"],
        "colmap": {1: "F", 2: "G", 3: "H", 4: "I", 5: "J", 6: "K", 7: "L"},
        "check": {1: "order", 2: "customer", 3: "taken", 4: "status", 5: "state", 6: "cert"},
    },
    "Email": {
        "master": "Tax Certificate Upload - Email",
        "eod": ["e-mail", "email", "tax certificate - email"],
        "colmap": {1: "F", 2: "G", 3: "H", 4: "I", 5: "J", 6: "K", 7: "L"},
        "check": {1: "customer", 2: "taken", 3: "status", 4: "state", 5: "cert", 6: "upload"},
    },
    "Credit Memo": {
        "master": "Credit Memo",
        "eod": ["credit memo"],
        "colmap": {1: "F", 2: "G", 3: "H"},
        "check": {1: "order", 2: "account"},
    },
}

# EOD sheets this app does NOT handle yet. If they hold rows for the report date the app tells you.
NOT_HANDLED = ["web ui", "webui", "cert check"]
