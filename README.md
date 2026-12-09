# Test Equity OS - Tax Compliance Specialist report updater

Upload the latest master report + each person's EOD workbook (2 people, sometimes 5), click **Update report**,
download the updated master. No more copy-paste by MIS.

## Daily routine
1. Open the app (your Streamlit link).
2. Upload yesterday's master `Test Equity - OS - Tax Compliance Specialist <date>.xlsx` and today's EOD workbook of
   each person who worked.
3. Confirm who sent each file (the app guesses from the file name), check the date and the preview,
   click **Update report**.
4. Download the file and send it to the Manager.

The app warns you if the master already has rows for that date, if a file has nothing for the date, or if a file has a
sheet the app does not handle yet.

## What the app changes in the master
The EOD workbooks are running logs (every day since March 2025), so the app takes only the rows whose **Date** equals
the report date from these four sheets and adds them to the master:

| EOD sheet | Master sheet | EOD columns -> master columns |
|---|---|---|
| Invalid report | Invalid Report | CERT number -> F, Customer account -> L, Issue type -> N, State -> S |
| T-Hold (T-HOLD) | Tax Certificate Upload - T-hold | Order number ... Issue type (B-H) -> F-L |
| Tax Certificate - Email (E-Mail) | Tax Certificate Upload - Email | Customer account ... Issue type (B-H) -> F-L |
| Credit Memo | Credit Memo | Order number, Account, Issue type (B-D) -> F-H |

Columns A-E of each master sheet are filled by the app: Month (e.g. `Dec'26`), Date, Week, Name.
Extra personal notes the agents type to the right of those columns are not carried (the report does not have them).
The report date in **B6** of the month sheet is moved to the report date. Charts and formulas are untouched; Excel
recalculates when the file is opened.

**Names:** the dashboard matches names character for character, and the master's "Abhinaya B" starts with an invisible
non-breaking space. The names in `config.py` already include it - do not retype them.

### Not handled yet
* **Web UI - Tax cert** - in December this sheet is filled by Kuriakose Benson, Jezcel Dupalco and Kenneth Ojeno, and I
  have not seen their EOD layout. If an EOD has Web UI rows for the report date the app tells you so you can add them
  by hand. Send me one of their EOD files and the report and I will add it.
* **CERT Check Report** - not updated in the master since March 2025.

## One-time setup
### 1. Put the code on GitHub (private repository)
```bash
cd tax-compliance-report-automation
git init
git add .
git commit -m "Tax Compliance report updater"
git branch -M main
git remote add origin https://github.com/<your-account>/tax-compliance-report.git
git push -u origin main
```
(Create the empty **private** repo on github.com first. `.gitignore` keeps every `.xlsx` out of Git.)

### 2. Deploy on Streamlit Community Cloud
1. Go to share.streamlit.io and sign in with GitHub.
2. **Create app** -> pick the repo, branch `main`, main file `app.py` -> **Deploy**.
3. App **Settings -> Secrets**: add `APP_PASSWORD = "choose-a-password"` (the app then asks for it).
4. App **Settings -> Sharing**: restrict viewing to your team's e-mail addresses.

Use a separate repo and a separate Streamlit app for each team - the apps share file names and must not be mixed.

### Run locally instead (optional)
```bash
pip install -r requirements.txt
streamlit run app.py
```

## When something changes
| Situation | What to do |
|---|---|
| New month | In the master, copy last month's sheet, rename it (e.g. `Jan'27`), set the month label on `Weekly` (A1) and the first date on `Daily` (A3). The app tells you if the month sheet is missing. |
| New person | Add the exact name (as in the master) to `AGENTS` in `config.py`, and a file-name word to `FILE_HINTS` if you like. |
| EOD sheet layout changes | The app warns when a header is not as expected; adjust `SHEETS` in `config.py`. |

## Good to know
* Keep using the **latest** master each day - the app adds to whatever you upload.
* New rows are stored as inline text (Excel converts them the next time you save).
* Customer data never goes to GitHub; files are processed in memory only. Reading a 7 MB EOD takes about 10 seconds.

## Tested against your real files
The 4-Dec rows of both EOD workbooks (43 rows over the four sheets) were rebuilt on a copy of the master with those
rows removed: the result matched your real master row for row (0 differences, including the hidden spaces). After a
full recalculation the Dec'26, Daily, Weekly and Monthly Comparison sheets show exactly the same numbers as your file.
Unit tests: `python -m pytest tests`.
