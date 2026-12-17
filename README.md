# Course Feedback System Portal

Learners identify themselves with their **registered email**, rate the modules of **their own batch**, and the team watches a **live dashboard**. Stack: Google Sheets + Apps Script (free, no billing, no card).

## Files
| File | Purpose |
|---|---|
| `data/Course_Feedback_Cleaned.xlsx` | Import this into Google Sheets. Tabs: Feedback_Clean, Rejected, Cleaning_Log, Learners, Batches, Batch_Modules |
| `apps-script/Code.gs` | Backend: email lookup, validated submit, dashboard data |
| `apps-script/Portal.html` | Learner feedback form |
| `apps-script/Dashboard.html` | Live dashboard (refreshes every 60 s) |
| `scripts/clean.py` | Reproducible cleaning script (`python3 clean.py input.xlsx outdir`) |

## Setup (about 10 minutes)
1. Create a new Google Sheet, then **File > Import > Upload** `Course_Feedback_Cleaned.xlsx`, choosing "Insert new sheet(s)". Rename the `Feedback_Clean` tab to **`Feedback`**. Keep `Learners`, `Batches`, `Batch_Modules` as they are. (`Rejected` and `Cleaning_Log` are audit tabs and can stay.)
2. **Extensions > Apps Script**. Paste `Code.gs` into the default file. Add two HTML files named exactly `Portal` and `Dashboard` and paste the matching contents.
3. **Deploy > New deployment > Web app**. Execute as: *Me*. Who has access: *Anyone*. Authorise when prompted.
4. Portal = the web app URL. Dashboard = the same URL plus `?page=dashboard`.
5. Optional dashboard lock: Project Settings > Script properties > add `DASHBOARD_KEY` = some secret, then open `...?page=dashboard&key=<secret>`.

## How cleaning works (details in the `Cleaning_Log` tab)
Source: 473 responses. Result: **453 clean**, **20 quarantined** (kept in `Rejected` with a reason, never silently deleted).

| Issue | Rows | Handling |
|---|---|---|
| Caps / stray spaces in email | 5 | Trim + lowercase |
| Misspelled module (`DeepLearning`, `seo`, `Javascript`, ...) | 5 | Mapped to canonical name from `Batch_Modules` |
| Mixed date formats (dd/mm/yyyy, ISO, `Oct 13, 2026 04:58 PM`) | 6 | Parsed to `YYYY-MM-DD HH:MM` |
| Rating out of range (0, 6) | 2 | Blanked, row kept |
| Missing rating | 2 | Left blank; averages skip blanks |
| Exact duplicates | 5 | Removed |
| Same learner + module resubmitted with different values | 4 | Latest kept (rule: one response per learner per module) |
| Missing email | 4 | Rejected |
| Email not registered | 4 | Rejected |
| Module not in learner's batch | 3 | Rejected |

Batch, course and trainer are never trusted from the form: they are looked up via email > batch > module > trainer, because trainers differ between batches.

## Design decisions
- The form only offers modules from the learner's batch, and the server re-validates, so bad data cannot re-enter.
- Resubmitting for the same module updates the existing row instead of adding a duplicate.
- Dashboard data contains no emails. Averages ignore blanks. `n` is shown, and `n<5` is flagged as low.
- Response rate = responses / (learners in batch x modules in batch).

## Limitations
- Email is the only identity check (as specified), so anyone who knows a learner's email could submit for them. A production version would add an emailed one-time code.
- Apps Script web apps are fine for hundreds of responses, not thousands per minute.
