# Power Law Forecasting: Investment

**Broad Eye Solutions** · The working files behind **Operationalize Your Marketing Forecast with Quarterly/Monthly/Weekly/Daily Targets** at [powerlawperformance.com](https://powerlawperformance.com/articles/operationalize-your-marketing-forecast-with-quarterly-monthly-weekly-daily-targets/).

The article takes a year's marketing forecast (spend, leads, submissions and approvals) down to the day, stage by stage and lead type by lead type, so the team running the quarter has a number for every day and a way to read every week against it. This repository is that build as an Excel workbook you can type your own year into.

## What's here

| | What it is |
|---|---|
| `workbook/Forecasting-Investment_Workbook.xlsx` | The article's grids with live formulas, no macros. Type your year on **Inputs** and every tab follows. |
| `data/sample/` | The sample year the workbook ships with: each day of 2027's share of the year, by stage and lead type, and the lead types themselves. Sample data: an invented lead book, no client data. |
| `data/sample/roster.csv` · `reps_2026.csv` · `referrals_2026.csv` · `reps_layers_2026.csv` | The sample book's people for calendar 2026 (January 1 to December 31), every one accounted for: the year the reps actually worked, while 2027 stays the forecast. The **sales team**, Rep A to Rep H, works every inbound lead, keys in the manual entries and works the referrals partners send: `reps_2026.csv` has each rep's week (leads worked by kind, submissions, approvals, and the spend behind those leads). The **floor**, eight teams of six, is five customer service teams and three partnership teams: they bring in the referrals (`referrals_2026.csv`), customer service works its own, and partnership referrals go through sales. Only the eight are officially sales. Some sales reps convert above the team's average and some below, and every rep's week moves around. Every week adds up to the book's own week. `reps_profile.csv` says how the sample was made. Next: the SOAR (Sales Over Average Rep) tabs. |
| `data/sample/actuals_2026.csv` | The same 2026 book from the marketing side: every day of 2026 by lead type, with spend, leads, submissions and closed won. Added up by source and week it matches `reps_layers_2026.csv` exactly, so the marketing and sales views run on one set of numbers. |
| `templates/` | Empty CSVs with the column names: `shares.csv` and `layers.csv` for your own shares, `actuals.csv` for your daily actuals. |
| `expected/article_numbers.csv` | The numbers the article prints, for the check. |
| `check_workbook.py` | Recalculates the workbook (LibreOffice) and checks it against the article, then doubles every input and checks that every number doubles. Then checks the 2026 book both ways, and the SOAR tab against the same math done from the 2026 people's book: each source's week by day (marketing) against the same week by rep (sales), each rep's week against `reps_2026.csv`, and the year's totals, rates and costs from both sides. |
| `workbook/build_workbook.py` | Builds the workbook from `data/sample/`. Swap in your own shares and run it again. |
| `AI_INSTRUCTIONS.md` | Start here if you're handing this to an AI. Also copied as `AGENTS.md` and `CLAUDE.md`. |
| `METHOD.md` | How every number in the workbook is made. |
| `requirements.txt` · `LICENSE` | `pip install -r requirements.txt` (openpyxl), and the license: MIT. |

**Status:** typed in as they come, the sample inputs give all 27 numbers the article prints, to the decimal it prints them: the quarters, Monday, January 4, week 7, the holiday weeks, the list day, March and December. Every TLD's year ties to Inputs, every TLX ties to its TLD, and doubling every input doubles every number.

## The tabs

| Tab | What it shows |
|---|---|
| **Inputs** | Your year: total spend, the part paid by invoice (events, lists: not set by day), leads, submissions and approvals (or closed won). The rates they give. |
| **Shares (sample)** · **Layers (sample)** | Each day's share of the year for every stage and lead type, and each lead type's share of leads and ad spend. Grey: the sample. Replace with yours. |
| **Daily** | Every day of 2027: ad spend and leads by lead type, submissions and approvals as posted, and what each day's leads bring in. |
| **TLD Spend · Leads · Submissions · Approvals** | Top level down: weeks down the side, Saturday to Friday across, the year in the bottom-right cell. Submissions and Approvals also carry **What happened**, locked to the day the lead was created. |
| **TLX Spend · Leads · Submissions · Approvals** | Timeline across: weeks across the top, the lead types as rows (Brand and Non-Brand, Marketing, Online and Offline, down to Meta, Google, the call numbers, events and the list). The top row ties to the TLD. |
| **Quarters & months** | The calendar's quarters and months, read off the days. |
| **Actuals** | Paste your daily actuals here as each day closes. |
| **Forecast vs actual** | Forecast, Actual, Difference and % of forecast for every stage, by week, and by day of week for the quarter you pick on Inputs. |
| **In-week vs total** | Each week's what occurred against what happened: by the week's end, 4 weeks on, 12 weeks on and every lead counted. |
| **SOAR** | Sales Over Average Rep, on the 2026 people's book: each sales rep's leads and closed won by layer, the floor's close rate on each layer, what the average rep would have closed on each rep's leads, and each rep's SOAR and score. Paste your own reps over the yellow cells. |

Weeks run Saturday to Friday. Week 1 holds Friday, January 1, 2027 alone, and week 2 starts on Saturday, January 2.

## One simplification, on purpose

Every lead type in the sample converts at the same rates (cost per lead, lead to submission, submission to approval), so any year you type in stays consistent. The TLDs, spend and leads match the article exactly. The TLX for submissions and approvals, and What happened, split by each lead type's share of leads, so they differ from the article, where each lead type has its own rate.

Your own book won't convert evenly. Build your records into the PRO method's layers with [Progressive Attribution](https://powerlawperformance.com/resources/progressive-attribution/), read your own shares off your own last 52 weeks, put them in `templates/shares.csv` and `templates/layers.csv`, and rebuild. `METHOD.md` has every step.

## Three ways to use it

**In Excel:** open the workbook, type your year on Inputs, and read the tabs in order.

**With Python** (3.9 or later):
```
pip install -r requirements.txt
python3 check_workbook.py          # the sample against the article (needs LibreOffice)
python3 workbook/build_workbook.py # rebuild the workbook from data/sample/
```

**With an AI:** upload or connect this repository and ask it to follow `AI_INSTRUCTIONS.md`.

No client data is in this repository.

## Related

- [Power Law Forecasting: Revenue](https://github.com/BroadEyeSolutions/power-law-forecasting-revenue): the engine, workbook and method behind the guide Forecasting: Revenue.
- [Signals and Attribution Blueprint](https://github.com/BroadEyeSolutions/power-law-signals): attribution and value signals for a lead funnel, and one command that runs progressive attribution on a CRM export.
- [Resources on powerlawperformance.com](https://powerlawperformance.com/resources/).

## License

MIT: use it, change it and share it, with the copyright notice kept. See `LICENSE`.
