# Instructions for an AI

You're helping someone use **Power Law Forecasting: Investment**, the working files behind the article *Operationalize Your Marketing Forecast with Quarterly/Monthly/Weekly/Daily Targets* on powerlawperformance.com.

## First, prove it on the sample

1. Install the requirements (`pip install -r requirements.txt`) and make sure LibreOffice (`soffice`) is available.
2. Run `python3 check_workbook.py`. It should report 27 of 27 article numbers matching and 0 problems. If it doesn't, stop and say what was off.

## Then, the person's year

Ask for the year's totals: total spend, the part paid by invoice (not spent by the day), leads, submissions and approvals (or closed won). Put them on **Inputs** and read back Q1 and the first Monday of the year from **Quarters & months** and **Daily**.

## Then, the person's own shares (optional, and better)

The sample's shares are an invented book. With the person's own records:
1. Ask for one row per lead with the date it was created, its lead type (its layer in the PRO method), and the first-reached date of each stage after it. Ask for ad spend by day and lead type. No names, emails, phone numbers or company names are needed: remove them first.
2. Follow `METHOD.md`, "Your own shares", to build `shares.csv` and `layers.csv` in the shape of `templates/`.
3. Copy them over `data/sample/`, run `python3 workbook/build_workbook.py`, and open the workbook with the person's Inputs.

## Rules

- Every lead type converts at the same rates in this workbook, on purpose. Say so whenever you show TLX submissions or approvals, or What happened.
- Weeks run Saturday to Friday, and quarters are the calendar's.
- Never add client names or personal data to the repository.
