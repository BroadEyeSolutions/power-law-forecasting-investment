# Method: how every number in the workbook is made

Every step below is a formula in the workbook. The sample's answer follows each step.

## 1. The year

On **Inputs**: total spend, the part paid by invoice, leads, submissions and approvals. Ad spend set by day is total spend less the invoiced part.
Sample: $1,466,667 total, $95,333 by invoice, so $1,371,333 of ad spend; 13,466.7 leads; 1,930.8 submissions; 1,320 approvals.

## 2. Each day's share of the year (Shares)

For every stage, the sample's last 52 weeks (Saturday, January 3, 2026 to Friday, January 1, 2027) give two things:
- **each week's share of the year:** the week's total over the 52 weeks' total, with a holiday week put back to an ordinary week first;
- **each day's share of the week:** each weekday's average on ordinary days, as a share of the week.

Each lead type is filled on its own (the year, times the week's share, times the day's share), on the days it posts: the ads every day, calls and the sales team on business days, the list on each month's first business Tuesday, events on each month's second Thursday. On a holiday, the stages that post on business days are shut and the everyday channels run at Sunday volume. Each lead type's days are then scaled so they add up to its year, and every cell is divided by the stage's year. That's the share on **Shares**.
Sample: Tuesday carries 16.9% of an ordinary week's ad spend and 19.5% of its leads; Monday 24.0% of submissions; Wednesday 22.5% of approvals.

## 3. Daily

Each cell on **Daily** is the year on Inputs times that day's share. Ad spend and leads are by lead type; submissions and approvals are the day's total, as posted.
Sample: Monday, January 4: $3,972 of ad spend, 42.0 leads, 9.7 submissions, 4.9 approvals.

## 4. TLD and TLX

A **TLD** cell is a SUMIFS of Daily by week and weekday. The bottom-right cell is the year.
A **TLX** row is a SUMIFS of one lead type's Daily column by week. For submissions and approvals, every lead type converts at the same rate (the simplification in the README), so a lead type's row is the TLD's week total times its share of the year's leads.
Sample: week 7 (February 6 to 12): 281.6 leads, 42.0 submissions, 28.3 approvals, $27,640 of ad spend.

## 5. Quarters and months

SUMIFS of Daily by calendar quarter and month.
Sample: Q1 (January 1 to March 31): $334,765 of ad spend, 3,328 leads, 481 submissions, 329 approvals. March: 1,192 leads and 170 submissions.

## 6. What occurred and what happened

**What occurred** counts each stage on the day it posts (Daily's submissions and approvals as posted).
**What happened** follows each day's leads: the day's leads times the submission (or approval) rate, every lead counted. By a given date, only part of it has landed: the share on Shares (`landed_own_week`, `landed_4_weeks`, `landed_12_weeks`) is how much of a lead's eventual submissions or approvals have posted by the end of its own week, 4 weeks on and 12 weeks on. In the sample that follows the Fast curve from *Sales Velocity: You Don't Have an Average You Have a Curve* (about 90% inside two weeks, 18% the same day), posting on business days only, so a Friday lead has one day left in its week.
Both reads add up to the same year.

## 7. Forecast vs actual

**Actuals** takes your daily numbers. **Forecast vs actual** sums both by week (and by weekday for one quarter) and shows the difference and the actual as a share of the forecast. A week with no actuals stays blank.

## 8. The people (roster.csv, reps_2026.csv, referrals_2026.csv, actuals_2026.csv)

Every rep in the sample book is accounted for, and only eight are officially sales.
- **Sales, Rep A to Rep H:** every inbound lead (everything but the Sales layer), the manual entries the team keys in (120 a year), and the referrals partners send.
- **The floor, eight teams of six:** five customer service teams (CS1 to CS5) and three partnership teams (P1 to P3). Each rep brings in about 0.83 referrals a month, each team about 5, 480 a year. Customer service works its own referrals. Partnership referrals go through sales.

The people's book is calendar 2026, Thursday, January 1 to Thursday, December 31, in Saturday-to-Friday weeks as the workbook keeps them: week 1 holds January 1 and 2 alone, week 2 starts Saturday, January 3, and week 53 runs Saturday, December 26 to Thursday, December 31. Every count is a whole number, and the weeks add up to the book's own year: 12,000 leads (11,400 inbound, 480 referrals, 120 manual entries) and 1,200 approvals (1,137 through sales, 63 through customer service). This is the year the reps actually worked, so SOAR runs on it; 2027 stays the forecast.
Each lead type's week goes to the sales reps by a random draw (`reps_layers_2026.csv` has every rep by lead type and week), so one rep's week can run heavier than another's. Two reps don't get an even share. Rep D works the phones: the high-intent lead types (Non-Brand, the three call lines, zNAA and events) come to it at three times the others' share, and the online ones (Meta, Google, website and list) at 0.4 times. Rep B works the online queue: high-intent at 0.3 times, online at 1.3 times. That's why Rep D's close rate and cost per closed won look like a star's while it converts its own leads at about the average, and Rep B's look below average while it beats the average on the same leads. SOAR reads each rep against the average on the same mix of leads. Each week's submissions go to whoever works the leads, in proportion to their leads times how well each one moves a lead to a submission; each week's approvals go in proportion to their submissions over the last four weeks times how well each one closes a submission (`reps_profile.csv`). In the sample each sales rep is stronger at one stage than the other. Of the top two, Rep A moves leads to submission at 1.36 times the team's rate and closes at the team's rate, and Rep B moves leads at the team's rate and closes at 1.15 times. The middle four cover each mix: C strong at submission and weaker at closing, D the reverse, E and F the same pair with a bigger swing. The bottom two each trail at one stage and sit near the team's rate at the other. No rep closes more than 1.15 times the team's rate in the settings, and a year of weekly draws lands each rep within about 0.04 of its setting, read against the team on the same lead types, the way SOAR reads it. `reps_profile.csv` has every rep's settings. Customer service converts at the average.
So two sales reps are above average most weeks, the bottom reps are below most weeks, and every rep has weeks on the other side of the line. In your own data, how each rep converts against the average is what you measure, not something you put in.
Spend follows the leads. Each source's spend for a week goes to the reps who worked that source's leads that week, at the week's cost per lead, so a rep's cost per lead is the mix of sources it worked and its cost per closed won is where its conversion shows up in money. Events and list are paid by invoice rather than by day, so they carry the year's cost per lead ($250 and $50). Sources nobody pays for per lead (website, calls to the site number and main line, sales, zNAA, Non-Brand) carry no spend. `actuals_2026.csv` is the same year by day and source. Added up by source and week, the two files match to the lead and the cent: $1,200,000 of spend, 12,000 leads, 1,753 submissions and 1,200 closed won either way, for a cost per lead of $100 and a cost per closed won of $1,000. `check_workbook.py` checks this every run.

## 9. SOAR: Sales Over Average Rep (the SOAR tab)

SOAR scores each sales rep against what the average rep on the floor would have closed on the same leads. Close rate counts the leads a rep was handed as much as the rep; SOAR takes the leads out.

1. Lay out each rep's year by layer: leads and closed won, each lead counted for the first rep it was assigned to (`reps_layers_2026.csv`, the 8 sales reps; customer service works its own referrals and is left out).
2. The floor's close rate on each layer is that layer's closed won over its leads, across all 8 reps.
3. Each rep's expected closed won is the sum, over the layers, of the rep's leads on the layer times the floor's close rate on it: what the average rep would have closed on those leads.
4. SOAR is closed won minus expected, plus or minus. The score is SOAR divided by expected.

The expected column adds up to the floor's own closed won, because the floor's rates come from the same leads, so the SOARs net to zero across the floor. In the sample, the floor works 11,687 leads and closes 1,137 (9.7%). Rep D, who works the phones, closes 12.9% of its leads, second on the floor, against an expected 215.2: SOAR -8.2, score -3.8%. Rep B, who works the online queue, closes 9.1% against an expected 109.4: SOAR +20.6, score +18.8%, second only to Rep A (+40.2%).

The rule that each lead counts for the first rep it was assigned to needs a field that records the first owner when the lead is assigned and never changes; most CRMs overwrite the owner field when a lead moves. On the SOAR tab, paste your own reps' leads and closed won by layer over the yellow cells and every other cell follows.

## Your own shares

1. Build your records into layers with progressive attribution, so every stage opens the same way.
2. Lay out each stage's trailing 52 weeks, Saturday to Friday. Put holiday weeks back to ordinary weeks; take each weekday's average on ordinary days.
3. For next year's days, multiply each lead type's week share by its day share, mark next year's holidays and scheduled days, scale each type to its year, and divide by the stage's year.
4. Your own sales velocity curve gives the three landed shares.
5. Put the results in `templates/shares.csv` and `templates/layers.csv`, copy them over `data/sample/`, and run `python3 workbook/build_workbook.py`.
