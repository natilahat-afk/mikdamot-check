---
name: mikdamot-check
description: >-
  Not tax advice. Checks every two months, separately, both income-tax advances (mikdamot) and Bituach Leumi +
  health-tax advances for Israeli self-employed (osek murshe, osek patur, esek za'ir, and salaried people with
  a side business), so neither leaves a big balance due at year end. Reads an Excel/CSV of income and expenses
  (or a Google Sheet, an invoicing-software export, or numbers typed in chat), forecasts the year in three
  scenarios, shows a traffic light, then asks which scenario to take to the accountant and writes one letter
  with two separate recommendations: the income-tax advance rate, and the Bituach Leumi income declaration and
  monthly advance. Adds a next-year recommendation from November and offers a reminder every two months. Use
  when a freelancer asks "האם המקדמות שלי נכונות", "כמה אשלם בסוף שנה", "להעלות או להוריד מקדמות", "הפרש מס
  בסוף השנה", "מקדמות ביטוח לאומי", or uploads an income/expense sheet. Do NOT use for companies, VAT returns,
  or filing the annual return.
---

# Advance Payments Check for Israeli Self-Employed: Income Tax + Bituach Leumi and Health Tax

## Why this exists

An employee pays tax every month from the salary. A self-employed person pays advances (mikdamot) at a rate set from **last year**.
When the business grows, the advances fall behind, and the surprise comes at year end: an income-tax balance due, plus a separate
Bituach Leumi balance. This skill checks the situation regularly and says so early, while fixing it is still cheap.

## Legal notice: show it to the user at the start of every use

> This is an information tool powered by AI. It calculates only from the data you entered. It is not tax advice,
> not a professional opinion and not a filed return. The binding calculation belongs to the Israel Tax Authority and to
> the National Insurance Institute (Bituach Leumi). Before changing advances or paying, consult your accountant or tax advisor.

⛔ **The skill never says "raise your advances".** It states the expected gap, the rate that would close it,
and words the question for the accountant. The decision belongs to the user and their representative.

## Step 1: The profile (short questions, not an interrogation)

**Blocking only:** business type, current advance rate, monthly Bituach Leumi advance, and **children** (how many and each one's birth year, or "none"). If one is missing, ask and stop, in one short message.
**Everything else does not block.** Run with defaults and list the assumptions in the Step 4 message so the user can correct them.
If the file has a `פרופיל` (profile) sheet, read it and do not ask again.

`business_type` values: `murshe` (osek murshe) · `patur` (osek patur) · `zair` (esek za'ir).
**Gender** sets the credit points (woman 2.75, man 2.25). Infer it from Hebrew grammar ("אני עוסקת" ⇒ `gender: woman`,
"אני עוסק" ⇒ `gender: man`). Data given in chat is written to `profile.json`;
if it cannot be known, ask in the Step 4 message. ⛔ Do not leave the default silently: it is a gap of about 1,450 ILS in tax.
Address the user in the grammatical gender that fits them. The traffic-light line is worded to fit both genders and can be copied as is.

1. **Business type:** murshe / patur / esek za'ir. ⚠️ **An esek za'ir usually pays no advances** and gets a fixed
   30% deduction instead of expenses. If the user does not know, ask "Did the Tax Authority send you an advances booklet?".
2. **Current advance rate** (percent, on the payment voucher / personal area). If known, how much was paid this year.
3. **Monthly Bituach Leumi advance** (on the payment page / personal area).
4. **Children (required):** how many children and each one's birth year → `children_birth_years` (e.g. `"2019, 2023"`), or `children: 0`.
   Each child is worth 0.5 to 4.5 credit points by age (2,904 ILS a point), i.e. thousands of shekels, so never skip it.
   From age 6 the mother gets 2 points and the father 1. If the child allowance is paid to the father, set `child_points_parent: mother`.
   A degree, army discharge, reserve duty, aliyah: only if the user wants precision, then an explicit `credit_points` (overrides everything).
5. **Also an employee?** If so: expected annual salary and, if known, the tax withheld from it (December payslip / last year's 106).
   This matters most: the business income "sits" on top of the salary, in the higher brackets.
6. **Pension deposits as self-employed this year** (optional).
7. **Withholding at source from clients** since January (optional) → `withholding_ytd`. Reduces the gap; the skill assumes it continues at the same rate.

## Step 2: The data, 4 ways, the user chooses

| Source | What to do |
|---|---|
| 📎 Excel / CSV | Run directly. Columns are detected automatically: date + (amount before VAT + type) or (income / expense). |
| 📊 Google Sheets | If a Google Sheets connector exists, read the sheet and save it as CSV. Otherwise: File ← Download ← CSV. |
| 🧾 Invoicing-software export | Green Invoice / Morning / iCount / Rivhit etc.: export the income and expense report to Excel. If a column is not detected, rename the header or write a clean 3-column CSV. |
| 💬 Numbers in chat | "January I made 18K, expenses 3K": write a CSV from it (`תאריך,סוג,סכום לפני מע"מ`, one row per month) and run it. |

No table at all? Generate an empty template:
`python3 scripts/mikdamot.py template --out תבנית-מקדמות.xlsx`

⚠️ **A row type that is not recognised is not counted** (e.g. "רכישת ציוד", "קבלן משנה"). The script lists them in a ❓ line, and you ask the user.
"הוצאה - דלק" is read as an expense. A credit note reduces income. Both invoices and receipts ⇒ only the invoices count (same sale);
receipts only (osek patur) ⇒ they are the income.
⚠️ **Amounts before VAT.** If there is only "including VAT", the skill divides by 1.18 for an osek murshe and says so. Not for an osek patur.
⚠️ **Last year in the same file = a better forecast.** If last year's data is there, the skill uses its seasonality.

## Step 3: First run, three scenarios

```
python3 scripts/mikdamot.py check --data <file> [--profile profile.json] \
        --outputs choices,line --out <folder> [--as-of YYYY-MM-DD]
```

- `--as-of` = the last month with complete data. Without it, the last date in the file.
  ⚠️ A partial month is counted as a full month and distorts the pace. If the current month is not over, set `--as-of` to the end of last month.
  ⚠️ **A month that already ended with no rows** (e.g. it is December and the file ends in October): set `--as-of` to the end of the
  last month with data, and in the Step 4 message ask "Was there no income in November, or is the data missing?". The script also warns about it.
- The profile as JSON (keys: `business_type`, `gender`, `children_birth_years` / `children`, `child_points_parent`, `credit_points`,
  `mikdamot_rate_percent`, `mikdamot_paid_ytd`, `bl_monthly_advance`, `bl_paid_ytd`, `annual_salary`, `salary_tax_withheld`,
  `pension_deposits`, `withholding_ytd`),
  or in the template's `פרופיל` sheet.

The traffic-light line and the three scenarios (`choices`) are shown in Step 4. Of the script's ⚠️ lines, only the estimates
(paid amounts that were estimated) and the ❓ lines go to Step 4. All other warnings go into the letter.

**The traffic light (by the expected scenario):**
- 🟢 Expected gap up to 3,000 ILS (or 5% of the liability): fine.
- 🟡 Medium gap, **or overpayment**: money that comes back only after the annual return.
- 🔴 Expected debt above 10,000 ILS (or 15% of the liability).

## Step 4: One message, one question, then stop

⛔ **Do not prepare a letter before the user chooses**, even if they asked for "prepare me a letter" at the start.

If the user asked for the letter directly, open with half a line: "Before the letter, one quick choice:".

The message is short, in this order:
1. Legal notice (one or two lines).
2. The traffic-light line.
3. The three scenarios, one line each, with a short explanation: **Conservative**: for someone who prefers not to overpay in advance ·
   **Expected**: the default · **Optimistic**: for someone who knows big jobs are coming.
4. **One main question:** "Which scenario should I prepare for the accountant? 1 / 2 / 3"
5. Below it, one line, not a list of questions: "I assumed: [assumptions in short]. If something is wrong, tell me with your choice."
   Including, as needed: credit points/gender, paid amounts that were estimated, a month missing from the file (the script's ❓ lines).
6. Only when two months or fewer remain in the year (by the data date): "And if you also want a recommendation for next year, how much do you expect to grow?"

When the gender is unknown, write in wording that fits both genders, or with a slash.
If the reply brings new data (missing November, paid amounts), run again and show the three scenarios again.
If the user says "ignore it", continue. ❓ questions do not go into the letter.

## Step 5: The letter, one scenario, one recommendation

```
python3 scripts/mikdamot.py check --data <file> [--profile ...] --scenario <pessimistic|expected|optimistic> \
        --outputs letter[,excel][,remind] [--growth 10] --out <folder>
```

The letter contains **only** the chosen scenario, and one recommendation per body (income tax and Bituach Leumi are two separate requests):

| Situation | The recommendation in the letter |
|---|---|
| Small gap | Keep the rate / the advance |
| Expected debt, 4 or more months left | Raise the advance rate to X% |
| Expected debt, 3 months or fewer left | One-time voluntary payment of about X ILS (instead of an extreme rate) |
| Overpayment | Lower the rate to X% |
| Bituach Leumi | Update the annual income declaration; the advance becomes X ILS per month. A change is possible **once a quarter, for a change of at least 10%** |
| Bituach Leumi, 3 months or fewer left | No extreme monthly advance: the gap, and the question to the accountant whether to update now or at the final assessment |
| Osek patur whose forecast crosses 122,833 ILS | Warning: the duty to notify VAT applies now |
| Esek za'ir | No rate recommendation: usually there are no advances. Only the expected tax |

Additional outputs: in the message that attaches the letter, offer in one line an updated Excel (`excel`) together with the reminder
question of Step 6. An empty template (`template`) is offered only to someone with no table.

## Step 6: Every two months, and a reminder

**Frequency: every two months**, at the start of January, March, May, July, September and November (the 3rd of the month).
Why: advances are paid every two months on the 15th of the month after the period. Checking on the 3rd leaves time to change the rate
**before** the next payment. Monthly adds noise, and quarterly misses a payment period.

At the end of every check ask: **"Want me to remind you in two months to check again?"** If yes:
1. **The agent has a reminders or scheduled-tasks tool**: set a reminder for the date the skill prints in `🗓️ הבדיקה הבאה`,
   with the message: "Advances check: update the table and send it to me".
2. **No such tool**: `--outputs remind` produces `תזכורת-בדיקת-מקדמות.ics`, which opens and saves in any phone calendar.
⛔ Do not set a reminder without an explicit "yes".

## What the skill does not do (and the letter says so)

- It does not calculate surtax on capital income, withholding tax from clients, non-deductible expenses, or special credits.
- Deducting 52% of the Bituach Leumi contributions from taxable income is **a general assumption not taken from Skills IL skills**, marked for verification.
- It files nothing and contacts no authority.
- **Not for companies.** A company track (trial balance, 23% corporate tax, salary/dividend for owners) is planned separately.

## Breaking points already tested (tests in `tests/`)

- Bracket 3 in 2026 is wide (20% up to 228,000). **Do not use the 2025 brackets.**
- Bituach Leumi in two tiers (7.7% up to 92,436 ILS a year, 18% up to 622,920), with a minimum income of 41,304 ILS.
- Employee who is also self-employed: the salary uses the reduced tier first, so the business pays 18% from the first shekel.
- Osek patur: the forecast decides, not the percentage since the start of the year.
- 3 months or fewer left: no extreme rate is recommended.
- The letter contains only the chosen scenario, and the recommendation comes from it, not from the expected scenario.
- Children's credit points in six age bands (2.5 · 4.5 · 3.5 · 2.5 · 2/1 · 0.5).
- An unrecognised row type is never counted as income; an invoice and a receipt for the same sale are not counted twice.
- Lowering advances: the letter mentions linkage and interest, and for Bituach Leumi the effect on benefits (maternity allowance).
- Year end: next to a one-time payment, a pension or keren hishtalmut deposit as the alternative.
- The next check is never set for today or the past.

## Sources and annual update

All numbers are in `scripts/rates_2026.json`. Their source: `references/sources.md`.
⚠️ **Every January:** brackets, the credit point value, Bituach Leumi rates and ceilings and the osek patur ceiling change.
Before using in a new year, reload the Skills IL skills `israeli-tax-returns`, `israeli-bituach-leumi`,
`israeli-freelancer-ops` and update the file.
