# Catalog proposal: 22 templates in 4 niches

Status: **proposal, pending Ricardo's approval**.

## Selection criteria

1. **Proven demand on Etsy**: budget/finance, invoices, inventory and project planners show
   up again and again as recurring categories. (Secondary sources; validate with the keyword
   research in Phase 4.)
2. **Macros with a visible advantage**: we prioritize templates where one button replaces a
   repetitive task (save invoice + PDF + next number, close the month, roll the period
   forward, archive). That separates us from cheap templates that are just a pretty grid.
3. **Ricardo's strength (cost/schedule)**: the Project Control niche carries more credibility and
   less low-quality competition than personal budgets.
4. **A good .xlsx version** (no macros) must still be useful. If a template only makes sense
   with macros, it doesn't go in.

**Niche ruled out: Home/organization** (meal planner, chores). It's dominated by Google Sheets,
Notion and printables at $1–3, the macro advantage is nil, and the buyer rarely opens Excel.
It doesn't make the cut.

## Common standard (applies to all 22)

- "Start Here" sheet, editable cells in a single color, validation, unlocked inputs / locked formulas
  (no password), native dashboard, sample data + "Clear sample data".
- **No UserForms**: data entry uses an "entry panel" (a section of the sheet with a
  Submit button). That keeps the VBA as plain text (`.bas`), versionable and readable, and it
  works the same on Mac. (A UserForm needs a binary `.frx`.)
- PDF export with `ExportAsFixedFormat` to the path the user picks with
  `GetSaveAsFilename`. No network, no `Shell`, no registry.
- Formulas compatible with Excel 2016+ (`SUMIFS`, `INDEX/MATCH`, `IFERROR`). No `XLOOKUP`/`FILTER`/`LET`
  unless stated.
- Complexity: **S** simple · **M** medium · **L** advanced.

---

## Niche 1: Project Control (PMO)

| # | Template | Target buyer | Problem it solves | Key features | What the macros do | Cx | Price |
|---|---|---|---|---|---|---|---|
| 1 | **Gantt Chart Project Planner** | Junior PMs, project coordinators, small teams without MS Project | Making a schedule without buying software | Tasks with phases, start/duration or a finish-to-start predecessor (auto-calculated start), bars with conditional formatting (planned vs. % complete), today line, daily/weekly scale | Insert a task while preserving formulas, indent/outdent, change the scale, export the Gantt to PDF, clear sample | L | $6.99 |
| 2 | **Earned Value (EVM) Tracker** | Project controls, cost analysts, PMP students | Calculating CPI/SPI/EAC without building the model from scratch | Budget by control account and period, PV/EV/AC, CV/SV/CPI/SPI/EAC/ETC/VAC/TCPI, cumulative S-curve, green/yellow/red thresholds | "Close Period": freezes the period's values into a history (snapshot), status report to PDF | L | $6.99 |
| 3 | **RAID Log** | PMs, PMOs, consultants | Tracking risks, assumptions, issues and dependencies in one place | Probability × impact score, 5×5 heat map, owner, due dates, aging, dashboard by status | Entry panel to add a record with an ID, archive closed items, report to PDF | M | $4.99 |
| 4 | **Project Budget vs. Actual** | PMs, small-company managers | Knowing whether the project is over budget and how it will end | Budget by category/WBS and month, actuals, monthly and cumulative variance, % spent, forecast to completion, chart | Close the month (move "actual to date"), export to PDF | M | $5.99 |
| 5 | **Resource Capacity Planner** | Team leads, resource managers | Seeing who is over-allocated in the coming weeks | Hours per person per week (rolling 26 weeks), capacity per person, overload heat map, demand vs. capacity chart | Add a resource/project, roll the window forward one week | M | $5.99 |
| 6 | **Milestone & Deliverables Tracker** | PMs, PMOs reporting to management | Reporting milestones with baseline vs. forecast and slippage | Baseline vs. forecast vs. actual, days of slip, simple milestone trend chart, status | Take a baseline snapshot, one-page status report to PDF | M | $4.99 |

## Niche 2: Small Business

| # | Template | Target buyer | Problem it solves | Key features | What the macros do | Cx | Price |
|---|---|---|---|---|---|---|---|
| 7 | **Invoice Generator** | Small businesses, makers, service providers | Invoicing quickly with sequential numbering and a register | Customer list (dropdown that fills in the details), lines with tax/discount, totals, invoice register, paid/pending status | **Save invoice**: copies it to the register, exports the PDF, increments the number and clears the form | M | $5.99 |
| 8 | **Quote & Estimate Builder** | Contractors, services, custom-order sellers | Producing professional quotes with consistent margins | Products/services catalog with cost and markup, quote with lines, margin, validity | Save the quote to the log + PDF; mark Accepted / Declined (win rate and margin on the dashboard) | M | $4.99 |
| 9 | **Inventory Tracker with Reorder Alerts** | Etsy/Shopify shops, small warehouses | Running out of stock without noticing | SKU catalog, in/out log, stock calculated with `SUMIFS`, reorder point, alerts, reorder list, inventory value | Movement entry panel, generate the reorder list to PDF | M | $5.99 |
| 10 | **Simple CRM & Sales Pipeline** | Solopreneurs, real estate agents, B2B sales | Forgotten follow-ups and an invisible pipeline | Contacts, deals by stage, probability, weighted value, overdue follow-ups, pipeline chart | Add an activity/deal from a panel, archive closed deals | M | $5.99 |
| 11 | **Mileage Log** | Self-employed, gig drivers, small businesses | Documenting business mileage for taxes | Trips with purpose, odometer or miles, configurable rate per year (not hard-coded), monthly/annual totals | Add a trip, close the year (archive and start the next), annual summary to PDF | S | $3.99 |
| 12 | **Income & Expense Tracker (P&L)** | Small businesses, side hustles | Knowing whether they make money and having the totals ready at tax time | Customizable categories, monthly P&L, margin, year-end summary by category | Transaction entry panel, close the year/archive, P&L to PDF | M | $5.99 |

## Niche 3: Personal Finance

| # | Template | Target buyer | Problem it solves | Key features | What the macros do | Cx | Price |
|---|---|---|---|---|---|---|---|
| 13 | **Monthly Budget with Rollover** | Households, couples, envelope-method users | Leftover money that gets lost each month | 12 months, budget by category, **rollover** of what's left to the next month, dashboard (budgeted vs. spent) | **Start new month**: carries balances forward and prepares the month; add expense from a panel | M | $4.99 |
| 14 | **Debt Payoff Planner (Snowball & Avalanche)** | People with several debts | Deciding on a strategy and seeing the payoff date | Up to 15 debts, snowball vs. avalanche side by side, extra payment, schedule, interest saved, timeline chart | Recalculate/sort by strategy, print the plan (the core logic is all formulas: the .xlsx version is complete) | M | $3.99 |
| 15 | **Savings Goals Tracker** | Savers with several goals | Seeing progress and how much to save each month | Goals with a date, progress bars, required monthly contribution, deposit history | Log a deposit from a panel | S | $3.99 |
| 16 | **Expense Tracker with Quick Entry** | Anyone who wants to track spending | Logging fast without hunting for the last row | Entry panel, categories, payment method, monthly and by-category charts | Add an expense and clear the panel, close the month | S | $3.99 |
| 17 | **Net Worth Tracker** | FIRE community, personal finance | Watching net worth over time | Assets/liabilities by type, monthly snapshots, trend chart | Take this month's snapshot | S | $3.99 |
| 18 | **Bill & Subscription Tracker** | Households, people with many subscriptions | Forgotten payments and subscriptions they don't use | Due dates, frequency, annualized cost, due in the next 30 days, monthly calendar | Mark as paid (advances the next due date) | S | $3.99 |

## Niche 4: Freelancers

| # | Template | Target buyer | Problem it solves | Key features | What the macros do | Cx | Price |
|---|---|---|---|---|---|---|---|
| 19 | **Freelance Time Tracker & Invoicer** | Consultants, designers, devs billing by the hour | Unbilled hours and slow invoicing | Rate per client/project, time log, unbilled hours, revenue by client | **Start/Stop timer** (timestamps with `Now`), generate an invoice from unbilled hours → PDF and mark them as billed | L | $6.99 |
| 20 | **Client & Project Tracker** | Freelancers with several clients | Missed deadlines and not knowing which client pays best | Projects, status, deadline, value, revenue per client, alerts | Add a project, archive completed ones | M | $4.99 |
| 21 | **Freelance Income & Tax Set-Aside** | US self-employed | Not knowing how much to set aside for taxes | Income by client, expenses, set-aside % **set by the user** (no tax advice), quarterly summary | Record a payment from a panel, quarterly summary to PDF | M | $4.99 |
| 22 | **Rate & Project Quote Calculator** | New freelancers | Undercharging | Target annual income → hourly rate (billable hours, expenses, time off), project quote by phases | Export the quote to PDF | S | $3.99 |

---

## Bundles (prices in `pricing.md`)

| Bundle | Includes | Price |
|---|---|---|
| Project Control Toolkit | 1–6 | $19.99 |
| Small Business Toolkit | 7–12 | $17.99 |
| Personal Finance Kit | 13–18 | $12.99 |
| Freelancer Kit | 19–22 | $12.99 |
| Everything Bundle | 1–22 | $34.99 |

## Phase 2 pilot recommendation (one per niche)

1. **#7 Invoice Generator**: the highest-demand niche and the clearest macro (save + PDF + numbering).
   It validates PDF export and the register.
2. **#13 Monthly Budget with Rollover**: the category with the highest volume on Etsy. It validates the
   entry panel and the "new month" macro.
3. **#1 Gantt Chart Project Planner**: your niche and the most complex template. It validates conditional
   formatting, insertion while preserving formulas, and a demanding dashboard.

Alternative for #1 if you'd rather start with the most differentiated one: **#2 EVM Tracker** (less
competition, smaller audience).

## Risks and notes

- **Mac**: Excel for Mac runs VBA and form-control buttons, but `ExportAsFixedFormat` and
  `GetSaveAsFilename` behave differently because of sandboxing. Until we test on a Mac, the listing
  will say "macros: Windows Excel 2016+ / Microsoft 365; Mac and Excel for the web: use the .xlsx version".
- **Taxes (#11, #12, #21)**: no hard-coded IRS rates or claims of "tax compliance". The user
  enters the rate/%. The guide says it is not tax advice.
- **Original design**: Gantt/EVM/RAID use public concepts (PMI/ANSI EIA-748 for terminology),
  with our own layout, formulas and code.
