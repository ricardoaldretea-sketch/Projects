
"""Listing metadata: price, title, tags, cover benefits and which real sheets to show.

Titles: keywords first, <= 140 characters. Tags: exactly 13, <= 20 characters each.
screens: (sheet name, caption title, caption subtitle) in display order (max 5).
"""
import re

L = {
    # ------------------------------------------------------------------ Project Control
    "gantt-chart-planner": dict(
        price=6.99, niche="Project Control",
        title="Gantt Chart Excel Template, Project Planner Spreadsheet with Dependencies, Project Timeline, Project Management Schedule",
        tags=["gantt chart", "project planner", "project timeline", "excel template", "project schedule",
              "task tracker", "project management", "work plan template", "milestone planner",
              "team planner", "pmo template", "spreadsheet planner", "schedule template"],
        benefits=["Bars draw themselves from dates and durations", "Task dependencies and workdays only",
                  "% complete, milestones and late-task alerts", "Dashboard by phase and status"],
        crops={"Gantt": (0, 0, 0.58, 0.82)},
        screens=[("Gantt", "Your schedule, drawn automatically", "Dependencies, holidays, % done and a today marker"),
                 ("Dashboard", "Progress at a glance", "By phase and by status, ready for your status meeting"),
                 ("Settings", "Set it up once", "Phases, holidays and a Days / Weeks timeline")]),
    "evm-tracker": dict(
        price=6.99, niche="Project Control",
        title="Earned Value Management Excel Template, EVM Tracker with CPI SPI EAC and S-Curve, Project Cost Control Spreadsheet",
        tags=["earned value", "evm template", "project cost", "cost control", "s curve", "cpi spi",
              "project controls", "excel template", "project budget", "pmp tools", "eac calculator",
              "pmo template", "project tracker"],
        benefits=["CPI, SPI, EAC (3 methods), TCPI and VAC", "S-curve and CPI/SPI trend charts",
                  "Control-account breakdown", "Period-close history in one click"],
        screens=[("Dashboard", "Cost and schedule performance", "Status-period metrics with green / amber / red thresholds"),
                 ("Plan & Actuals", "Period values in, metrics out", "PV, EV and AC per period, cumulative indices calculated"),
                 ("Control Accounts", "Drill down by work package", "CPI, CV and EAC for every control account")]),
    "raid-log": dict(
        price=4.99, niche="Project Control",
        title="RAID Log Excel Template, Risk Register and Issue Log with Heat Map, Project Risk Management Spreadsheet",
        tags=["raid log", "risk register", "issue log", "risk management", "project risk", "excel template",
              "risk heat map", "pmo template", "assumption log", "dependency log", "project tracker",
              "risk assessment", "project management"],
        benefits=["Risks, assumptions, issues, dependencies", "5x5 heat map and auto top-5 list",
                  "Aging and overdue flags", "Archive closed items in one click"],
        screens=[("Dashboard", "See what matters most", "Heat map, top 5 risks and issues, counts by status"),
                 ("Log", "One log for everything", "Scored, rated and flagged automatically")]),
    "project-budget-tracker": dict(
        price=5.99, niche="Project Control",
        title="Project Budget vs Actual Excel Template, Cost Tracker with Forecast at Completion, Project Budget Spreadsheet",
        tags=["project budget", "budget vs actual", "cost tracker", "excel template", "project cost",
              "budget tracker", "variance report", "forecast tracker", "pmo template", "construction budget",
              "budget spreadsheet", "project finance", "cost report"],
        benefits=["Monthly budget and actuals by category", "Variance to date and forecast at completion",
                  "Biggest overruns ranked automatically", "Month-end snapshots"],
        screens=[("Dashboard", "Are you on budget?", "Variance, forecast and cumulative budget vs. actual"),
                 ("Summary", "Every cost line explained", "Budget to date, actual, variance and forecast"),
                 ("Budget", "Plan by month", "Spread each category across the year")]),
    "resource-capacity-planner": dict(
        price=5.99, niche="Project Control",
        title="Resource Capacity Planner Excel Template, Team Workload and Utilization Heat Map, Resource Planning Spreadsheet",
        tags=["resource planner", "capacity planning", "team workload", "utilization", "excel template",
              "resource allocation", "staff planner", "team capacity", "project staffing", "heat map",
              "workforce planner", "pmo template", "team schedule"],
        benefits=["26-week utilization heat map", "Over-allocation alerts by person",
                  "Capacity vs. demand by week", "Roll the plan forward in one click"],
        screens=[("Utilization", "Spot overload before it happens", "Every person, every week, color coded"),
                 ("Dashboard", "Capacity vs. demand", "Peak utilization and spare hours"),
                 ("Assignments", "Plan hours by project", "One row per person and project")]),
    "milestone-tracker": dict(
        price=4.99, niche="Project Control",
        title="Milestone Tracker Excel Template, Deliverables and Milestone Trend Chart, Project Status Report Spreadsheet",
        tags=["milestone tracker", "deliverables", "project status", "status report", "excel template",
              "milestone chart", "project tracker", "pmo template", "baseline tracker",
              "project deadlines", "project schedule", "slip report", "project planner"],
        benefits=["Baseline vs. forecast vs. actual", "Automatic status and slip in days",
                  "Milestone trend analysis chart", "One-page status report"],
        screens=[("Dashboard", "Status in one page", "Next milestones, slip and the trend of every forecast"),
                 ("Milestones", "Baseline, forecast, actual", "Status and slip calculated for you")]),
    # ------------------------------------------------------------------ Small Business
    "invoice-generator": dict(
        price=5.99, niche="Small Business",
        title="Invoice Template Excel, Invoice Generator with Auto Numbering and PDF Export, Small Business Invoice Tracker",
        tags=["invoice template", "invoice generator", "excel invoice", "small business", "invoice tracker",
              "billing template", "receipt template", "business forms", "editable invoice",
              "contractor invoice", "freelance invoice", "payment tracker", "printable invoice"],
        benefits=["Customer and item lists fill the invoice", "Tax only on taxable items",
                  "Save + PDF + next number in one click", "Paid / unpaid register and dashboard"],
        screens=[("Invoice", "A clean, printable invoice", "Pick the customer and items; totals and tax are automatic"),
                 ("Dashboard", "Know what is paid and what is late", "Invoiced vs. collected and unpaid by age"),
                 ("Register", "Every invoice in one place", "Status, due dates and days overdue")]),
    "quote-builder": dict(
        price=4.99, niche="Small Business",
        title="Quote Template Excel, Estimate Builder with Markup and Deposit, Contractor Quote Spreadsheet, Price Quote Tracker",
        tags=["quote template", "estimate template", "contractor quote", "price quote", "excel template",
              "quotation", "bid template", "small business", "job estimate", "markup calculator",
              "service quote", "proposal template", "pricing sheet"],
        benefits=["Cost + markup price list", "Deposit and acceptance signature block",
                  "Internal margin check that does not print", "Win rate and quoted vs. accepted"],
        screens=[("Quote", "Professional quotes in minutes", "Deposit, tax on materials and an acceptance block"),
                 ("Dashboard", "Track what you win", "Win rate, margin and quoted vs. accepted"),
                 ("Price List", "Consistent margins", "Cost, markup or fixed price for every item")]),
    "inventory-tracker": dict(
        price=5.99, niche="Small Business",
        title="Inventory Tracker Excel Template, Stock Management Spreadsheet with Reorder Alerts, Small Business Inventory",
        tags=["inventory tracker", "stock tracker", "inventory sheet", "excel template", "reorder list",
              "small business", "etsy inventory", "product tracker", "stock control", "warehouse sheet",
              "supply tracker", "shop inventory", "inventory log"],
        benefits=["Stock on hand from every movement", "Reorder and out-of-stock alerts",
                  "Reorder list ready to send", "Stock value and best sellers"],
        screens=[("Dashboard", "Your stock at a glance", "Value, alerts and best sellers of the last 30 days"),
                 ("Products", "Every product, every number", "On hand, status, value and margin"),
                 ("Reorder List", "Know what to order", "Lowest stock first, with suggested quantities")]),
    "crm-pipeline": dict(
        price=5.99, niche="Small Business",
        title="CRM Excel Template, Sales Pipeline Tracker with Follow Up Reminders, Small Business Client Tracker Spreadsheet",
        tags=["crm template", "sales pipeline", "sales tracker", "client tracker", "excel template",
              "lead tracker", "customer tracker", "follow up tracker", "small business", "deal tracker",
              "sales dashboard", "contact list", "realtor crm"],
        benefits=["Weighted pipeline by stage", "Follow-up reminders and to-do list",
                  "Win rate and revenue won by month", "Archive won and lost deals"],
        screens=[("Dashboard", "Your pipeline and your to-dos", "Follow-ups, weighted pipeline and win rate"),
                 ("Deals", "Every opportunity", "Stage, value, next step and follow-up flags")]),
    "mileage-log": dict(
        price=3.99, niche="Small Business",
        title="Mileage Log Excel Template, Mileage Tracker for Taxes, Business Mileage Spreadsheet, Self Employed Vehicle Log",
        tags=["mileage log", "mileage tracker", "mileage spreadsheet", "excel template", "self employed",
              "vehicle log", "car mileage", "tax deduction", "small business", "business miles",
              "gig driver", "travel log", "expense tracker"],
        benefits=["Odometer or miles, round trips doubled", "Rates by purpose, deduction calculated",
                  "Year summary by month and vehicle", "Repeat your last trip in one click"],
        screens=[("Year Summary", "Ready for tax time", "By month and by vehicle, with business-use %"),
                 ("Dashboard", "Miles by month", "Business, medical, charity and personal"),
                 ("Trips", "Log a trip in seconds", "Odometer or miles, with the reason for each trip")]),
    "income-expense-tracker": dict(
        price=5.99, niche="Small Business",
        title="Income and Expense Tracker Excel Template, Small Business Profit and Loss Spreadsheet, Monthly P&L Bookkeeping",
        tags=["income tracker", "expense tracker", "profit and loss", "bookkeeping", "excel template",
              "small business", "profit loss sheet", "business budget", "side hustle", "accounting sheet",
              "cash flow", "self employed", "receipt tracker"],
        benefits=["Monthly profit and loss that builds itself", "Top expense categories",
                  "Missing-receipt check", "Year-end archive in one click"],
        screens=[("Dashboard", "Does your business make money?", "Income, expenses, profit margin and top costs"),
                 ("P&L", "A real monthly P&L", "Income and expense categories, month by month"),
                 ("Transactions", "Quick entry", "Category, account and receipt status")]),
    # ------------------------------------------------------------------ Personal Finance
    "monthly-budget": dict(
        price=4.99, niche="Personal Finance",
        title="Monthly Budget Spreadsheet Excel with Rollover, Envelope Budget Template, Personal Budget Planner and Tracker",
        tags=["budget spreadsheet", "monthly budget", "budget template", "budget planner", "excel budget",
              "envelope budget", "budget tracker", "personal finance", "household budget", "money tracker",
              "family budget", "savings tracker", "zero based budget"],
        benefits=["Plan all 12 months by category", "Rollover: leftover money carries forward",
                  "Month view with % used per category", "Start a new month or year in one click"],
        screens=[("Month View", "Where your money stands", "Available, spent and remaining for every category"),
                 ("Monthly Plan", "Plan the whole year", "Income and spending by month"),
                 ("Budget Tracker", "Rollover, done for you", "Actual, available and remaining all year")]),
    "debt-payoff-planner": dict(
        price=3.99, niche="Personal Finance",
        title="Debt Payoff Planner Excel, Debt Snowball and Avalanche Calculator Spreadsheet, Debt Free Tracker Template",
        tags=["debt payoff", "debt snowball", "debt avalanche", "debt tracker", "excel template",
              "debt free", "payoff planner", "credit card debt", "loan calculator", "budget template",
              "personal finance", "debt planner", "money planner"],
        benefits=["Snowball vs. avalanche vs. minimums", "Your debt-free date and interest saved",
                  "Extra money rolls to the next debt", "Payoff order with dates"],
        screens=[("Dashboard", "Your debt-free date", "Compare strategies and see the interest you save"),
                 ("Payoff Order", "What to pay first", "Every debt with its payoff month"),
                 ("Debts", "Enter what you owe", "Balance, rate, minimum and your monthly budget")]),
    "savings-goals-tracker": dict(
        price=3.99, niche="Personal Finance",
        title="Savings Goals Tracker Excel Template, Savings Plan Spreadsheet, Emergency Fund and Vacation Savings Tracker",
        tags=["savings tracker", "savings goals", "savings plan", "excel template", "emergency fund",
              "money saving", "savings challenge", "budget template", "financial goals", "sinking funds",
              "personal finance", "vacation fund", "goal tracker"],
        benefits=["Up to 12 goals with dates", "How much to save each month",
                  "Projected finish at your pace", "Progress bars and status"],
        screens=[("Dashboard", "Every goal, every month", "Progress, what to save and which goals fall behind"),
                 ("Goals", "Set your targets", "Needed per month and projected finish date")]),
    "expense-tracker": dict(
        price=3.99, niche="Personal Finance",
        title="Expense Tracker Excel Template, Monthly Spending Tracker Spreadsheet with Categories, Personal Expense Log",
        tags=["expense tracker", "spending tracker", "expense log", "excel template", "monthly expenses",
              "budget tracker", "personal finance", "money tracker", "daily expenses", "spending log",
              "budget template", "household budget", "finance tracker"],
        benefits=["Log a purchase in seconds", "Spending by category vs. budget",
                  "Biggest expenses of the month", "Year at a glance heat map"],
        screens=[("Month View", "Where the money went", "Categories, budgets and your biggest expenses"),
                 ("Year", "Your year at a glance", "Every category by month")]),
    "net-worth-tracker": dict(
        price=3.99, niche="Personal Finance",
        title="Net Worth Tracker Excel Template, Monthly Net Worth Spreadsheet, Assets and Liabilities, FIRE Finance Tracker",
        tags=["net worth tracker", "net worth", "fire tracker", "excel template", "wealth tracker",
              "assets tracker", "personal finance", "financial planner", "money tracker", "investment log",
              "debt tracker", "finance dashboard", "retirement plan"],
        benefits=["All your accounts in one place", "Monthly snapshots and trend",
                  "Change vs. last month and since start", "Debt-to-asset ratio"],
        screens=[("Dashboard", "Watch your wealth grow", "Net worth, changes and where it sits"),
                 ("Snapshots", "One column per month", "Balances of every account")]),
    "bill-subscription-tracker": dict(
        price=3.99, niche="Personal Finance",
        title="Bill Tracker Excel Template, Subscription Tracker with Monthly Bill Calendar, Bill Payment Organizer Spreadsheet",
        tags=["bill tracker", "subscription", "bill calendar", "bill organizer", "excel template",
              "monthly bills", "payment tracker", "budget template", "due date tracker", "household bills",
              "personal finance", "money organizer", "bill planner"],
        benefits=["Monthly calendar of what is due", "True monthly and yearly cost",
                  "Upcoming and overdue alerts", "See what cancelling saves"],
        screens=[("Calendar", "Never miss a due date", "Every bill on its day, month by month"),
                 ("Dashboard", "What your bills really cost", "Upcoming payments and savings from cancelling"),
                 ("Bills", "All recurring bills", "Weekly, monthly, quarterly or yearly")]),
    # ------------------------------------------------------------------ Freelancers
    "freelance-time-tracker": dict(
        price=6.99, niche="Freelancers",
        title="Freelance Time Tracker Excel Template with Invoice, Hourly Billing Spreadsheet, Timesheet and Invoice Generator",
        tags=["time tracker", "timesheet", "freelance invoice", "hourly billing", "excel template",
              "freelancer", "invoice generator", "billable hours", "consultant tool", "time log",
              "client billing", "small business", "work hours log"],
        benefits=["Start / stop timer and rounding", "Rate per client",
                  "Invoice from unbilled hours in one click", "Effective hourly rate"],
        screens=[("Invoice", "Hours to invoice in one click", "Unbilled time for the client and period, listed for you"),
                 ("Dashboard", "Know your numbers", "Unbilled work, outstanding invoices and hours per week"),
                 ("Time Log", "Every hour you work", "Billable or not, rounded to your increment")]),
    "client-project-tracker": dict(
        price=4.99, niche="Freelancers",
        title="Client and Project Tracker Excel Template for Freelancers, Project Deadline Tracker, Client Management Spreadsheet",
        tags=["client tracker", "project tracker", "freelancer", "excel template", "client management",
              "deadline tracker", "small business", "project planner", "work tracker", "client list",
              "job tracker", "invoice tracker", "creative business"],
        benefits=["Projects, deadlines and progress", "Fee, paid and balance due",
                  "Deadline alerts and next deadlines", "Revenue by client"],
        screens=[("Dashboard", "Deadlines and money owed", "Next deadlines and revenue by client"),
                 ("Projects", "Every project", "Status, deadline, progress and balance")]),
    "freelance-tax-setaside": dict(
        price=4.99, niche="Freelancers",
        title="Freelance Tax Set Aside Excel Template, Self Employed Income Tracker, Quarterly Estimated Tax Savings Spreadsheet",
        tags=["self employed", "freelance taxes", "tax savings", "quarterly taxes", "excel template",
              "income tracker", "1099 tracker", "tax planner", "freelancer", "side hustle",
              "expense tracker", "business taxes", "tax set aside"],
        benefits=["You choose the % to set aside", "Quarterly targets vs. money set aside",
                  "Next payment date countdown", "Shortfall to move, in one click"],
        screens=[("Dashboard", "Never be short at tax time", "Target, money set aside and the next due date"),
                 ("Quarters", "Quarter by quarter", "Income, expenses, profit, target and taxes paid")]),
    "freelance-rate-calculator": dict(
        price=3.99, niche="Freelancers",
        title="Freelance Rate Calculator Excel Template, Hourly Rate and Project Quote Spreadsheet, Pricing Calculator",
        tags=["rate calculator", "hourly rate", "freelance pricing", "pricing calculator", "excel template",
              "freelancer", "project quote", "day rate", "consultant rate", "pricing template",
              "small business", "quote template", "creative business"],
        benefits=["From take-home pay to hourly rate", "Accounts for non-billable time",
                  "Sensitivity table by billable share", "Phased project quote with deposit"],
        screens=[("Rate Calculator", "Know your real rate", "Minimum and recommended rate, with a sensitivity table"),
                 ("Project Quote", "Quote projects at that rate", "Phases, contingency, discount and deposit")]),
}

BUNDLE_META = {
    "project-control-toolkit": dict(
        price=19.99, title="Project Management Excel Templates Bundle, Gantt Chart, EVM, RAID Log, Budget, Resource and Milestone Tracker",
        tags=["project management", "pmo templates", "gantt chart", "excel bundle", "earned value",
              "raid log", "project budget", "resource planner", "milestone tracker", "project planner",
              "risk register", "project controls", "template bundle"]),
    "small-business-toolkit": dict(
        price=17.99, title="Small Business Excel Templates Bundle, Invoice, Quote, Inventory, CRM, Mileage Log and Profit and Loss",
        tags=["small business", "business bundle", "invoice template", "excel bundle", "inventory tracker",
              "crm template", "mileage log", "profit and loss", "quote template", "bookkeeping",
              "business planner", "etsy seller tools", "template bundle"]),
    "personal-finance-kit": dict(
        price=12.99, title="Personal Finance Excel Templates Bundle, Budget Spreadsheet, Debt Payoff, Savings, Net Worth and Bill Tracker",
        tags=["budget bundle", "personal finance", "budget spreadsheet", "debt payoff", "savings tracker",
              "net worth tracker", "bill tracker", "expense tracker", "excel bundle", "budget planner",
              "money planner", "financial planner", "template bundle"]),
    "freelancer-kit": dict(
        price=12.99, title="Freelancer Excel Templates Bundle, Time Tracker with Invoice, Client Tracker, Tax Set Aside and Rate Calculator",
        tags=["freelancer", "freelance bundle", "time tracker", "client tracker", "self employed",
              "rate calculator", "excel bundle", "freelance invoice", "tax set aside", "consultant tools",
              "small business", "side hustle", "template bundle"]),
    "everything-bundle": dict(
        price=34.99, title="Excel Templates Mega Bundle, 22 Spreadsheets for Business, Project Management, Budget and Freelancers",
        tags=["excel bundle", "mega bundle", "spreadsheet bundle", "excel templates", "business bundle",
              "budget spreadsheet", "project management", "invoice template", "gantt chart", "freelancer",
              "small business", "personal finance", "template bundle"]),
}


def validate():
    problems = []
    for key, m in {**L, **BUNDLE_META}.items():
        if len(m["title"]) > 140:
            problems.append(f"{key}: title {len(m['title'])} chars")
        if len(m["tags"]) != 13:
            problems.append(f"{key}: {len(m['tags'])} tags")
        for t in m["tags"]:
            if len(t) > 20:
                problems.append(f"{key}: tag '{t}' {len(t)} chars")
        for t in m["tags"]:   # Etsy: letters, numbers, spaces, - ' only
            if re.search(r"[^\w\s\-']", t) or "_" in t:
                problems.append(f"{key}: tag '{t}' has characters Etsy rejects")
        for ch in "%:&+":     # Etsy: each of these at most once in a title
            if m["title"].count(ch) > 1:
                problems.append(f"{key}: title uses '{ch}' more than once")
        if len(set(m["tags"])) != 13:
            problems.append(f"{key}: duplicate tags")
    return problems


if __name__ == "__main__":
    print(validate() or "all listings valid")
