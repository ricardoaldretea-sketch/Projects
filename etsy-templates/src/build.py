"""Build templates.

    python src/build.py                 # all pilots: .xlsx + base for .xlsm (+ .xlsm on Windows)
    python src/build.py invoice-generator
    python src/build.py --no-com        # skip the Excel COM step

Outputs: dist/<slug>/<Name>.xlsx, build/<slug>/<Name>_base.xlsx + manifest.json,
and (Windows + Excel) dist/<slug>/<Name>.xlsm.
"""
from __future__ import annotations

import argparse
import importlib
import sys
from pathlib import Path

SRC = Path(__file__).resolve().parent
sys.path.insert(0, str(SRC))

from builders.common import run_builder  # noqa: E402

TEMPLATES = {
    "invoice-generator": "builders.invoice_generator",
    "monthly-budget": "builders.monthly_budget",
    "gantt-chart-planner": "builders.gantt_chart_planner",
    "raid-log": "builders.raid_log",
    "evm-tracker": "builders.evm_tracker",
    "project-budget-tracker": "builders.project_budget",
    "resource-capacity-planner": "builders.resource_capacity",
    "milestone-tracker": "builders.milestone_tracker",
    "inventory-tracker": "builders.inventory_tracker",
    "crm-pipeline": "builders.crm_pipeline",
    "mileage-log": "builders.mileage_log",
    "income-expense-tracker": "builders.income_expense",
    "quote-builder": "builders.quote_builder",
    "debt-payoff-planner": "builders.debt_payoff",
    "savings-goals-tracker": "builders.savings_goals",
    "expense-tracker": "builders.expense_tracker",
    "net-worth-tracker": "builders.net_worth",
    "bill-subscription-tracker": "builders.bill_tracker",
    "freelance-time-tracker": "builders.freelance_time",
    "client-project-tracker": "builders.client_projects",
    "freelance-tax-setaside": "builders.freelance_tax",
    "freelance-rate-calculator": "builders.rate_calculator",
}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("slugs", nargs="*", help="templates to build (default: all)")
    ap.add_argument("--no-com", action="store_true", help="skip the Excel COM .xlsm step")
    ap.add_argument("--no-docs", action="store_true", help="skip guide PDF and README")
    args = ap.parse_args(argv)
    slugs = args.slugs or list(TEMPLATES)
    for slug in slugs:
        mod = importlib.import_module(TEMPLATES[slug])
        for out in run_builder(mod):
            print(f"[xlsx] {out.relative_to(SRC.parent)}")
        if not args.no_docs:
            import docs_builder
            for out in docs_builder.build_docs(mod.SPEC):
                print(f"[docs] {out.relative_to(SRC.parent)}")
    if not args.no_com:
        import build_xlsm
        import excel_com
        if excel_com.com_available():
            for slug in slugs:
                print(f"[xlsm] {build_xlsm.build_xlsm(slug).relative_to(SRC.parent)}")
        else:
            print("[xlsm] skipped: Excel COM not available (run on Windows with Excel)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
