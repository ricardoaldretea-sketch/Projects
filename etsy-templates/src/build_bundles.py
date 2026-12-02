"""Build the bundle ZIPs in dist/bundles/ (one ZIP per Etsy listing).

    python src/build_bundles.py            # after python src/build.py (on Windows for .xlsm)

Each ZIP holds a "Start Here" PDF index and one folder per template with its .xlsm,
.xlsx, User Guide and README. Run it after the .xlsm files exist; it warns if any is
missing.
"""
from __future__ import annotations

import importlib
import sys
import zipfile
from pathlib import Path

SRC = Path(__file__).resolve().parent
ROOT = SRC.parent
sys.path.insert(0, str(SRC))

from reportlab.lib.pagesizes import LETTER  # noqa: E402
from reportlab.lib.units import inch  # noqa: E402
from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer  # noqa: E402

import docs_builder as D  # noqa: E402
from build import TEMPLATES  # noqa: E402

PC = ["gantt-chart-planner", "evm-tracker", "raid-log", "project-budget-tracker",
      "resource-capacity-planner", "milestone-tracker"]
SB = ["invoice-generator", "quote-builder", "inventory-tracker", "crm-pipeline", "mileage-log",
      "income-expense-tracker"]
PF = ["monthly-budget", "debt-payoff-planner", "savings-goals-tracker", "expense-tracker",
      "net-worth-tracker", "bill-subscription-tracker"]
FL = ["freelance-time-tracker", "client-project-tracker", "freelance-tax-setaside",
      "freelance-rate-calculator"]

BUNDLES = {
    "project-control-toolkit": ("Project Control Toolkit", "Six templates to plan, track and "
                                "report projects like a PMO", [("Project Control", PC)]),
    "small-business-toolkit": ("Small Business Toolkit", "Six templates to quote, invoice, sell "
                               "and know your numbers", [("Small Business", SB)]),
    "personal-finance-kit": ("Personal Finance Kit", "Six templates to budget, save, pay off "
                             "debt and grow your net worth", [("Personal Finance", PF)]),
    "freelancer-kit": ("Freelancer Kit", "Four templates to track time, clients, taxes and "
                       "rates", [("Freelancers", FL)]),
    "everything-bundle": ("Everything Bundle", "All 22 templates: project control, small "
                          "business, personal finance and freelancing",
                          [("Project Control", PC), ("Small Business", SB),
                           ("Personal Finance", PF), ("Freelancers", FL)]),
}


def spec_of(slug):
    return importlib.import_module(TEMPLATES[slug]).SPEC


def index_pdf(title, tagline, groups, out: Path):
    st = D.st

    def page(canvas, doc):
        w, h = LETTER
        canvas.saveState()
        if doc.page == 1:
            canvas.setFillColor(D.MUTED)
            canvas.setFont("Helvetica-Bold", 8)
            canvas.drawString(0.75 * inch, h - 0.62 * inch, "START HERE")
            canvas.setFillColor(D.INK)
            canvas.setFont("Times-Roman", 30)
            canvas.drawString(0.75 * inch, h - 1.05 * inch, title)
            canvas.setStrokeColor(D.ACCENT)
            canvas.line(0.75 * inch, h - 1.25 * inch, w - 0.75 * inch, h - 1.25 * inch)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(D.MUTED)
        canvas.drawString(0.75 * inch, 0.5 * inch, title)
        canvas.drawRightString(w - 0.75 * inch, 0.5 * inch, f"Page {doc.page}")
        canvas.restoreState()

    doc = SimpleDocTemplate(str(out), pagesize=LETTER, leftMargin=0.75 * inch,
                            rightMargin=0.75 * inch, topMargin=0.75 * inch,
                            bottomMargin=0.8 * inch, title=f"{title} - Start Here", author="")
    f = [Spacer(1, 0.75 * inch), Paragraph(f"<i>{tagline}</i>", st["body"])]
    f += [Paragraph("Getting started", st["h1"]), D.callout("Three steps", [
        "<b>1. Unzip first.</b> Windows: right-click the .zip > Properties > check <b>Unblock</b> "
        "> OK, then right-click > Extract All. (This lets the macros run.)",
        "<b>2. Open a template folder.</b> Use the <b>.xlsm</b> on Windows (buttons and "
        "automation) or the <b>.xlsx</b> on Mac, Excel for the web or iPad.",
        "<b>3. Read its Start Here sheet.</b> Every template opens with example data so you "
        "can see how it works; click Clear Sample Data when you are ready.",
    ])]
    n = 0
    for group, slugs in groups:
        f.append(Paragraph(f"{group} ({len(slugs)})", st["h1"]))
        for slug in slugs:
            n += 1
            sp = spec_of(slug)
            f.append(KeepTogether([
                Paragraph(f"{n:02d}  {sp.name}", st["h2"]),
                Paragraph(sp.tagline, st["body"]),
                Paragraph("Buttons: " + ", ".join(cap for cap, _ in sp.macros), st["small"]),
                Spacer(1, 4)]))
    f += [D.KeepTogether([
        Paragraph("Every template includes", st["h1"]),
        D.bullets(["Two versions: .xlsm (with macros) and .xlsx (no macros).",
                   "A User Guide PDF with setup steps and answers to common questions.",
                   "Unlocked, commented VBA code: the macros only work inside the workbook "
                   "(no internet, no other files).",
                   "Sheets protected without a password, so you can customize everything."]),
        Paragraph("License", st["h1"]),
        Paragraph("For your personal use or internal use in your business. You may not resell, "
                  "share or redistribute the files, modified or not.", st["body"]),
        Spacer(1, 6),
        Paragraph("Questions? Contact us through the shop where you bought this bundle.", st["body"])])]
    doc.build(f, onFirstPage=page, onLaterPages=page)


def build_bundle(key: str) -> tuple[Path, list[str]]:
    title, tagline, groups = BUNDLES[key]
    out_dir = ROOT / "dist" / "bundles"
    out_dir.mkdir(parents=True, exist_ok=True)
    idx = ROOT / "build" / "bundles" / f"{title} - Start Here.pdf"
    idx.parent.mkdir(parents=True, exist_ok=True)
    index_pdf(title, tagline, groups, idx)
    zpath = out_dir / f"{title}.zip"
    missing = []
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(idx, f"{title}/00 Start Here - {title}.pdf")
        n = 0
        for group, slugs in groups:
            for slug in slugs:
                n += 1
                sp = spec_of(slug)
                folder = f"{title}/{n:02d} {sp.name}"
                if len(groups) > 1:
                    folder = f"{title}/{group}/{n:02d} {sp.name}"
                d = ROOT / "dist" / slug
                for fname in (f"{sp.name}.xlsm", f"{sp.name}.xlsx", f"{sp.name} - User Guide.pdf",
                              "README.txt"):
                    p = d / fname
                    if p.exists():
                        z.write(p, f"{folder}/{fname}")
                    elif fname.endswith(".xlsm"):
                        missing.append(sp.name)
                    else:
                        raise FileNotFoundError(f"{p} missing: run python src/build.py first")
    return zpath, missing


if __name__ == "__main__":
    keys = sys.argv[1:] or list(BUNDLES)
    for k in keys:
        z, missing = build_bundle(k)
        size = z.stat().st_size / 1e6
        print(f"{z.relative_to(ROOT)}  {size:.1f} MB" + ("  (over Etsy's 20 MB limit!)" if size > 20 else ""))
        if missing:
            print(f"   WARNING: no .xlsm yet for {len(missing)} template(s); rebuild on Windows "
                  "with Excel before uploading.")
