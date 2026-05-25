#!/usr/bin/env python3
"""
ADFinance Odoo Scope Estimator — v1 Output Mode

Usage:
  python3 estimate.py <filled-scope-template.xlsx> --project "Client Name" [options]

Reads a consultant-filled scope-interview-template.xlsx and produces:
  outputs/<project>-estimator.xlsx   — hour estimate with both Must Have and Full Scope
  outputs/<project>-rationale.md     — analysis, flags, and pricing metadata block
"""

import argparse
import os
import sys
from datetime import date

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError:
    print("ERROR: openpyxl not installed. Run: python3 -m pip install openpyxl")
    sys.exit(1)


# ─────────────────────────────────────────────────────────────────────────────
# PIECE 1: CONSTANTS
# Every number and rule here was a deliberate business decision by ADFinance.
# Change these to tune the estimator — do not hardcode values elsewhere.
# ─────────────────────────────────────────────────────────────────────────────

# Base implementation hours per module (expanded structure: Purchase + Inventory split)
MODULE_RATES = {
    "CRM":               5,
    "SALES_INVOICING":  20,
    "ACCOUNTING":       30,
    "PROJECT_TIMESHEET":10,
    "PURCHASE":         15,   # MVP1 (Procure to Pay) — split from original INVENTORY & PURCHASE
    "INVENTORY":        15,   # MVP3 (Warehouse Mgmt) — split from original INVENTORY & PURCHASE
    "MRP":              20,
    "POS":              10,
    "MARKETING":        10,
    "HR":               10,
    "WEBSITE_ECOMMERCE":15,
    "HELPDESK":          5,
    # No FIELD_SERVICE — ADFinance does not sell this module
    "FILES_IMPORT":      5,   # multiplied by number of files, not a toggle
    "MULTI_COMPANY":    30,   # flat rate if multi-company is needed
    "MVP0_BASE":        10,   # fixed overhead on every project (project kick-off, Odoo setup)
    "MVP11_GOLIVE":     10,   # fixed overhead on every project (UAT, go-live support)
}

TRAINING_RATE    = 0.20   # training = 20% of total implementation hours
CONTINGENCY_RATE = 0.20   # contingency = 20% of (implementation + training)

# Complexity multiplier applied to variable module hours only (not fixed overheads)
# High is capped at 1.15x in v1 — revisit after collecting real project data
COMPLEXITY_MULTIPLIER = {
    "low":    1.00,
    "medium": 1.15,
    "high":   1.15,   # flag in rationale but same multiplier as medium in v1
}

# Exchange rates stored as metadata — NOT used for any calculation in v1
EXCHANGE_RATES = {
    "USD_TO_RWF": 1466,
    "EUR_TO_RWF": 1700,
    # Derived: 1 USD = 1466/1700 EUR ≈ 0.862 EUR
}

# Hourly rates per tier — stored as metadata only in v1
HOURLY_RATES = {
    "standard": {"USD": 28, "EUR": 24, "RWF": 40_000},
    "premium":  {"USD": 40, "EUR": 34, "RWF": 60_000},
}

# MVP6 (Order to Cash) sub-flow keywords that drive separate estimator toggles.
# Any active MVP6 flow whose label contains one of these keywords sets that toggle.
# Flows that don't match any keyword fall through to SALES_INVOICING.
MVP6_POS_KEYWORDS       = ["point of sale", "pos"]
MVP6_WEBSITE_KEYWORDS   = ["ecommerce", "e-commerce", "website"]
MVP6_HELPDESK_KEYWORDS  = ["helpdesk", "after sales"]

# Keyword → category mapping for MVP10 (Integrations) and MVP12 (Custom Flows)
# These items get ZERO hours in the estimate — consultant prices them separately
INTEGRATION_KEYWORDS = {
    "mobile money":      "Mobile Money Integration",
    "mpesa":             "Mobile Money Integration",
    "m-pesa":            "Mobile Money Integration",
    "momo":              "Mobile Money Integration",
    "airtel money":      "Mobile Money Integration",
    "mtn":               "Mobile Money Integration",
    "tax":               "Electronic Billing / Tax Authority Integration",
    "etims":             "Electronic Billing / Tax Authority Integration",
    "etax":              "Electronic Billing / Tax Authority Integration",
    "revenue authority": "Electronic Billing / Tax Authority Integration",
    "fiscal":            "Electronic Billing / Tax Authority Integration",
    "bank":              "Banking / Payment Gateway Integration",
    "payment gateway":   "Banking / Payment Gateway Integration",
    "pesalink":          "Banking / Payment Gateway Integration",
    "flutterwave":       "Banking / Payment Gateway Integration",
    "paystack":          "Banking / Payment Gateway Integration",
    "stripe":            "Banking / Payment Gateway Integration",
    "studio":            "Studio Customization (Low-Code)",
    "no-code":           "Studio Customization (Low-Code)",
    "low-code":          "Studio Customization (Low-Code)",
    "develop":           "Pure Development (Custom Code)",
    "custom module":     "Pure Development (Custom Code)",
    "custom code":       "Pure Development (Custom Code)",
    "report":            "Reporting Customization",
    "dashboard":         "Reporting Customization",
    "analytics":         "Reporting Customization",
}

# Section header labels that appear in column A of detail sheets — skip these rows
SECTION_HEADERS = {
    "standard flows", "custom flows", "lead sources",
    "integrations (external websites, systems)",
    "general notes - consultant 1:", "general notes - consultant 2:",
    "appraisal", "self - service", "payroll",
    "actions (ad)", "actions (ad / client)",
}

# Column header labels that appear in column B of the header row — skip these rows
COLUMN_HEADERS = {
    "actions (ad)", "actions (ad / client)", "risk / complexity",
    "implementation type", "in or out of scope", "initial implementation proposal",
}


# ─────────────────────────────────────────────────────────────────────────────
# PIECE 2: READER
# Opens the scope template and extracts all the TRUE/FALSE decisions,
# complexity ratings, and priorities a consultant entered.
# ─────────────────────────────────────────────────────────────────────────────

def is_true(value):
    """Convert any cell value to a Python bool. Handles boolean, int, and string forms."""
    if value is None:
        return False
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value == 1
    if isinstance(value, str):
        return value.strip().upper() in ("TRUE", "1", "YES")
    return False


def read_complexity(value):
    """Extract complexity level from a cell. Defaults to 'low' if empty."""
    if not value:
        return "low"
    v = str(value).lower()
    if "high" in v:
        return "high"
    if "medium" in v:
        return "medium"
    return "low"


def read_impl_type(value):
    """Extract implementation type from a cell. Defaults to 'standard'."""
    if not value:
        return "standard"
    v = str(value).lower()
    if "develop" in v:
        return "development"
    if "3rd" in v or "third" in v or "party" in v:
        return "3rd_party"
    return "standard"


def read_priority(value):
    """Extract scope priority from a cell. Defaults to 'must_have' if empty."""
    if not value:
        return "must_have"
    v = str(value).lower()
    if "out" in v:
        return "out"
    if "will" in v:
        return "will_have"
    return "must_have"


def categorize_integration(label):
    """Map a consultant-typed integration/custom label to a generic East Africa category."""
    if not label:
        return "Other"
    lower = label.lower()
    for keyword, category in INTEGRATION_KEYWORDS.items():
        if keyword in lower:
            return category
    return "Other"


def read_detail_sheet(ws):
    """
    Read a single MVP detail sheet and return a list of flow dicts.

    Each flow has:
      label      — the flow name (string, may be empty for custom/blank rows)
      active     — whether the consultant toggled this flow ON (bool)
      complexity — 'low' | 'medium' | 'high'
      impl_type  — 'standard' | 'development' | '3rd_party'
      priority   — 'must_have' | 'will_have' | 'out'
    """
    flows = []
    for row in ws.iter_rows():
        a_val = row[0].value  # toggle (column A)
        b_val = row[1].value if len(row) > 1 else None  # flow label (column B)
        d_val = row[3].value if len(row) > 3 else None  # complexity (column D)
        e_val = row[4].value if len(row) > 4 else None  # implementation type (column E)
        f_val = row[5].value if len(row) > 5 else None  # priority (column F)

        # Skip section headers in column A (text strings like "Standard Flows")
        if isinstance(a_val, str) and a_val.strip().lower() in SECTION_HEADERS:
            continue

        # Skip if column A doesn't look like a toggle.
        # None is allowed when B has a label — it means the formula cell has no cached
        # value (happens when saved programmatically). Treat as inactive (False).
        # Any non-toggle string that isn't TRUE/FALSE/0/1 means it's a data row, skip it.
        if a_val is None:
            if not b_val:   # both A and B empty — blank row, skip
                continue
            # A=None but B has label: treat as inactive toggle
        elif not isinstance(a_val, (bool, int, float)):
            if not (isinstance(a_val, str) and a_val.strip().upper() in ("TRUE", "FALSE", "0", "1")):
                continue

        # Skip if column B contains a column header label (these appear in the header row)
        if isinstance(b_val, str) and b_val.strip().lower() in COLUMN_HEADERS:
            continue

        label = str(b_val).strip() if b_val else ""

        flows.append({
            "label":     label,
            "active":    is_true(a_val),
            "complexity": read_complexity(d_val),
            "impl_type": read_impl_type(e_val),
            "priority":  read_priority(f_val),
        })

    return flows


def read_scope_template(filepath):
    """
    Main reader: opens the scope template and reads all 13 MVP detail sheets.

    Returns a dict: { mvp_number (int) -> list_of_flows }
    MVP0 through MVP12.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    sheets = wb.sheetnames

    # Map MVP number to sheet name. Must match "MVP{n}" followed by a non-digit
    # (space, colon, end) so that "MVP1" doesn't match "MVP10" or "MVP11".
    mvp_sheet_map = {}
    for name in sheets:
        for n in range(13):
            prefix = f"MVP{n}"
            if name.upper().startswith(prefix.upper()):
                next_char_pos = len(prefix)
                if next_char_pos >= len(name) or not name[next_char_pos].isdigit():
                    mvp_sheet_map[n] = name
                    break

    result = {}
    for mvp_num in range(13):
        sheet_name = mvp_sheet_map.get(mvp_num)
        if sheet_name:
            result[mvp_num] = read_detail_sheet(wb[sheet_name])
        else:
            result[mvp_num] = []

    return result


# ─────────────────────────────────────────────────────────────────────────────
# PIECE 3: MAPPER
# This is the agent's intelligence: it takes the raw flow data and applies
# the ADFinance mapping rules to produce two estimates (Must Have and Full Scope).
# ─────────────────────────────────────────────────────────────────────────────

def any_flow_active(flows, priority_set):
    """Return True if any flow is active AND has a priority in the given set."""
    return any(f["active"] and f["priority"] in priority_set for f in flows if f["label"])


def named_flows(flows):
    """Return only flows that have a non-empty label (skip blank custom slots)."""
    return [f for f in flows if f["label"]]


def count_active(flows):
    """Count active flows that are not explicitly OUT of scope."""
    return len([f for f in flows if f["active"] and f["priority"] != "out"])


def compute_complexity(all_active_flows):
    """
    Given all active named flows across the project, determine the overall profile.
    Returns 'high' if any High items, 'medium' if majority are Medium, else 'low'.
    """
    counts = {"low": 0, "medium": 0, "high": 0}
    for f in all_active_flows:
        counts[f["complexity"]] += 1
    total = sum(counts.values())
    if total == 0:
        return "low"
    if counts["high"] > 0:
        return "high"
    if counts["medium"] > total / 2:
        return "medium"
    return "low"


def apply_mapping(mvps, import_file_count=1, companies=1):
    """
    Apply the ADFinance mapping rules to produce estimate data.

    mvps: dict from read_scope_template()
    import_file_count: how many legacy data files to import (asked at CLI)
    companies: total number of companies (default 1); if 1, auto-detects 2 when inter-company flow found

    Returns a dict with all the data needed to write the Excel and Markdown outputs.
    """
    must_have = {"must_have"}
    full_scope = {"must_have", "will_have"}

    modules = {"must_have": {}, "full": {}}
    fractions = {}   # module name -> "active/total" string for rationale

    # ── Simple 1:1 mappings ──────────────────────────────────────────────────

    simple_mappings = [
        (1,  "PURCHASE"),          # MVP1: Procure to Pay
        (2,  "MRP"),               # MVP2: Manufacturing
        (3,  "INVENTORY"),         # MVP3: Inventory
        (4,  "MARKETING"),         # MVP4: Marketing & Communications
        (5,  "CRM"),               # MVP5: Lead to Quotation
        (7,  "PROJECT_TIMESHEET"), # MVP7: Project Management (Services)
        (8,  "ACCOUNTING"),        # MVP8: Finance & Accounting
        (9,  "HR"),                # MVP9: Human Resources
    ]

    for mvp_num, module_key in simple_mappings:
        flows = named_flows(mvps.get(mvp_num, []))
        modules["must_have"][module_key] = 1 if any_flow_active(flows, must_have) else 0
        modules["full"][module_key]      = 1 if any_flow_active(flows, full_scope) else 0
        if flows:
            active = count_active(flows)
            fractions[module_key] = f"{active}/{len(flows)}"

    # ── MVP6 fan-out: Order to Cash → up to 4 estimator toggles ─────────────

    mvp6 = named_flows(mvps.get(6, []))

    def mvp6_sub(keywords, priority_set):
        return any(
            f["active"] and f["priority"] in priority_set
            and any(kw in f["label"].lower() for kw in keywords)
            for f in mvp6
        )

    def mvp6_sales(priority_set):
        all_sub = MVP6_POS_KEYWORDS + MVP6_WEBSITE_KEYWORDS + MVP6_HELPDESK_KEYWORDS
        return any(
            f["active"] and f["priority"] in priority_set
            and not any(kw in f["label"].lower() for kw in all_sub)
            for f in mvp6
        )

    for scope_key, priority_set in [("must_have", must_have), ("full", full_scope)]:
        modules[scope_key]["SALES_INVOICING"]   = 1 if mvp6_sales(priority_set) else 0
        modules[scope_key]["POS"]               = 1 if mvp6_sub(MVP6_POS_KEYWORDS, priority_set) else 0
        modules[scope_key]["WEBSITE_ECOMMERCE"] = 1 if mvp6_sub(MVP6_WEBSITE_KEYWORDS, priority_set) else 0
        modules[scope_key]["HELPDESK"]          = 1 if mvp6_sub(MVP6_HELPDESK_KEYWORDS, priority_set) else 0

    if mvp6:
        fractions["MVP6 (Order to Cash)"] = f"{count_active(mvp6)}/{len(mvp6)}"

    # ── Files to import and multi-company ────────────────────────────────────

    for scope_key in ("must_have", "full"):
        modules[scope_key]["FILES_IMPORT"] = import_file_count

    if companies == 1:
        # Auto-detect: inter-company procurement flow in MVP1 implies at least 2 companies
        auto_mc = any(
            f["active"] and "inter-company" in f["label"].lower()
            for f in mvps.get(1, []) if f["label"]
        )
        effective_companies = 2 if auto_mc else 1
    else:
        effective_companies = companies

    mc_multiplier = max(0, effective_companies - 1)
    for scope_key in ("must_have", "full"):
        modules[scope_key]["MULTI_COMPANY"] = mc_multiplier

    # ── Complexity profile across all active named flows ─────────────────────

    all_active = [
        f for n in range(1, 10)
        for f in named_flows(mvps.get(n, []))
        if f["active"] and f["priority"] != "out"
    ]
    complexity = compute_complexity(all_active)
    multiplier = COMPLEXITY_MULTIPLIER[complexity]

    high_items = [f for f in all_active if f["complexity"] == "high"]

    # ── Integration and custom flow flags (MVP10 + MVP12) ────────────────────

    integration_flags = []
    for mvp_num in (10, 12):
        for f in mvps.get(mvp_num, []):
            if f["active"] and f["label"]:
                integration_flags.append({
                    "mvp":        mvp_num,
                    "label":      f["label"],
                    "category":   categorize_integration(f["label"]),
                    "complexity": f["complexity"],
                    "impl_type":  f["impl_type"],
                })

    # ── OUT items ─────────────────────────────────────────────────────────────

    out_items = [
        f for n in range(1, 10)
        for f in named_flows(mvps.get(n, []))
        if f["active"] and f["priority"] == "out"
    ]

    # ── Hour calculations ─────────────────────────────────────────────────────

    def calc_hours(mod):
        # Variable module hours — subject to complexity multiplier
        var_hrs = 0
        for key in ("CRM", "SALES_INVOICING", "ACCOUNTING", "PROJECT_TIMESHEET",
                    "PURCHASE", "INVENTORY", "MRP", "POS", "MARKETING",
                    "HR", "WEBSITE_ECOMMERCE", "HELPDESK"):
            var_hrs += MODULE_RATES[key] * mod.get(key, 0)
        var_hrs += MODULE_RATES["FILES_IMPORT"]  * mod.get("FILES_IMPORT", 0)
        var_hrs += MODULE_RATES["MULTI_COMPANY"] * mod.get("MULTI_COMPANY", 0)

        var_adj  = round(var_hrs * multiplier, 1)
        fixed    = MODULE_RATES["MVP0_BASE"] + MODULE_RATES["MVP11_GOLIVE"]  # 20 hrs always
        impl     = var_adj + fixed
        training = round(impl * TRAINING_RATE, 1)
        cont     = round((impl + training) * CONTINGENCY_RATE, 1)
        total    = round(impl + training + cont, 1)
        return {
            "variable_base":  round(var_hrs, 1),
            "complexity_adj": round(var_adj - var_hrs, 1),
            "fixed":          fixed,
            "implementation": round(impl, 1),
            "training":       training,
            "contingency":    cont,
            "total":          total,
        }

    return {
        "modules_must_have":    modules["must_have"],
        "modules_full":         modules["full"],
        "hours_must_have":      calc_hours(modules["must_have"]),
        "hours_full":           calc_hours(modules["full"]),
        "complexity":           complexity,
        "multiplier":           multiplier,
        "high_items":           high_items,
        "fractions":            fractions,
        "integration_flags":    integration_flags,
        "out_items":            out_items,
        "companies":            effective_companies,
    }


# ─────────────────────────────────────────────────────────────────────────────
# PIECE 4: EXCEL WRITER
# Builds the output estimator spreadsheet with the expanded module structure.
# Two columns show Must Have hours and Full Scope hours side by side.
# ─────────────────────────────────────────────────────────────────────────────

# Display names for modules in the Excel and rationale (key → label)
MODULE_DISPLAY = [
    ("CRM",               "CRM (Lead to Quotation)"),
    ("SALES_INVOICING",   "Sales & Invoicing (Order to Cash)"),
    ("ACCOUNTING",        "Finance & Accounting"),
    ("PROJECT_TIMESHEET", "Project & Timesheet"),
    ("PURCHASE",          "Purchase (Procure to Pay)"),
    ("INVENTORY",         "Inventory (Warehouse Mgmt)"),
    ("MRP",               "Manufacturing (MRP)"),
    ("POS",               "Point of Sale (POS)"),
    ("MARKETING",         "Marketing & Communications"),
    ("HR",                "Human Resources"),
    ("WEBSITE_ECOMMERCE", "Website & E-Commerce"),
    ("HELPDESK",          "Helpdesk / After Sales"),
]


def style(cell, bold=False, bg=None, color="000000", size=None, align=None):
    """Apply common styles to a cell without repeating boilerplate."""
    if bold or color != "000000" or size:
        cell.font = Font(bold=bold, color=color, size=size)
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)
    if align:
        cell.alignment = Alignment(horizontal=align)


def write_estimator_excel(estimate, project_name, output_dir):
    wb = Workbook()
    ws = wb.active
    ws.title = "Estimate"

    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16

    # Row 1 — project header
    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = f"ADFinance — Odoo Implementation Estimate: {project_name}  |  {date.today().isoformat()}"
    style(c, bold=True, bg="1F3864", color="FFFFFF", size=12)

    # Row 2 — blank spacer
    # Row 3 — column headers
    for col, label in enumerate(["Module", "Base Rate (hrs)", "Must Have (hrs)", "Full Scope (hrs)"], 1):
        c = ws.cell(row=3, column=col, value=label)
        style(c, bold=True, bg="BDD7EE", align="center")

    # Rows 4+ — module lines
    row = 4
    for key, label in MODULE_DISPLAY:
        rate  = MODULE_RATES[key]
        mh    = estimate["modules_must_have"].get(key, 0)
        fs    = estimate["modules_full"].get(key, 0)
        mh_h  = rate * mh
        fs_h  = rate * fs

        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=rate)
        ws.cell(row=row, column=3, value=mh_h if mh_h else "—")
        ws.cell(row=row, column=4, value=fs_h if fs_h else "—")

        if mh or fs:  # highlight active modules in green
            for col in range(1, 5):
                ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor="E2EFDA")

        row += 1

    # Data import row
    n = estimate["modules_full"].get("FILES_IMPORT", 0)
    ws.cell(row=row, column=1, value=f"Data Import ({n} file{'s' if n != 1 else ''})")
    ws.cell(row=row, column=2, value=f"{MODULE_RATES['FILES_IMPORT']} hrs/file")
    ws.cell(row=row, column=3, value=5 * n)
    ws.cell(row=row, column=4, value=5 * n)
    row += 1

    # Multi-company row
    n_co = estimate.get("companies", 1)
    mc_hrs = MODULE_RATES["MULTI_COMPANY"] * max(0, n_co - 1)
    co_word = "company" if n_co == 1 else "companies"
    ws.cell(row=row, column=1, value=f"Multi-Company Setup ({n_co} {co_word})")
    ws.cell(row=row, column=2, value=f"30 × (N−1)")
    ws.cell(row=row, column=3, value=mc_hrs if mc_hrs else "—")
    ws.cell(row=row, column=4, value=mc_hrs if mc_hrs else "—")
    row += 2

    # Fixed overhead rows
    for label, key in [("Base Setup Overhead (MVP0)", "MVP0_BASE"), ("Go-Live Setup Overhead (MVP11)", "MVP11_GOLIVE")]:
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=3, value=MODULE_RATES[key])
        ws.cell(row=row, column=4, value=MODULE_RATES[key])
        for col in range(1, 5):
            ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor="FFF2CC")
        row += 1

    row += 1

    # Complexity note if applicable
    if estimate["complexity"] != "low":
        note = f"Complexity: {estimate['complexity'].upper()} profile — {estimate['multiplier']}x applied to variable module hours"
        c = ws.cell(row=row, column=1, value=note)
        style(c, color="C00000", bold=True)
        row += 2

    # Summary block header
    for col, label in enumerate(["", "Must Have", "Full Scope"], 2):
        c = ws.cell(row=row, column=col, value=label)
        style(c, bold=True, bg="BDD7EE", align="center")
    row += 1

    mh = estimate["hours_must_have"]
    fs = estimate["hours_full"]

    for label, mh_val, fs_val in [
        ("Variable Module Hours (before multiplier)", mh["variable_base"],  fs["variable_base"]),
        ("Complexity Adjustment",                     mh["complexity_adj"], fs["complexity_adj"]),
        ("Fixed Overheads (MVP0 + MVP11)",            mh["fixed"],          fs["fixed"]),
        ("Implementation Total",                      mh["implementation"], fs["implementation"]),
        ("Training (20%)",                            mh["training"],       fs["training"]),
        ("Contingency (20%)",                         mh["contingency"],    fs["contingency"]),
    ]:
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=3, value=mh_val)
        ws.cell(row=row, column=4, value=fs_val)
        row += 1

    # Total row
    for col, val in [(1, "TOTAL HOURS"), (3, mh["total"]), (4, fs["total"])]:
        c = ws.cell(row=row, column=col, value=val)
        style(c, bold=True, bg="1F3864", color="FFFFFF", size=12)

    os.makedirs(output_dir, exist_ok=True)
    out_path = os.path.join(output_dir, f"{project_name.replace(' ', '-')}-estimator.xlsx")
    wb.save(out_path)
    return out_path


# ─────────────────────────────────────────────────────────────────────────────
# PIECE 5: MARKDOWN WRITER
# Produces the rationale document: pricing metadata, both estimates,
# module fractions, complexity flags, integration list, and OUT items.
# ─────────────────────────────────────────────────────────────────────────────

def write_rationale_md(estimate, pricing_meta, project_name, output_dir):
    lines = []

    def h1(t):    lines.append(f"# {t}\n")
    def h2(t):    lines.append(f"## {t}\n")
    def p(t=""):  lines.append(f"{t}\n")
    def row(*cols): lines.append("| " + " | ".join(str(c) for c in cols) + " |")
    def sep(*cols): lines.append("| " + " | ".join("-" * max(3, len(str(c))) for c in cols) + " |")

    today = date.today().isoformat()

    h1(f"Project Estimate: {project_name}")
    p(f"Generated: {today}  |  ADFinance Odoo Scope Estimator v1")
    p()

    # ── Pricing metadata (captured now, used in v2 for price calculation) ────
    h2("Pricing Inputs (v2 will use these to calculate cost)")
    row("Field", "Value")
    sep("Field", "Value")
    row("Pricing Model",      pricing_meta.get("model", "Not specified"))
    row("Number of Users",    pricing_meta.get("users", "Not specified"))
    row("Hourly Rate Tier",   pricing_meta.get("tier", "Not specified"))
    row("Currency",           pricing_meta.get("currency", "USD"))
    row("License Included",   pricing_meta.get("license_included", "Not specified"))
    n_co = pricing_meta.get("companies", 1)
    mc_hrs = 30 * max(0, n_co - 1)
    row("Number of Companies", n_co)
    row("Multi-Company Hours", f"30 × max(0, {n_co}−1) = {mc_hrs} hrs")
    row("Rate: Standard",     f"$28/hr  =  40,000 RWF  =  ~24 EUR")
    row("Rate: Premium",      f"$40/hr  =  60,000 RWF  =  ~34 EUR")
    row("Exchange: USD→RWF",  "1 USD = 1,466 RWF")
    row("Exchange: EUR→RWF",  "1 EUR = 1,700 RWF")
    p()

    # ── Hour estimates ────────────────────────────────────────────────────────
    h2("Hour Estimates")
    mh = estimate["hours_must_have"]
    fs = estimate["hours_full"]

    row("Category", "Must Have Scope", "Full Scope (+ Will Have)")
    sep("Category", "Must Have Scope", "Full Scope (+ Will Have)")
    row("Variable module hours",           mh["variable_base"],   fs["variable_base"])
    if estimate["complexity"] != "low":
        row(f"Complexity adjustment ({estimate['multiplier']}x)", mh["complexity_adj"], fs["complexity_adj"])
    row("Fixed overheads (Base + Go-Live)", mh["fixed"],          fs["fixed"])
    row("**Implementation total**",         f"**{mh['implementation']}**", f"**{fs['implementation']}**")
    row("Training (20%)",                   mh["training"],        fs["training"])
    row("Contingency (20%)",               mh["contingency"],     fs["contingency"])
    row("**TOTAL**",                       f"**{mh['total']} hrs**", f"**{fs['total']} hrs**")
    p()
    p("_Both estimates include 10 hrs Base Setup (MVP0) + 10 hrs Go-Live (MVP11) as fixed overhead._")
    p()

    # Complexity warning
    if estimate["complexity"] == "high":
        p(f"> ⚠️  **HIGH complexity detected.** {len(estimate['high_items'])} flows marked High. "
          f"A {estimate['multiplier']}x multiplier was applied. Review flagged items below before presenting to client.")
        p()
    elif estimate["complexity"] == "medium":
        p(f"> ℹ️  **MEDIUM complexity.** A {estimate['multiplier']}x multiplier applied to variable module hours.")
        p()

    # ── Module activation detail ──────────────────────────────────────────────
    h2("Module Activation Detail")
    row("Module", "Base Rate", "Must Have", "Full Scope", "Flows Active / Total")
    sep("Module", "Base Rate", "Must Have", "Full Scope", "Flows Active / Total")
    for key, label in MODULE_DISPLAY:
        mh_on = "✓" if estimate["modules_must_have"].get(key) else "—"
        fs_on = "✓" if estimate["modules_full"].get(key) else "—"
        frac  = estimate["fractions"].get(key, "n/a")
        rate  = MODULE_RATES[key]
        row(label, f"{rate} hrs", mh_on, fs_on, frac)
    p()

    # ── High complexity flags ─────────────────────────────────────────────────
    if estimate["high_items"]:
        h2("High-Complexity Items — Review Before Quoting")
        p("These flows were marked **High** complexity by the consultant. "
          "Check whether the estimate needs further upward adjustment.")
        p()
        for f in estimate["high_items"]:
            p(f"- **{f['label']}** _(implementation type: {f['impl_type']})_")
        p()

    # ── Integration and custom flags ──────────────────────────────────────────
    if estimate["integration_flags"]:
        h2("Custom & Integration Items — ZERO HOURS — Separate Quote Required")
        p("The consultant marked the following items in scope. "
          "They are **excluded from the hour estimates above** and must be priced separately.")
        p()
        row("Item", "Category", "Complexity", "Source")
        sep("Item", "Category", "Complexity", "Source")
        for flag in estimate["integration_flags"]:
            source = "MVP10 (Integration)" if flag["mvp"] == 10 else "MVP12 (Custom Flow)"
            row(flag["label"], flag["category"], flag["complexity"].upper(), source)
        p()

    # ── OUT items ─────────────────────────────────────────────────────────────
    if estimate["out_items"]:
        h2("Acknowledged and Excluded from Scope")
        p("The consultant explicitly marked these flows as OUT of scope. "
          "They appear here for transparency.")
        for f in estimate["out_items"]:
            p(f"- {f['label']}")
        p()

    p("---")
    p("_ADFinance Odoo Scope Estimator v1 — Internal use only. Do not share this document with clients._")

    os.makedirs(output_dir, exist_ok=True)
    out_path = os.path.join(output_dir, f"{project_name.replace(' ', '-')}-rationale.md")
    with open(out_path, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines))
    return out_path


# ─────────────────────────────────────────────────────────────────────────────
# ENTRY POINT — command-line interface
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="ADFinance Odoo Scope Estimator v1 — Output Mode",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python3 estimate.py filled-scope.xlsx --project "Acme Ltd"
  python3 estimate.py filled-scope.xlsx --project "ABC Company" --users 25 --model hourly --tier premium --currency RWF --license yes --import-files 3
        """,
    )
    parser.add_argument("scope_file",      help="Path to filled scope-interview-template.xlsx")
    parser.add_argument("--project",       default="Project",          help="Client / project name")
    parser.add_argument("--users",         type=int, default=None,     help="Number of users (metadata)")
    parser.add_argument("--model",         choices=["hourly", "per-user"], default=None, help="Pricing model")
    parser.add_argument("--tier",          choices=["standard", "premium"], default="standard", help="Hourly rate tier")
    parser.add_argument("--currency",      choices=["USD", "EUR", "RWF"], default="USD", help="Currency for quotes")
    parser.add_argument("--license",       choices=["yes", "no"], default=None, help="License cost included?")
    parser.add_argument("--import-files",  type=int, default=1,        help="Number of legacy data files to import")
    parser.add_argument("--companies",     type=int, default=1,        help="Number of companies (default: 1); multi-company hours = 30 × (N−1)")
    parser.add_argument("--output-dir",    default="outputs",          help="Output folder (default: outputs/)")

    args = parser.parse_args()

    if not os.path.exists(args.scope_file):
        print(f"ERROR: File not found: {args.scope_file}")
        sys.exit(1)

    print(f"\nReading:  {args.scope_file}")
    mvps = read_scope_template(args.scope_file)

    print("Mapping:  applying ADFinance rules...")
    estimate = apply_mapping(
        mvps,
        import_file_count = args.import_files,
        companies         = args.companies,
    )

    pricing_meta = {
        "model":            args.model or "Not specified",
        "users":            args.users or "Not specified",
        "tier":             args.tier,
        "currency":         args.currency,
        "license_included": args.license or "Not specified",
        "companies":        args.companies,
    }

    print(f"Writing:  outputs to {args.output_dir}/")
    excel_path = write_estimator_excel(estimate, args.project, args.output_dir)
    md_path    = write_rationale_md(estimate, pricing_meta, args.project, args.output_dir)

    mh = estimate["hours_must_have"]["total"]
    fs = estimate["hours_full"]["total"]
    cx = estimate["complexity"].upper()
    nx = len(estimate["integration_flags"])

    print(f"""
╔══════════════════════════════════════════════════════╗
  {args.project}
  Must Have scope:   {mh} hours
  Full scope:        {fs} hours
  Complexity:        {cx}
  Custom/integration items excluded: {nx}
╚══════════════════════════════════════════════════════╝

  Estimator Excel:   {excel_path}
  Rationale doc:     {md_path}
""")


if __name__ == "__main__":
    main()
