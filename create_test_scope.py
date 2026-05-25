#!/usr/bin/env python3
"""
Creates a filled test copy of scope-interview-template.xlsx for a realistic
sample project: a mid-size Kenyan trading company (Simba Trading Ltd).

Active scope:
  MVP5  CRM                 — all standard flows, Must Have
  MVP6  Order to Cash       — quotations, invoices, POS; no eCommerce; Helpdesk = Will Have
  MVP8  Finance/Accounting  — most flows Must Have, multi-currency = Will Have
  MVP1  Procure to Pay      — supplier management + PO, Must Have; inter-company = OUT
  MVP9  HR                  — basic employee + payroll, Must Have
  MVP0  Base setup          — always TRUE (default in template)

Complexity: mix of Low and one Medium (bank reconciliation)
Integration: one mobile money integration in MVP10 (custom, flagged)
"""

import sys
import os

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl not installed. Run: python3 -m pip install openpyxl")
    sys.exit(1)


TEMPLATE = "scope-interview-template.xlsx"
OUTPUT   = "test-simba-trading-scope.xlsx"


def set_toggle(ws, row, value=True):
    """Set a toggle cell (column A) to TRUE or FALSE."""
    ws.cell(row=row, column=1).value = value


def set_flow(ws, row, active=True, complexity=None, impl_type=None, priority=None):
    """Set a flow row: toggle + optional metadata columns."""
    ws.cell(row=row, column=1).value = active
    if complexity: ws.cell(row=row, column=4).value = complexity
    if impl_type:  ws.cell(row=row, column=5).value = impl_type
    if priority:   ws.cell(row=row, column=6).value = priority


def main():
    if not os.path.exists(TEMPLATE):
        print(f"ERROR: {TEMPLATE} not found. Run from project-estimator/ directory.")
        sys.exit(1)

    wb = openpyxl.load_workbook(TEMPLATE)
    print(f"Loaded template: {TEMPLATE}")
    print(f"Sheets: {wb.sheetnames}")

    # ── MVP5: Lead to Quotation (CRM) ────────────────────────────────────────
    ws = wb["MVP5 Lead to Quotation (CRM)"]
    set_flow(ws, 4,  True, "Low",    "Standard", "Must Have")   # Receive/Create lead
    set_flow(ws, 6,  True, "Low",    "Standard", "Must Have")   # Assign to salesperson
    set_flow(ws, 8,  True, "Low",    "Standard", "Must Have")   # Categorise leads
    set_flow(ws, 10, True, "Low",    "Standard", "Must Have")   # Manage pipeline
    set_flow(ws, 12, True, "Low",    "Standard", "Must Have")   # Convert lead
    set_flow(ws, 14, True, "Low",    "Standard", "Must Have")   # CRM reporting
    print("  MVP5 (CRM): 6/6 flows activated")

    # ── MVP6: Order to Cash ───────────────────────────────────────────────────
    ws = wb["MVP6 Order to Cash"]
    set_flow(ws, 4,  True,  "Low",    "Standard", "Must Have")  # Pricelists & promotions
    set_flow(ws, 6,  True,  "Low",    "Standard", "Must Have")  # Manage quotations
    set_flow(ws, 8,  True,  "Low",    "Standard", "Must Have")  # Sale orders
    set_flow(ws, 10, False)                                      # Subscriptions — not needed
    set_flow(ws, 12, True,  "Low",    "Standard", "Must Have")  # POS
    set_flow(ws, 14, False)                                      # eCommerce — not needed
    set_flow(ws, 16, True,  "Low",    "Standard", "Must Have")  # Delivery
    set_flow(ws, 18, True,  "Low",    "Standard", "Must Have")  # Payment methods
    set_flow(ws, 20, True,  "Low",    "Standard", "Must Have")  # Invoice customers
    set_flow(ws, 22, True,  "Low",    "Standard", "Must Have")  # Receive payments
    set_flow(ws, 24, True,  "Low",    "Standard", "Will Have")  # Helpdesk (after sales)
    set_flow(ws, 26, True,  "Low",    "Standard", "Will Have")  # Returns & refunds
    set_flow(ws, 28, True,  "Low",    "Standard", "Must Have")  # Sales reporting
    print("  MVP6 (Order to Cash): 11/13 flows activated (POS yes, eCommerce no, Helpdesk=Will Have)")

    # ── MVP8: Finance & Accounting ────────────────────────────────────────────
    ws = wb["MVP8 Finance&Accounting"]
    set_flow(ws, 4,  True, "Low",    "Standard", "Must Have")   # Accounting basics
    set_flow(ws, 6,  True, "Low",    "Standard", "Must Have")   # Accounts receivable
    set_flow(ws, 8,  True, "Low",    "Standard", "Must Have")   # Aged receivables
    set_flow(ws, 10, True, "Low",    "Standard", "Must Have")   # Accounts payable
    set_flow(ws, 12, False)                                      # Deferred revenues — skip
    set_flow(ws, 14, True, "Medium", "Standard", "Must Have")   # Bank transactions (Medium complexity)
    set_flow(ws, 16, True, "Medium", "Standard", "Must Have")   # Reconciliation (Medium)
    set_flow(ws, 18, False)                                      # Fixed assets — skip
    set_flow(ws, 20, False)                                      # Analytic accounting — skip
    set_flow(ws, 22, False)                                      # Budgeting — skip
    set_flow(ws, 24, True, "Low",    "Standard", "Must Have")   # Standard reporting
    set_flow(ws, 26, False)                                      # Custom management reports — skip
    set_flow(ws, 28, True, "Low",    "Standard", "Will Have")   # Multi-currency (Will Have)
    print("  MVP8 (Finance): 7/13 flows activated (bank reconciliation = Medium complexity)")

    # ── MVP1: Procure to Pay ──────────────────────────────────────────────────
    ws = wb["MVP1 Procure to Pay"]
    set_flow(ws, 4,  True,  "Low",  "Standard", "Must Have")   # Supplier & price mgmt
    set_flow(ws, 6,  False)                                     # Purchase requisition — skip
    set_flow(ws, 8,  True,  "Low",  "Standard", "Must Have")   # RFQ
    set_flow(ws, 10, True,  "Low",  "Standard", "Must Have")   # Purchase order
    set_flow(ws, 12, False)                                     # Downpayments — skip
    set_flow(ws, 14, True,  "Low",  "Standard", "Must Have")   # Receipt of goods
    set_flow(ws, 16, True,  "Low",  "Standard", "Must Have")   # Supplier payment
    set_flow(ws, 18, False)                                     # Return of goods — skip
    set_flow(ws, 20, False)                                     # Reordering rules — skip
    set_flow(ws, 22, False)                                     # Supplier portal — skip
    set_flow(ws, 24, False, priority="OUT")                     # Inter-company = OUT (single entity)
    print("  MVP1 (Procure to Pay): 5/11 flows activated (no inter-company)")

    # ── MVP9: Human Resources ─────────────────────────────────────────────────
    ws = wb["MVP9 Human Resources"]
    set_flow(ws, 4,  False)                                     # Recruitment — skip
    set_flow(ws, 6,  True,  "Low",  "Standard", "Must Have")   # Employee details
    set_flow(ws, 8,  False)                                     # Appraisals — skip
    set_flow(ws, 10, True,  "Low",  "Standard", "Must Have")   # Time-off
    set_flow(ws, 12, True,  "Low",  "Standard", "Must Have")   # Employee contracts
    set_flow(ws, 14, False)                                     # Expense claims — skip
    set_flow(ws, 16, True,  "Low",  "Standard", "Must Have")   # Payroll
    set_flow(ws, 18, False)                                     # HR self-service — skip
    print("  MVP9 (HR): 4/8 flows activated (basic HR + payroll)")

    # ── MVP10: Integrations — one mobile money flag ───────────────────────────
    ws = wb["MVP10 Integrations"]
    ws.cell(row=4, column=1).value = True
    ws.cell(row=4, column=2).value = "Mobile Money (M-Pesa) Integration"
    ws.cell(row=4, column=4).value = "Medium"
    ws.cell(row=4, column=5).value = "Development"
    print("  MVP10 (Integrations): M-Pesa integration flagged (will be EXCLUDED from hours)")

    wb.save(OUTPUT)
    print(f"\nSaved: {OUTPUT}")
    print(f"\nNow run:")
    print(f"  python3 estimate.py {OUTPUT} --project 'Simba Trading Ltd' --users 15 --model hourly --tier standard --currency USD --license no --import-files 2")


if __name__ == "__main__":
    main()
