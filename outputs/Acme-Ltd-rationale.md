# Project Estimate: Acme Ltd

Generated: 2026-05-25  |  ADFinance Odoo Scope Estimator v1



## Pricing Inputs (v2 will use these to calculate cost)

| Field | Value |
| ----- | ----- |
| Pricing Model | Hourly |
| Number of Users | 10 |
| Hourly Rate Tier | premium |
| Currency | RWF |
| License Included | No |
| Number of Companies | 3 |
| Multi-Company Hours | 30 × max(0, 3−1) = 60 hrs |
| Rate: Standard | $28/hr  =  40,000 RWF  =  ~24 EUR |
| Rate: Premium | $40/hr  =  60,000 RWF  =  ~34 EUR |
| Exchange: USD→RWF | 1 USD = 1,466 RWF |
| Exchange: EUR→RWF | 1 EUR = 1,700 RWF |


## Hour Estimates

| Category | Must Have Scope | Full Scope (+ Will Have) |
| -------- | --------------- | ------------------------ |
| Variable module hours | 215 | 215 |
| Complexity adjustment (1.15x) | 32.2 | 32.2 |
| Fixed overheads (Base + Go-Live) | 20 | 20 |
| **Implementation total** | **267.2** | **267.2** |
| Training (20%) | 53.4 | 53.4 |
| Contingency (20%) | 64.1 | 64.1 |
| **TOTAL** | **384.7 hrs** | **384.7 hrs** |


_Both estimates include 10 hrs Base Setup (MVP0) + 10 hrs Go-Live (MVP11) as fixed overhead._



> ⚠️  **HIGH complexity detected.** 2 flows marked High. A 1.15x multiplier was applied. Review flagged items below before presenting to client.



## Module Activation Detail

| Module | Base Rate | Must Have | Full Scope | Flows Active / Total |
| ------ | --------- | --------- | ---------- | -------------------- |
| CRM (Lead to Quotation) | 5 hrs | ✓ | ✓ | 6/6 |
| Sales & Invoicing (Order to Cash) | 20 hrs | ✓ | ✓ | n/a |
| Finance & Accounting | 30 hrs | ✓ | ✓ | 13/13 |
| Project & Timesheet | 10 hrs | ✓ | ✓ | 11/12 |
| Purchase (Procure to Pay) | 15 hrs | — | — | 0/11 |
| Inventory (Warehouse Mgmt) | 15 hrs | ✓ | ✓ | 8/11 |
| Manufacturing (MRP) | 20 hrs | — | — | 0/10 |
| Point of Sale (POS) | 10 hrs | ✓ | ✓ | n/a |
| Marketing & Communications | 10 hrs | — | — | 0/5 |
| Human Resources | 10 hrs | — | — | 0/11 |
| Website & E-Commerce | 15 hrs | ✓ | ✓ | n/a |
| Helpdesk / After Sales | 5 hrs | — | — | n/a |


## High-Complexity Items — Review Before Quoting

These flows were marked **High** complexity by the consultant. Check whether the estimate needs further upward adjustment.



- **Set up Warehouses and Inventory Locations** _(implementation type: standard)_

- **Apply Landed Costs** _(implementation type: standard)_



---

_ADFinance Odoo Scope Estimator v1 — Internal use only. Do not share this document with clients._
