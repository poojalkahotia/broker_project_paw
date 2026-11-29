# Comprehensive Requirements & Architecture Understanding: Agri-Brokerage Trade Lifecycle & Multi-Page Ledger Reports

**Project:** Brokerage & Agri-Commodity Trading ERP (`broker_project_paw`)  
**Auditor / Architect:** Senior Product Manager & Staff Engineer  
**Date:** October 31, 2026  
**Reference Assets Analyzed:**
- User requirements and domain abbreviations
- Screenshot 1: Web App New Sale UI (`media_1793440521913_d7d72668.png`)
- Screenshot 2: Google Sheets rough entry table with Bora calculation rules (`media_1793440875482_ab0da228.png`)
- High-Resolution Print Samples:
  - `IMG_7664.HEIC` (Front Page: Executive Party Ledger Summary / Statement)
  - `IMG_7665.HEIC` (Back / Subsequent Pages: In-Depth Sauda & Bill Calculation Sheets)

---

## 📌 1. Domain Terminology & Abbreviations Reference

| Abbreviation | Expanded Name | Industry & Application Role |
|---|---|---|
| **Bora** | Sack / Bag | Total physical jute/plastic sacks counted in the shipment. |
| **BN** | Bora New | Count of brand-new sacks provided. |
| **BNWt** | Bora New Weight | Weight per new sack (or total weight of new sacks). |
| **BO** | Bora Old | Count of reusable/old sacks in the shipment. |
| **BOWt** | Bora Old Weight | Weight per old sack (or total weight of old sacks). |
| **TBWt** | Total Bora Weight | Combined tare weight of all sacks ($\text{BNWt} + \text{BOWt}$). Must be subtracted from gross to obtain net commodity weight. |
| **PWt** | Party Weight | Weight recorded at the seller/consignor's weighbridge. |
| **MWt** | Mill Weight | Weight recorded at the destination rice mill's weighbridge. |
| **DWt** | Difference Weight | Transit loss or discrepancy between party and mill weighment ($\text{PWt} - \text{MWt}$). |
| **FrkWt** | FRK Weight / Billed Weight | **Fortified Rice Kernels (FRK)** blended grain weight, verified via Dharamkanta (truck weighbridge). In grain contracts, discrepancy rules govern which weighment is billed ($\max$ for Sale, $\min$ for Purchase). |
| **Qty** | Billed Quantity | Net billable commodity weight ($\text{FrkWt} - \text{TBWt}$). |
| **Rate** | Commodity Rate | Price per Quintal (100 kg) or unit rate. |
| **Amt** | Line Item Amount | Net commodity amount before header deductions ($\frac{\text{Qty} \times \text{Rate}}{100}$). |
| **LotNo** | Lot Number | Batch, stack, or government mill procurement lot code. |
| **Dalali (DR)** | Brokerage / Commission | Trade brokerage fee. Deducted from Sale receipts ($-$), added or credited in Purchase receipts ($+$). |
| **Batav** | Cash Rebate / Discount | Settlement discount percentage or flat allowance (always $-$). |
| **Sauda No** | Contract / Deal Number | Unique contract identifier (e.g. `L-652`, `R-353`, `D-400`). |

---

## 🔄 2. Core Business Logic & Mathematical Formulas

### A. Automatic Bora Allocation Rule (from Sheet Image `433`)
In manual book entries, when a shipment of sacks arrives (e.g. Total Bora = $500$):
1. **Default Old Sacks:** By default, all sacks are assumed to be Old sacks:
   $$\text{BO} = \text{Bora}$$
2. **Auto-Adjust when New Sacks (BN) are Entered:** If the operator enters New Sacks $\text{BN}$ (e.g. $300$):
   $$\text{BO} = \text{Bora} - \text{BN} \quad (\text{e.g. } 500 - 300 = 200)$$
3. **Tare Deduction (TBWt):**
   $$\text{TBWt} = (\text{BN} \times \text{BNWt}) + (\text{BO} \times \text{BOWt})$$

### B. Commodity Net Weight & Billable Quantity
$$\text{Qty} = \text{FrkWt} - \text{TBWt}$$
* For **Sale:** $\text{FrkWt} = \max(\text{PWt}, \text{MWt})$ (if both weights exist).
* For **Purchase:** $\text{FrkWt} = \min(\text{PWt}, \text{MWt})$ (if both weights exist).
* If only one weighment is provided, $\text{FrkWt} = \text{PWt} \text{ or } \text{MWt}$.

### C. Commercial Header Deductions & Algebraic Signs
* **Sale Receipt:**
  $$\text{Net Amount} = \text{Total Amount} - \text{Batav} - \text{Dalali} - \text{QI} \pm \text{Other} - \text{Advance}$$
* **Purchase Receipt:**
  $$\text{Net Amount} = \text{Total Amount} - \text{Batav} + \text{Dalali} - \text{QI} \pm \text{Other} - \text{Advance}$$

---

## 📖 3. Serial Number Architecture: Elimination of Manual Books

### Customer Problem Statement:
The customer maintains a physical manual counter book with pre-printed or sequential receipt numbers. Currently, they write extensive multi-item calculations into the book by hand. They want to:
1. **Eliminate manual handwriting** of calculations in the physical book.
2. Enter the manual book's **Serial Number** (`S. No.`) directly into the software as the primary business identifier.
3. Keep only the final summary amount in their physical book as a ledger cross-reference.

### Engineering & Database Requirements:
* **Primary Key / Indexing:**
  * Support **Manual Serial Number (`sno` / `serial_no`)** entry during creation.
  * Each receipt entry must have an explicit manual Serial Number field (`S. No`).
  * If left blank, auto-suggest the next sequential number ($\max(\text{serial\_no}) + 1$).
  * Multiple items/details must be linked under this parent Serial Number.
* **Database Field Mapping:**
  * Ensure `SaleMaster` and `PurchaseMaster` store this explicit `serial_no` with unique constraints per organization/year.
  * Search views, list views, and printouts must visibly highlight and filter by `S. No.` first.

---

## 📑 4. Ledger & Detailed Sauda Print Architecture (`IMG_7664` & `IMG_7665`)

The reference software printouts demonstrate a standard **Two-Section Executive Financial Packet**:

```
┌─────────────────────────────────────────────────────────────────────────────┐
│ PAGE 1 (FRONT): EXECUTIVE PARTY LEDGER SUMMARY                              │
│                                                                             │
│ Party: SHYAM AGRO PRODUCT (GADADIH, DURG)                                   │
│ Period: 28-06-2025 to 31-10-2025                                            │
│                                                                             │
│ Date       | Sauda No | Particulars / Counterparty    | Debit    | Credit   │
│ 28-06-2025 | L-652    | GURUDEV TRADING COMPANY       | 2344234  |          │
│ 01-07-2025 | L-544    | CASH                          |          | 1000000  │
│ 09-09-2025 | R-353    | NARAYAN RICE MILL             | 735194   |          │
│ 13-10-2025 | L-762    | MAHAVIR DHAN KUTAI            |          | 700000   │
│ ...        | ...      | ...                           | ...      | ...      │
│ TOTALS:                                               | 10267317 | 9886500  │
│ CLOSING BALANCE (DIFFERENCE):                         | 3,80,817.05 Dr      │
└─────────────────────────────────────────────────────────────────────────────┘
                                      │
                                      ▼
┌─────────────────────────────────────────────────────────────────────────────┐
│ PAGE 2+ (BACK / SUBSEQUENT): DEEP CALCULATION & SAUDA BREAKDOWN SHEETS      │
│                                                                             │
│ [BLOCK 1: Sauda L-652]                                                      │
│ Seller: SHYAM AGRO PRODUCT | Buyer: GURUDEV TRADING COMPANY                 │
│ Material: ARWA | Gate Pass: EQCY9E | Date: 28-06-2025                       │
│ ─────────────────────────────────────────────────────────────────────────── │
│ Lot No | Date       | Gross Wt | FRK Wt | Net Wt | Rate   | Amount          │
│ 10861  | 04-09-2025 | 289.33   | 3.00   | 286.34 | 2760   | 7,90,300.00     │
│ 10862  | 09-09-2025 | 288.73   | 3.00   | 285.74 | 2760   | 7,88,642.00     │
│ 10863  | 12-09-2025 | 288.93   | 3.00   | 285.94 | 2760   | 7,89,194.00     │
│ Subtotal:             867.01     9.00     858.02          | 23,68,136.00    │
│ Less: Brokerage (Dalali) (867.01 Qtl @ 4.00/Qtl):         | -3,468.00       │
│ Less: Moisture / FCI QI Deduction:                        | -6,800.00       │
│ Add/Less: Bags / Printing / FRK Amount:                   | 0.00            │
│ NET SAUDA AMOUNT:                                         | 23,44,234.05    │
│ (Matches Page 1 Line Item for L-652 exactly!)                               │
│                                                                             │
│ [BLOCK 2: Sauda R-353]                                                      │
│ Vehicle: WB67B9532 | Mill: NARAYAN RICE MILL | Material: DHAN REJECTION     │
│ Net Amount: 7,35,194.95 (Matches Page 1 Line Item for R-353!)               │
└─────────────────────────────────────────────────────────────────────────────┘
```

### Key Architectural Strengths of this Layout:
1. **Auditable Reconciliation:** Page 1 gives the owner/accountant the net balance at a glance. When a party questions any single figure, the accountant simply turns to Page 2+ to show truck weighments, lot breakdown, tare bags, and brokerage per quintal.
2. **Dual-Sided Printability:** Designed for duplex printing where the statement is on the front side and the audit trail is on the reverse side.

---

## 🛠️ 5. Implementation Roadmap (Phased Execution)

1. **Frontend Live Auto-Calculation (`sale.html` & `purchase.html`):**
   * Listen to `Bora` input.
   * Auto-fill $\text{BO} = \text{Bora}$.
   * If `BN` is edited, dynamically set $\text{BO} = \text{Bora} - \text{BN}$.
   * Automatically calculate $\text{TBWt} = (\text{BN} \times \text{BNWt}) + (\text{BO} \times \text{BOWt})$.
2. **Serial Number Architecture (`sno`):**
   * Add dedicated `serial_no` field to `SaleMaster` and `PurchaseMaster`.
   * Enable manual entry or auto-sequencing from previous receipt.
3. **Algebraic Sign Presets:**
   * Sale: Dalali ($-$), Batav ($-$).
   * Purchase: Dalali ($+$), Batav ($-$).
4. **Enhanced Statement Print Engine:**
   * Upgrade `party_statement` and `broker_statement` PDF generators to produce the two-tiered layout: Page 1 Executive Summary + Page 2+ Detailed Sauda Weight & Deduction Breakdown.

