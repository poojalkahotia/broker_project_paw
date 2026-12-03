# Application Evolution & Complete Changelog (`broker_project_paw`)

**From Initial Phase 1 (10–11 Months Ago) to Current Production State**

This document summarizes every new feature, modification, UI/UX & print update, removal of unnecessary/legacy elements, and security/stability improvement implemented since the initial Phase 1 release of the application.

---

## 1. New Features & Modules Added

### A. Awak Book Register & Awak Number Audit System (`TASK-07`, `TASK-39`)
- **Awak Book Register (`/awak-books/`)**: Master screen to register official Awak/Jawak serial book ranges (`book_no`, `awak_from`, `awak_to`) per **Firm** (`AwakBook` model, migration `0029`).
- **Awak Number Audit (`/awak-books/audit/`)**: Audit report showing used, unused, and out-of-range Awak numbers per firm.
- **Mandatory & Duplicate Awak Validation (`validate_awak_no`)**:
  - Enforces Awak No. as mandatory on Sale, Purchase, and Multi-Delivery Sauda.
  - Prevents duplicate Awak No. across `SaleMaster`, `PurchaseMaster`, and `MultiDeliveryItem` for the same Firm (including historical records).
  - Validates that entered Awak No. falls within registered Awak Book ranges when books exist for that firm.

### B. Multi-Delivery Sauda (MDS) Module (`TASK-08`, `TASK-09`, `TASK-55`, `TASK-65`)
- **Parent–Child Contract Tracking**: Added `MultiDeliverySauda` and `MultiDeliveryItem` (migration `0030`) to manage contracts delivered across multiple dates/trucks under one Sauda.
- **Human-Readable Sauda No Auto-Generation**: Auto-suggests memorable contract IDs in `01_PARTY_BROKER_DDMM` format with automatic serial incrementing (`02_...`, `03_...`) for ongoing contracts.
- **Per Lot Expenses (`qi_per`)**: Auto-multiplies per-lot expense by the number of delivery parts whenever deliveries are added or removed.

### C. Firm Business Summary Report (`/report/firm-summary/`) (`TASK-59`)
- Centralized firm-wise financial dashboard comparing all firms side-by-side:
  - **Sales (Net)**, **Purchases (Net)**, **Total Expenses** (Batav, Bora, Dalali, Per Lot, Other), **Daily Vouchers (Jama / Naame / Voucher Net)**, and **Net Standing**.
  - Date range (`From Date` / `To Date`) and Firm filtering.
  - **Executive PDF Export** (Landscape A4) and **Excel (`.xlsx`) Export**.

### D. Dalali Party (`-`) Field in Purchase (`TASK-62`)
- Added `dr_party` and `dramt_party` to `PurchaseMaster` (migration `0031`) to record the party's dalali contribution.
- Placed **`Dalali Party (-):`** directly below **`Dalali:`** in `purchase.html` in the exact same format.
- Unlike existing Purchase Dalali (`+ dramt`), **Dalali Party is deducted (`- dramt_party`)** from Total and Net Amount, and is shown on Purchase Invoice PDFs and Party/Broker statements.

### E. Broker Sauda Summary & Printable Statements (`TASK-20`, `TASK-40`)
- Added **Broker Sauda Summary** (`/account/broker-sauda-summary/`) with PDF export.
- Added **Dual-Layer Executive Party & Broker Statements** (Page 1: Ledger Summary; Page 2+: Detailed Sauda & Invoice Calculation Audit Trail).

### F. Direct Save & Print Button (`TASK-65`)
- Added a **`Print`** button between **`Save`** and **`Cancel`** (`Save | Print | Cancel | Exit`) on both Sale and Purchase forms.
- Clicking **Print** automatically saves the entry first and immediately opens the formatted Invoice PDF.

---

## 2. Modifications & Enhancements Done

### A. Sale & Purchase Entry Workflow (`TASK-26` to `TASK-38`, `TASK-45`, `TASK-54`, `TASK-60`)
- **Single-Screen Compact Layout**: Eliminated vertical scrolling; separated **Bora Breakdown** (left) from **Summary Totals** (right) with a clean vertical divider.
- **Direct Inline Entry & Auto-Harvest (No `+ Add` Needed)**: Item controls sit directly in the blue table header row; clicking **Save** or **Print** automatically harvests active row inputs without requiring `+ Add`.
- **Live Calculations**:
  - **Auto-Calculated Line Amount**: Typing `Bora`, `Net Wt`, or `Rate` on both **Sale** and **Purchase** immediately calculates `Amount = (Net Wt × Rate) / 100` and updates Summary Totals live, while preserving manual user overrides on `Amount`.
  - **Batav**: Moved directly above **Bora Amount** and calculated strictly on `Total Amount` (excluding Bora Amount).
  - **Per Lot Expenses (`qi_per` × Lots)**: Fixed to count active unsaved row + added rows (`Math.max(1, ...)`), always deducting (`-`) from Total.
- **Bora Breakdown & `PURCHASE` Mode (`TASK-51`)**:
  - Moved `Bora Wt / Unit` (`#bora_wt_per_unit`) cleanly into the **Bora Breakdown** card under `Buy (Purchase)` mode (`TBWt = Bora × Unit Wt × 0.01`) and displays the `(0.58)` badge in tables and PDFs.
- **RICE Item Bypass (`TASK-50`)**: Automatically hides Bora calculations and Min Wt tare toggle when `RICE` is selected, enabling direct entry.
- **Dynamic Lot No Visibility (`TASK-27`)**: `Lot No` column/input stays hidden unless the item name contains `LOT`.
- **Form State Preservation on Validation Error (`TASK-53`, `TASK-54`, `TASK-56`)**:
  - Validation errors (e.g. duplicate Awak No.) re-render Sale, Purchase, and Multi-Delivery forms with all entered header fields and items preserved instead of wiping the form or throwing 404.

### B. Daily Page / Voucher Entry (Khata) Overhaul (`TASK-22` to `TASK-25`, `TASK-40`, `TASK-58`, `TASK-61`, `TASK-63`)
- **Unified 3-Mode Ledger**: **Date Wise**, **Party Wise**, and **Broker Wise** modes share the same underlying `DailyPage`, `JamaEntry`, and `NaameEntry` ledger.
- **Optional Party in Broker Mode** & **Through** field added (migration `0028`).
- **Full-Width Cards & Sequential Field Order**: Widened Jama/Naame cards (`container-fluid px-4`) and aligned DOM order to `Date → Amount → Party → Firm → Through → Broker → Remark → + Add`.
- **Multi-Entry Support**: Removed duplicate-day blocking so multiple individual entries for the same Party/Broker/Firm can be recorded on the same date.
- **Empty Default Firm**: Reset Firm dropdowns to `"Select Firm"` (`""`) instead of auto-selecting a default firm.

### C. Search & Data List Improvements (`TASK-19`, `TASK-46`, `TASK-47`, `TASK-63`, `TASK-64`)
- **Awak / Jawak Search Ranking**: Exact `awakno` matches rank first above partial matches in `sale_search` and `purchase_search`.
- **Search Results Table**: Reordered columns to match search filters (`Awak/Jawak No | Inv No | Date | Party Name | Broker | Firm | Lot No | Actions`) with direct **Edit** and **Print** buttons.
- **`purchasedata.html` & `saledata.html`**:
  - Replaced `S. No.` with **`Awak No.`** and enabled live filtering by Awak No.
  - Optimized column widths (`table-layout: fixed` on Purchase Data, single-line `Print | UPDATE | DELETE` buttons).

---

## 3. UI/UX & Print / PDF Updations

- **Searchable Dropdowns (Select2) & Keyboard Flow (`TASK-48`, `TASK-60`, `TASK-61`, `TASK-64`)**:
  - Enabled searchable Select2 across Sale, Purchase, and Daily Page (`Party`, `Broker`, `Firm`, `Item`).
  - Excluded Select2 from global Enter-capture so typing (e.g. `kh`), arrow-navigating (`ArrowUp`/`ArrowDown`), and pressing **Enter** selects the highlighted option and advances to the next field.
  - Pressing **Enter** on an untouched/blank dropdown closes it without auto-selecting the first option (`AJAY SANKHLA` / `SAI AGRO`) and moves to the next field.
  - Connected `Remark → Batav` Enter navigation on both Sale and Purchase.
- **Global Clear `0` on Focus (`TASK-49`, `TASK-56`)**: Focus listener in `base.html` automatically clears default `0`, `0.0`, `0.00`, `0.000` values when entering any editable input.
- **Modern Invoice & Report PDFs (`TASK-20`, `TASK-42`, `TASK-43`, `TASK-44`, `TASK-52`)**:
  - Added Unicode font support (`Arial.ttf`, `Arial-Bold.ttf`, `NotoSansDevanagari-Regular.ttf`).
  - Dynamic multi-line wrapping (`draw_meta_row`) for long Party/Firm/Broker names so text never overlaps adjacent fields.
  - Dynamic hiding of empty zero-value columns (`BN`, `BO`, `TBWt`) in invoice PDFs, scaling active columns cleanly across 180mm printable width.
  - Upgraded Sale/Purchase Report PDFs with 8-box executive summary cards and overhauled `daily_page_pdf` to Landscape A4 without text collisions.

---

## 4. Removal of Unnecessary / Legacy Things

- **Removed `FrkWt` from Invoice Bills (`TASK-57`)**: Removed the legacy `FrkWt` column from `sale_invoice_pdf` and `purchase_invoice_pdf`.
- **Removed `S. No.` Everywhere (`TASK-66`)**: Hidden/removed `S. No.` from Sale/Purchase forms, `purchasedata.html`, `saledata.html`, `sale_search.html`, `purchase_search.html`, `sale_report.html`, `purchase_report.html`, Invoice PDFs, and Party/Broker Statement headers.
- **Removed `+ Add` Button Clutter (`TASK-45`)**: Hidden the redundant `+ Add` button on Sale/Purchase forms in favor of Direct Save / Print.
- **Removed Cluttered `Wt/Unit` from Blue Header Row (`TASK-51`)**: Relocated unit weight input into the collapsible **Bora Breakdown** panel.
- **Removed Unused/Unsafe Files (`TASK-02`)**: Deleted `brokerapp/templates/password.html` (exposed plaintext credentials) and scratch script `verify_url.py`; untracked legacy `.pyc` files from git.

---

## 5. Security, Stability & Data Integrity

- **Authentication Enforcement (`TASK-05`)**: Protected all financial views, reports, and CRUD endpoints with `@login_required`.
- **Template Inheritance Fix (`TASK-01`)**: Fixed `auth/logout.html` and `auth/password_change_done.html` (`invapp` → `brokerapp`).
- **Automated Test Suite (`brokerapp/tests.py`)**: Built 13 automated unit & integration tests covering Sale/Purchase Dalali & Dalali Party math, Bora calculations, Daily Page multi-entry & edits, Broker/Party statements, Firm Business Summary + PDF/Excel exports, and `purchasedata`/`saledata` `Awak No.` rendering.
