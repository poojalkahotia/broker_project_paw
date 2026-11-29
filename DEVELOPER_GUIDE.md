# Developer Architecture & Engineering Guide (`DEVELOPER_GUIDE.md`)
**Project:** Brokerage & Agri-Commodity Trading ERP (`broker_project_paw`)  
**Stack:** Python 3.12, Django 5.x, SQLite (development) / PostgreSQL (production), Bootstrap 5, FPDF2, OpenPyXL

---

## 📌 1. What This Application Does

This application is an **Agri-Commodity Brokerage Management & Accounting ERP** specifically designed for grain, seed, and commodity trading (e.g., Rice, Paddy, Wheat, Cotton).

Brokers do not always take physical delivery; instead, they intermediate between **Buyers (Parties)**, **Sellers/Mills (Parties/Firms)**, and **Sub-Brokers (Brokers)**, while maintaining dispatch weights, quality deductions, and financial ledgers.

### Core Business Domains:
1. **Trading Operations (Sale & Purchase Invoicing):**
   * Multi-item invoices capturing bag count (**Bora**), tare/bag weight (**TBWt**), gross weights (**Party Wt vs Mill Wt**).
   * **Billed Weight Rule (FrkWt):**
     * **Sale:** Higher weight is charged: $\text{FrkWt} = \max(\text{PartyWt}, \text{MillWt})$.
     * **Purchase:** Lower weight is credited: $\text{FrkWt} = \min(\text{PartyWt}, \text{MillWt})$.
   * Net billable quantity: $\text{Qty} = \text{FrkWt} - \text{TBWt}$.
   * Commercial deductions: **Batav** (Cash discount %), **DR** (Dalali/brokerage deduction %), **QI** (Quality Issue allowance), **Advance**, and **Other charges** with dynamic $+ / -$ operations.
   * Packaging accounts: Tracking **Bardana** (New bags `BN` vs Old bags `BO`).
2. **Daily Cashbook / Bank Ledger ("Rojmel" / Daily Page):**
   * Double-entry styled daily register for **Jama (Receipts/Credits)** and **Naame (Payments/Debits)** with real-time balance balancing.
3. **Financial Ledgers & Statements:**
   * **Party Ledger:** Sales (Debit), Purchases (Credit), Naame (Debit), Jama (Credit).
   * **Broker Ledger:** Sub-brokerage accruals and payments.
   * **All Party / All Broker Balances:** Summary reports with Excel and PDF exports.
4. **Export & Reporting Engine:**
   * On-the-fly PDF generation via `fpdf2` for invoices, statements, and registries.
   * Spreadsheet generation via `openpyxl`.

---

## 📂 2. Project Structure & Codebase Map

```text
broker_project_paw/
├── manage.py                     # Django management script
├── requirements.txt              # Production & development dependencies
├── runtime.txt                   # Python runtime declaration (python-3.12.4)
├── db.sqlite3                    # Local SQLite database
├── CLIENT_GUIDE.md               # End-user operational manual
├── DEVELOPER_GUIDE.md            # [This file] Technical & engineering architecture guide
│
├── broker_project/               # Project orchestration package
│   ├── settings.py               # Database, auth, middleware, email configurations
│   ├── urls.py                   # Root URL dispatcher (admin/, auth/, and app routes)
│   ├── wsgi.py / asgi.py         # Deployment gateways
│   └── start.sh                  # Container/Production startup script
│
└── brokerapp/                    # Core business application
    ├── models.py                 # Data models (OrgScopedModel, HeadParty, SaleMaster, etc.)
    ├── views.py                  # Controllers for transactions, reports, ledgers & PDFs
    ├── forms.py                  # Django ModelForms & formsets for invoicing
    ├── urls.py                   # App-level URL routes
    ├── admin.py                  # Django admin registrations
    ├── middleware.py             # SingleOrgMiddleware injecting request.current_org
    ├── context_processors.py     # Global template context helpers
    │
    ├── migrations/               # Database migration history (0001 to 0026)
    ├── static/                   # Static assets (CSS, JS)
    │   ├── css/style.css         # Styling for tables, printable views, and themes
    │   └── js/weight_calc.js     # Frontend live weight calculation logic
    │
    └── templates/                # UI Templates
        ├── auth/                 # Login, logout, password change
        └── brokerapp/            # Invoices, ledgers, daily pages, statements
            └── account/          # Financial balance sheets & statements
```

---

## 🗄️ 3. Data Model Architecture

All major models inherit from `OrgScopedModel`, enforcing tenant scoping (`org_id`):

* **Master Entities:**
  * `HeadParty`: Buyers, sellers, and mill entities. Holds `openingdebit` and `openingcredit`.
  * `Broker`: Intermediaries and sub-brokers.
  * `Firm`: Internal billing legal entities.
  * `HeadItem`: Traded commodities (Rice, Paddy, Mustard, etc.).
* **Transaction Invoices:**
  * `SaleMaster` / `PurchaseMaster`: Master invoice headers with financial deduction sums, vehicle numbers, invoice date, party, and broker references.
  * `SaleDetails` / `PurchaseDetails`: Line items tracking Bora, TBWt, PartyWt, MillWt, FrkWt, BN, BO, Rate, and Net Amount.
* **Cashbook Entries:**
  * `DailyPage`: Scoped per date and organization.
  * `JamaEntry` / `NaameEntry`: Credit and Debit ledger rows linked to a `DailyPage`.

---

## ⚙️ 4. How to Run This Locally

### Prerequisites
* **macOS / Linux / Windows** with Python 3.12 installed.
* Terminal / Shell.

### Step-by-Step Instructions

#### 1. Navigate to the project directory
```bash
cd /Users/keshavlakhotia/Python/broker_project_paw
```

#### 2. Activate the Virtual Environment
A pre-configured virtual environment `venv/` is already present in your project:
```bash
source venv/bin/activate
```
*(On Windows cmd/powershell, run `venv\Scripts\activate`)*

#### 3. Install / Verify Dependencies
```bash
pip install -r requirements.txt
```

#### 4. Run Database Migrations
Ensure the local SQLite schema is up to date:
```bash
python manage.py migrate
```

#### 5. Verify the Local Superuser / Create a Developer Account
The local database already contains an `admin` superuser. If you need to reset the password or create a new user:
```bash
python manage.py createsuperuser
# or to change admin's password:
python manage.py changepassword admin
```

#### 6. Start the Local Development Server
```bash
python manage.py runserver 127.0.0.1:8000
```

#### 7. Open in Your Browser
* **App URL:** [http://127.0.0.1:8000/](http://127.0.0.1:8000/)
* **Admin Portal:** [http://127.0.0.1:8000/admin/](http://127.0.0.1:8000/admin/)
* **Login URL:** [http://127.0.0.1:8000/auth/login/](http://127.0.0.1:8000/auth/login/)

---

## 🛡️ 5. Key Architecture & Coding Guidelines for Developers

1. **Authentication Decorators:**
   * All functional views in `brokerapp/views.py` must be annotated with `@login_required` to prevent unauthorized ledger access and avoid `AnonymousUser` assignment crashes when saving `created_by=request.user`.
2. **Multi-Tenant Context:**
   * `request.current_org` is populated by `SingleOrgMiddleware`. Querysets must filter by `org=request.current_org`.
3. **PDF Generation (FPDF):**
   * Keep invoice and report tables strictly within **186 mm** printable width for A4 portrait ($210\,\text{mm} - 24\,\text{mm}$ margins).
   * Do not write unescaped Unicode/Devnagari text directly into standard FPDF Helvetica cells without encoding checks, as it will raise encoding errors or substitute `?`.
4. **Weight Calculation Uniformity:**
   * Always maintain parity between frontend JavaScript (`weight_calc.js`) and backend calculation (`save_sale` / `save_purchase` in `views.py`).

