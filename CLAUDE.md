# Ecom Control: Dashboard Project

Google Sheet + Apps Script (via clasp) for tracking an ecommerce business.
Base currency for all reporting: **BDT**.

## Golden rules
1. Data is typed ONLY in input tabs. `Calc` and `Dashboard` are formula-driven and never hand-edited.
2. Never hard-code totals. Use SUMIFS / QUERY / ARRAYFORMULA.
3. Never overwrite or delete my data. Ask before any destructive change.
4. Show me a plan and the diff before every `clasp push`. Only push after I approve.
5. Work on the duplicate sheet only, never the original.
6. Secrets (SteadFast API keys etc.) go in Script Properties, never in code.

## Tabs

### Input tabs (one row per event)
- **Products:** SKU, Product Name, Category, Status
- **Purchases:** Date, SKU, Qty, Buying Price, Currency (RMB/USD/BDT), Shipment Cost, China Local Courier, BD Courier Charge, Other Expenses, FX Rate Used (auto), Total Cost BDT (auto), Landed Cost/Unit (auto)
- **Sales:** Date, Order ID, SKU, Qty, Unit Price, Channel, Status (Delivered/Returned/Pending)
- **Expenses:** Date, Item Description, Category, Qty/Details, Amount, Currency, Amount BDT (auto)
- **Marketing:** Date, Platform, Campaign, SKU (or "General"), Amount, Currency, Amount BDT (auto)
- **SteadFast:** Date, Amount Delivered, Payable Delivery Charge, Sub-Total, COD Charge, Amount Received, Status
- **FX Rates:** Date, RMB to BDT, USD to BDT
- **Settings:** category lists, low-stock threshold, alert email

### Output tabs
- **Calc:** all conversions and metrics (locked)
- **Dashboard:** the only tab I look at (read-only)

## Currency rules (rates change over time)
- Each transaction is converted to BDT using the rate on **its own date** from `FX Rates`.
- If no rate exists for that exact date, use the most recent earlier rate.
- Once a row is saved, its BDT value is **locked** (store the rate used in the row). Later rate changes must NOT alter old rows.
- I may override the rate on a row with the actual rate I paid. If an override exists, use it.
- Optional: a daily trigger appends the latest market rate to `FX Rates`.

## Marketing rules (spend changes daily)
- Spend is logged daily or per campaign in `Marketing`, in any currency, converted at that day's rate.
- Tag spend to a SKU where possible. Untagged spend is "General".
- Allocate General spend to SKUs in proportion to that period's revenue.
- Metrics: ROAS = revenue / ad spend; CAC = ad spend / orders; Profit after ads.
- Show weekly spend trend and flag any campaign with ROAS below 1.

## Core formulas
- Landed cost per unit = (buy price + shipment + China courier + BD courier + other) / qty, all in BDT
- Stock = purchased qty - sold qty - returned qty (returns go back to stock only if marked resellable)
- Profit per SKU = sales value - landed cost of units sold - allocated marketing
- Margin % = profit / sales value
- Days of stock left = stock / average daily sales (last 14 days)
- Break-even units = fixed spend on SKU / (unit price - landed cost)
- Cash received vs pending COD, from the SteadFast tab

## Dashboard layout (keep it calm)
- Top row, max 6 KPI cards: Revenue, Net Profit, Cash Received, Pending COD, Inventory Value, Ad Spend / ROAS
- Two charts only: weekly profit trend, expense split by category
- One product table: SKU, stock, profit, margin, status color
- Filters: date range + product dropdown only
- Color is for status only: green = healthy, amber = low stock, red = losing money
- Anything else goes on drill-down tabs (Products, Cash Flow, Expenses, Marketing)

## Automation (Apps Script)
- onEdit: auto-fill FX rate, BDT amount, landed cost on new rows
- Custom menu: "Add Sale" and "Add Expense" forms
- Daily trigger (8am): email low-stock and unpaid-COD alerts
- Optional later: SteadFast API sync

## Build order (one step per session, test after each)
1. Create tabs, headers, dropdown validation
2. Import my existing data (sample CSVs in /data)
3. FX Rates + auto BDT conversion
4. Calc tab formulas
5. Dashboard layout and charts
6. Forms and custom menu
7. Alerts and triggers
8. Test with 10 sample orders and check totals against my old sheet

## Style
- Explain each change in plain language before making it
- Keep functions small and commented
- Prefer sheet formulas over script logic when possible
