# Amazon India Sales & Business Performance Dashboard

**Analyst:** Manik Dey  
**Tool:** Microsoft Excel (Pivot Tables, Charts, Slicers, SUMIFS/COUNTIFS formulas)  
**Dataset Period:** 1 January 2024 – 30 August 2026  
**Repository:** [Amazon-India-Dashboard](https://github.com/manik-dey-89/Amazon-India-Dashboard)

---

## Dashboard Preview

![Amazon India Dashboard](screenshots/Amazon%20india%20dashboard%20(MANIK%20DEY).png)

---

## Project Overview

This project builds an end-to-end executive business performance dashboard for a simulated Amazon India sales operation. Starting from 10,000 raw order records, the analysis covers total revenue, profitability, product and category mix, order fulfilment quality, payment channel behaviour, and geographic distribution across Indian states. All calculations are live-linked to the Raw Data sheet — changing any source record updates every KPI and chart on the dashboard without manual refresh.

---

## Project Objectives

1. Aggregate and validate 10,000 order records across five product categories and 29 Indian states.
2. Measure overall sales revenue, profit, and margin at the total, annual, and category level.
3. Identify the top-selling products and the categories that drive the most volume and value.
4. Quantify operational losses from cancellations and returns, and isolate which categories bear the greatest risk.
5. Understand how payment method and fulfilment channel choices affect sales share and margin.
6. Provide an interactive, slicer-driven dashboard that lets a business user filter the view without touching formulas.

---

## Tools Used

| Tool | Purpose |
|------|---------|
| Microsoft Excel | Data storage, cleaning, formula-driven analysis, charting, and dashboard layout |
| Excel Pivot Tables | Dynamic aggregation by year, category, state, and payment method |
| Excel Slicers | Interactive filters on the main dashboard (Year, Category, Order Status) |
| SUMIFS / COUNTIFS | KPI calculations that mirror pivot results for cross-validation |
| Conditional Formatting | Traffic-light colour coding on KPI cells and category loss rates |
| Named Ranges | `rdDate`, `rdSales`, `rdProfit` reference the Raw Data columns so analysis sheets update automatically |

---

## Dataset Overview

| Attribute | Value |
|-----------|-------|
| Source | Simulated Amazon India transactional data |
| Total records | 10,000 orders |
| Date range | 1 Jan 2024 – 30 Aug 2026 |
| Columns | 13 (Order ID, Order Date, Category, Product, Quantity, Unit Price, Discount %, Total Sales, Profit, Payment Method, Fulfillment, Order Status, State) |
| Categories | Electronics & Mobiles, Apparel & Fashion, Home & Kitchen, Beauty & Personal Care, Pantry & Groceries |
| States covered | 29 Indian states |

The Raw Data sheet contains one row per transaction. Order IDs follow the pattern `IN-AMD-XXXXXX`. Monetary values are stored as numbers (₹) with the currency symbol applied by cell format, so they feed directly into sum formulas without text-stripping.

---

## Data Preparation and Validation

- **Duplicate check:** Order ID column scanned for duplicates using `COUNTIF`; none found.
- **Date validation:** All 10,000 Order Date values fall within 2024–2026; confirmed by MIN/MAX formula on the date column.
- **Numeric integrity:** `Diff vs Raw` rows on every analysis sheet verify that SUMIFS totals equal the pivot grand totals. All differences reconcile to ₹0.00 (marked ✔ Reconciled in the workbook).
- **Discount formatting:** Stored as a decimal percentage (e.g. 0.25 displayed as 25.0%) so it multiplies correctly in Total Sales formulas.
- **Total Sales formula:** `= Quantity × Unit Price × (1 − Discount %)` applied row-by-row in the source data.

---

## Workbook Structure

| Sheet | Contents |
|-------|----------|
| `Raw Data` | 10,000 source transaction rows |
| `Dashboard` | Executive summary with KPI tiles, charts, and slicers |
| `1. Sales & Profit` | Year-wise revenue and profit breakdown |
| `2. Category & Products` | Category performance and Top 10 products by sales |
| `3. Order Status` | Delivery, return, and cancellation metrics |
| `Payment, Fulfillment & Geograph` | Payment method, fulfilment channel, and state-level analysis |

---

## KPI Definitions and Calculation Formulas

| KPI | Definition | Formula Pattern |
|-----|-----------|-----------------|
| **Total Sales** | Sum of all `Total Sales (Rs.)` values | `=SUMIFS(rdSales, rdDate, ">="&startDate, rdDate, "<="&endDate)` |
| **Total Profit** | Sum of all `Profit (Rs.)` values | `=SUMIFS(rdProfit, rdDate, ">="&startDate, rdDate, "<="&endDate)` |
| **Profit Margin %** | Profit as a percentage of Sales | `= Total Profit / Total Sales × 100` |
| **Average Order Value** | Mean revenue per order | `= Total Sales / Total Order Count` |
| **Return Rate %** | Returned orders as % of total | `= Returned Orders / Total Orders × 100` |
| **Cancellation Rate %** | Cancelled orders as % of total | `= Cancelled Orders / Total Orders × 100` |
| **Non-Delivered Revenue %** | Revenue from non-delivered orders | `= (Returned + Cancelled Revenue) / Total Sales × 100` |
| **Category Margin %** | Profit ÷ Sales within each category | `=SUMIFS(rdProfit, rdCat, category) / SUMIFS(rdSales, rdCat, category)` |

---

## Summary KPIs (Full Dataset, Jan 2024 – Aug 2026)

| Metric | Value |
|--------|-------|
| Total Sales | ₹15,57,89,893.89 (₹15.58 Crore) |
| Total Profit | ₹3,31,67,008.49 (₹3.32 Crore) |
| Overall Profit Margin | 21.29% |
| Total Orders | 10,000 |
| Total Units Sold | 24,926 |
| Average Order Value | ₹15,579 |
| Delivered Orders | 8,147 (81.47%) |
| Return Rate | 4.85% |
| Cancellation Rate | 5.00% |
| Revenue Lost (Returns + Cancellations) | ₹1.56 Crore |

### Year-wise Breakdown

| Year | Sales (₹) | Profit (₹) | Orders | Margin % | Sales Share |
|------|-----------|------------|--------|----------|-------------|
| 2024 | ₹5,70,12,820 | ₹1,21,31,109 | 3,705 | 21.28% | 36.60% |
| 2025 | ₹5,74,26,873 | ₹1,22,02,423 | 3,744 | 21.25% | 36.86% |
| 2026 (Jan–Aug) | ₹4,13,50,201 | ₹88,33,476 | 2,551 | 21.36% | 26.54% |

---

## Category Performance

| Category | Sales (₹) | Profit (₹) | Units Sold | Margin % |
|----------|-----------|------------|-----------|----------|
| Electronics & Mobiles | ₹12,35,69,507 | ₹2,63,10,257 | 7,579 | 21.29% |
| Home & Kitchen | ₹1,79,73,219 | ₹38,37,268 | 4,684 | 21.35% |
| Apparel & Fashion | ₹98,31,025 | ₹20,85,354 | 6,452 | 21.21% |
| Beauty & Personal Care | ₹28,89,179 | ₹6,04,390 | 3,734 | 20.92% |
| Pantry & Groceries | ₹15,26,964 | ₹3,29,738 | 2,477 | 21.59% |

---

## Top 10 Products by Sales

| Rank | Product | Sales (₹) | % of Top-10 |
|------|---------|-----------|------------|
| 1 | Laptop Backpack | ₹2,65,29,187 | 18.74% |
| 2 | Power Bank 20000mAh | ₹2,55,48,449 | 18.05% |
| 3 | 5G Smartphone | ₹2,43,30,766 | 17.19% |
| 4 | Wireless Earbuds | ₹2,38,48,641 | 16.85% |
| 5 | Smartwatch | ₹2,33,12,463 | 16.47% |
| 6 | Stainless Steel Dinner Set | ₹38,65,114 | 2.73% |
| 7 | Cotton Bedsheet Double | ₹37,89,134 | 2.68% |
| 8 | Water Purifier | ₹37,85,925 | 2.67% |
| 9 | Induction Cooktop | ₹35,10,999 | 2.48% |
| 10 | Mixer Grinder 750W | ₹30,22,047 | 2.14% |

---

## Payment Method Analysis

| Payment Method | Sales (₹) | Profit (₹) | Margin % | Sales Share |
|----------------|-----------|------------|----------|-------------|
| UPI | ₹7,85,15,436 | ₹1,66,53,494 | 21.21% | 50.40% |
| Credit/Debit Card | ₹3,10,69,231 | ₹65,25,646 | 21.00% | 19.94% |
| Cash on Delivery | ₹2,31,01,584 | ₹50,08,107 | 21.68% | 14.83% |
| Net Banking | ₹1,54,19,486 | ₹32,92,297 | 21.35% | 9.90% |
| Amazon Pay Later | ₹76,84,157 | ₹16,87,464 | 21.96% | 4.93% |

---

## Fulfillment Channel Analysis

| Fulfillment Method | Sales (₹) | Profit (₹) | Margin % | Sales Share |
|--------------------|-----------|------------|----------|-------------|
| Amazon FBA | ₹10,75,28,288 | ₹2,28,82,415 | 21.28% | 69.02% |
| Seller Flex | ₹3,11,98,392 | ₹68,15,055 | 21.84% | 20.03% |
| Merchant FBM | ₹1,70,63,214 | ₹34,69,539 | 20.33% | 10.95% |

---

## Order Status Breakdown

| Status | Count | Revenue (₹) | % Orders | % Revenue |
|--------|-------|-------------|----------|-----------|
| Delivered | 8,147 | ₹12,58,94,210 | 81.47% | 80.81% |
| Shipped | 868 | ₹1,42,46,941 | 8.68% | 9.14% |
| Returned | 485 | ₹79,60,583 | 4.85% | 5.11% |
| Cancelled | 500 | ₹76,88,159 | 5.00% | 4.93% |

---

## Top States by Order Volume

| Rank | State | Orders |
|------|-------|--------|
| 1 | Maharashtra | 1,840 |
| 2 | Karnataka | 1,515 |
| 3 | Delhi | 1,444 |
| 4 | Tamil Nadu | 1,109 |
| 5 | Uttar Pradesh | 991 |
| 6 | Telangana | 906 |
| 7 | West Bengal | 665 |
| 8 | Gujarat | 591 |

---

## Business Findings

**1. Electronics dominates revenue but Pantry leads on margin.**  
Electronics & Mobiles accounts for 79.3% of total sales (₹12.36 Cr of ₹15.58 Cr) but its 21.29% margin is the same as the blended average. Pantry & Groceries posts the highest margin at 21.59%, suggesting that volume-driven categories like electronics absorb more fulfilment costs, narrowing their relative advantage.

**2. Five products generate over 85% of top-product revenue.**  
The top five products (Laptop Backpack, Power Bank, 5G Smartphone, Wireless Earbuds, Smartwatch) together account for 87.3% of the Top-10 sales pool, each contributing roughly ₹2.3–2.7 Cr. The remaining five products each contribute under ₹39 lakh, indicating a highly concentrated product dependency.

**3. UPI is the dominant payment method and accounts for half of all sales.**  
UPI drives 50.4% of revenue (₹7.85 Cr), more than the next four methods combined. Its 21.21% margin is marginally below the blended rate, while Amazon Pay Later — the smallest channel at 4.93% share — posts the highest margin at 21.96%, possibly because deferred-payment buyers select higher-value items.

**4. FBA handles 69% of orders but Seller Flex earns a higher margin.**  
Amazon FBA processes the majority of volume (7,054 orders, 69% of sales) at a 21.28% margin. Seller Flex, used for 1,966 orders, achieves 21.84% — 56 basis points higher — suggesting that seller-managed logistics on select SKUs retains more profit per rupee of sales.

**5. Apparel carries the highest attrition rate among all categories.**  
Apparel & Fashion has 258 combined returns and cancellations (110 returned, 148 cancelled), a 10.00% loss rate against its order count. Combined with its relatively lower average selling price, this makes apparel the category most exposed to margin erosion from fulfilment failures.

---

## Business Recommendations

**1. Reduce Apparel return and cancellation rates with better size guidance.**  
With a 10% loss rate, Apparel generates outsized operational cost relative to its ₹98 lakh revenue. Adding detailed size charts, fit guides, and customer reviews to product listings is a proven lever to cut returns. Even halving the return rate would recover approximately ₹40 lakh in otherwise lost revenue.

**2. Increase Seller Flex and Amazon Pay Later adoption on eligible SKUs.**  
Seller Flex's 21.84% margin and Amazon Pay Later's 21.96% margin both outperform the company average of 21.29%. Encouraging eligible sellers to use Flex fulfilment, and surfacing Pay Later more prominently at checkout for high-value electronics, could lift the blended margin without requiring any change to pricing or procurement.

**3. Diversify the product portfolio beyond the top five products.**  
Five products contributing 87% of top-product sales creates concentration risk. Allocating some marketing budget to Home & Kitchen (which already posts a 21.35% margin) and Beauty & Personal Care could grow these categories toward the ₹1 Cr+ sales band and reduce dependency on a handful of electronics accessories.

---

## Dashboard Features and Navigation

- **KPI Tiles:** Seven headline metrics (Total Sales, Total Profit, Profit Margin, Total Orders, Units Sold, Return Rate, Cancellation Rate) are displayed in the top banner of the dashboard and update instantly when slicers are applied.
- **Year Slicer:** Filter the entire dashboard to 2024, 2025, 2026, or any combination of years.
- **Category Slicer:** Isolate one or more product categories across all charts and KPI tiles simultaneously.
- **Order Status Slicer:** Focus the view on Delivered, Shipped, Returned, or Cancelled orders.
- **Charts included:** Year-wise Sales & Profit bar chart, Category sales breakdown, Top-10 Products horizontal bar, Order Status donut, Payment Method stacked bar, Fulfilment channel comparison, and a State-level order volume column chart.
- **Analysis Sheets:** Four dedicated sheets (`1. Sales & Profit`, `2. Category & Products`, `3. Order Status`, `Payment, Fulfillment & Geograph`) contain the full tabular breakdowns that back every dashboard visual.
- **Reconciliation Row:** Each analysis sheet contains a "Diff vs Raw" row that must remain zero — this is the built-in data integrity check.

---

## Project Limitations

- **Simulated dataset:** The 10,000 records are generated data modelling realistic Indian e-commerce patterns. Findings should not be generalised to actual Amazon India operations.
- **No real-time feed:** The workbook is a static snapshot. It does not connect to any live API or database.
- **2026 data is partial:** The dataset covers only January–August 2026 (2,551 orders, 26.54% of total sales), so year-on-year comparisons for 2026 are not meaningful without annualising.
- **Single currency, no FX:** All values are in Indian Rupees. Cross-border or USD comparisons are outside scope.
- **No customer dimension:** The data contains no customer ID, repeat-purchase, or cohort information, so customer lifetime value and retention metrics cannot be calculated.

---

## Files in This Repository

```
Amazon-India-Dashboard/
│
├── README.md                                        ← This file
│
├── data/
│   └── (original dataset — if present)
│
├── dashboard/
│   └── Amazon_India_Dashboard_(MANIK_DEY).xlsx      ← Final Excel workbook
│
└── screenshots/
    ├── Amazon india dashboard (MANIK DEY).png       ← Dashboard screenshot
    └── Amazon india dashboard(MANIK_DEY).pdf        ← Dashboard PDF export
```

---

*Project by Manik Dey | manikdey1999@gmail.com*
