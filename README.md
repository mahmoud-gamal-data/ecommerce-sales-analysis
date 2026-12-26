# E-Commerce Sales Analysis — Online Retail II (2010–2011)

![E-commerce sales dashboard](screenshots/01_dashboard.png)

An Excel dashboard built on two years of real transaction data from a UK online gift-ware retailer. The workbook
cleans 1,067,371 raw rows down to 959,912 merchandise sales lines, then turns them into a one-page dashboard with
native Excel charts, a rebuildable pivot summary, and a full audit trail.

**Headline numbers:** £18,592,271 revenue · 37,848 orders · £491 average order value ·
5,763 active customers · 72.2% repeat rate · 7.2% return rate.

---

## 1. Business questions

1. **How did revenue move between 2010 and 2011, and what shapes the year?** Is the business growing, and is growth coming from more orders or bigger baskets?
2. **Which markets, products and customers actually carry the revenue?** Where is the concentration risk?
3. **How much of the customer base is repeat business, and what is a customer worth over the two years?**
4. **How much revenue comes back as returns, and when?**
5. **When do customers buy — which weekday and which hours — and what would that mean for staffing or campaign timing?**

## 2. Data

| | |
|---|---|
| Dataset | **Online Retail II** (UCI Machine Learning Repository, dataset 502) |
| Source page | https://archive.ics.uci.edu/dataset/502/online+retail+ii |
| Direct download used | https://archive.ics.uci.edu/static/public/502/online+retail+ii.zip |
| Licence | **CC BY 4.0** (Creative Commons Attribution 4.0 International) |
| Attribution | Daqing Chen, UCI Machine Learning Repository |
| Raw file | `online_retail_II.xlsx` from the download above — 45 MB, so it is not committed to this repository; download it from the UCI link |
| Raw size | **1,067,371 rows × 8 columns**, two sheets (`Year 2009-2010`: 525,461 rows, `Year 2010-2011`: 541,910 rows) |
| Raw date range | **1 Dec 2009 – 9 Dec 2011** |
| Columns | Invoice, StockCode, Description, Quantity, InvoiceDate, Price, Customer ID, Country |
| Unit of observation | One invoice line: one product on one invoice, at one price |
| Analysis window | **1 Jan 2010 – 9 Dec 2011** (the Dec-2009 stub is excluded, see cleaning step 11) |
| Clean sales table | **959,912 lines**, 37,848 invoices, 4,737 products, 43 countries |

This is a real wholesale-style gift-ware business, not consumer retail: the average order is
278 units, which is why average order value is £491 rather than the £30–£60
you would see in a consumer shop. Every figure below is a direct aggregation of those rows.

## 3. Cleaning — what was actually done

Full detail with the same numbers is in the workbook's **Cleaning_Log** sheet.

| # | Step | Rows affected | Why |
|---|---|---|---|
| 1 | Raw rows combined | 1,067,371 | Two sheets of consecutive years, same 8 columns, no header or encoding problems |
| 2 | Duplicates within each sheet | −12,133 | 6,865 in sheet 1, 5,268 in sheet 2 — identical in all 8 columns, kept the first |
| 3 | Cross-sheet overlap | −22,202 | The two files both contain 1–9 Dec 2010 (1,088 invoices); kept the 2009-2010 copy |
| 4 | Type fixes | 8 columns | InvoiceDate text → datetime; Invoice and StockCode kept as text; Customer ID → nullable integer (blank = guest, not zero) |
| 5 | Text clean-up | 4,275 | Trimmed whitespace in StockCode/Description/Country; blank descriptions labelled "(no description)" |
| 6 | Cancellations split out | −19,104 | C-prefix credit notes moved to a separate returns table, so sales are never netted against returns |
| 7 | Stock adjustments removed | −3,393 | Negative quantities on normal invoices are write-offs, not sales |
| 8 | Non-merchandise removed | −5,980 | Postage, manual entries, carriage, discounts, samples, bank charges, Amazon fees, charity, gift vouchers, test products (£927,575 of value) |
| 9 | Zero / negative price removed | −6,019 | Free items, samples and pricing errors cannot contribute revenue |
| 10 | Quantity outliers removed | −9 | Nine lines above 10,000 units (e.g. 74,215 storage jars, 80,995 paper-craft kits) — keying errors worth £252,683 |
| 11 | Partial month removed | −43,295 | 2009 is one month only; keeping it would create a false "December collapse" in every trend |
| 12 | **Clean sales table** | **959,912** | Merchandise lines behind every KPI, pivot and chart |

Missing values were handled by meaning rather than by deleting rows: 22.8% of raw rows have no Customer ID
(235,151 rows) — those are guest/till sales. They stay in revenue and order counts and are
excluded only from customer-level metrics, where they cannot be attributed.

## 4. What is in the workbook

| Sheet | What it holds |
|---|---|
| **Dashboard** | One page: 6 KPI tiles, 5 native Excel charts, and four written findings |
| **Pivot_Summary** | Eight labelled pivot blocks (month × year, country, product, international markets, customer segments, weekday, weekday × hour heatmap, returns) with row/column/value fields stated |
| **Data** | 37,848 invoices — one row per invoice: date, hour, weekday, month, year, customer, customer type, country, lines, units, revenue |
| **Data_Products** | 4,737 products with units, orders, revenue and average price |
| **Data_Returns** | 7,891 credit notes with date, customer, country and value |
| **Cleaning_Log** | Every transformation above, with row counts |
| **Read_Me** | KPI definitions, licence, how to rebuild the pivots |

The **Data** sheet is invoice-level rather than line-level so the workbook opens instantly and every pivot can still be
rebuilt from it; product-level detail lives in **Data_Products** and returns in **Data_Returns**.

## 5. KPI definitions

| KPI | Definition | Value |
|---|---|---|
| Total revenue | SUM of Quantity × Price on clean merchandise sales lines | £18,592,271 |
| Orders | COUNT(DISTINCT Invoice) on clean sales lines | 37,848 |
| Average order value (AOV) | Revenue ÷ Orders | £491 |
| Units sold | SUM(Quantity) | 10,537,079 |
| Active customers | Distinct non-blank Customer ID with at least one order | 5,763 |
| Orders per customer | Orders ÷ active customers | 6.09 |
| Repeat customer rate | Customers with 2+ orders ÷ active customers | 72.2% |
| Top-1% revenue share | Revenue from the 58 largest customers ÷ total revenue | 31.2% |
| UK revenue share | Revenue from Country = United Kingdom ÷ total revenue | 85.1% |
| Return rate | Value of credit notes ÷ (net sales + returns) | 7.2% |
| Median order value | Median of revenue per invoice | £301 |

## 6. Pivot logic

Every block on **Pivot_Summary** states the fields used, so each one can be rebuilt with Insert ▸ PivotTable on the
Data sheet:

| Pivot | Rows | Columns | Values |
|---|---|---|---|
| 1 — Revenue by month and year | Month | Year | SUM Revenue, COUNT Invoice, AVERAGE per order |
| 2 — Revenue by country | Country (top 10 + Other) | — | SUM Revenue, COUNTD Invoice, COUNTD Customer ID, % of total |
| 3 — Top products | Product (StockCode) | — | SUM Revenue, SUM Quantity, COUNTD Invoice |
| 3b — International markets | Country, UK filtered out | — | SUM Revenue, COUNTD Invoice |
| 4 — Customer segments | Orders per customer (grouped) | — | COUNT Customer ID, SUM Revenue, % of revenue |
| 5 — Revenue by weekday | Weekday | — | SUM Revenue, COUNTD Invoice |
| 6 — Weekday × hour | Weekday | Hour | SUM Revenue (colour scale) |
| 7 — Returns by month | Month (credit notes only) | — | SUM −Revenue, COUNT rows |

## 7. Findings

**1. This is a wholesale business, and the year has one peak that decides the result.**
Revenue was £18,592,271 across 37,848 orders, an average order of £491 and
278 units. November 2011 alone produced £1,452,113 — 16% of the
whole of 2011 and 2.4× January. October and November together are 28% of 2011 revenue,
and the same shape appears in 2010 (£1,429,553 in November). Planning, stock and staffing all hinge on a six-week window.

**2. Growth stalled in 2011: the basket grew, the order count did not.**
Like-for-like January–November, revenue rose 2.2% (£8,591,104 →
£8,779,577) while orders fell 3.7%
(18,077 → 17,406). Average order value rose from
£475 to £504. In plain terms: fewer customers, bigger baskets — a
retention problem hiding inside a flat revenue line.

**3. A small number of accounts carries the business.**
72.2% of customers ordered more than once. The top 1% of customers (58 accounts)
generated 31.2% of revenue, and the 921 customers with 10+ orders generated
66.7%. At the other end, one-time buyers are 1,603 people
worth 3.5% of revenue. Losing a handful of accounts would hurt
more than losing a few hundred small ones.

**4. International is small but unusually concentrated — and it is not really "retail".**
The UK is 85.1% of revenue (£15,827,498). Of the £2,764,773 sold abroad, EIRE alone is
£604,468 from just 3 accounts, and the Netherlands £534,728
from 22. Products, by contrast, are spread thin: the top
three products are only 4.0% of revenue and the top ten 7.7%, spread across 4,737 products.
The concentration risk sits in a handful of customer accounts, not in the product range.

**5. Returns cost 7.2% of gross sales, and they cluster around the peak.**
18,091 credit-note lines worth £1,436,215 were issued in the window (7.2% of gross).
November–December returns alone are £375,135 — the same weeks the business is shipping hardest, which is
exactly when picking and packing errors are most likely.

**6. Buying happens mid-week and mid-morning.**
Thursday is the strongest day (£3,865,123) and Saturday has no transactions at all — the business does not invoice at
weekends. 40% of all revenue is invoiced between 10:00 and 12:59. Campaign
sends and outbound calling that ignore that pattern are pushing against the grain of the data.

## 8. Limitations

- **The data is old (2010–2011) and ends on 9 Dec 2011.** December 2011 is a part-month and is labelled as such everywhere; it is not comparable with a full month.
- **No cost, margin or marketing data.** Everything here is revenue and volume. Nothing in this workbook says whether the biggest accounts or the biggest products are the most profitable.
- **22.8% of rows have no Customer ID**, so customer-level analysis covers 746,362 of 959,912 lines. Guest revenue is 13.2% of the total.
- **Returns are measured by value, not reason.** The dataset has no return reason or restocking outcome, so the return rate cannot be diagnosed further.
- **Outliers were removed, not modelled.** Nine very large quantity lines (£252,683) were excluded; keeping them would have moved AOV and units by a few percent.
- **Customer ID is an account, not a person or a household.** One account can cover several buyers, and the same buyer can appear as a guest.
- **The workbook has no slicers.** Slicers require a live PivotTable/PivotCache in the file; this workbook uses static summary tables so it opens cleanly in Excel, LibreOffice and Google Sheets. Filter the Data sheet or rebuild a pivot to explore.

## 9. What I would do next

1. **Add cost data** and re-cut every finding by gross margin, not revenue — the product and account rankings will change.
2. **RFM segmentation and cohort retention** on the 5,763 identified customers, to test whether the 2011 order decline is churn or fewer new accounts.
3. **Market-basket analysis** on the invoice lines to build bundles around the top products rather than discounting them.
4. **Returns deep-dive** by product and by week, to see whether the November–December return spike is a product problem or a fulfilment problem.
5. **Demand forecast for the October–November peak**, using 2010 and 2011 weekly patterns as the seasonal baseline.
6. **Port the same model to SQL + Power BI** so the cleaning and the KPI layer live in a warehouse rather than in a spreadsheet.

## 10. Reproducing this

1. Download the raw file from the UCI link above (`online_retail_II.zip` → `online_retail_II.xlsx`).
2. Apply the twelve steps in section 3 / the Cleaning_Log sheet in order.
3. Rebuild the pivots in section 6 on the Data sheets.
4. Every number in this README is the same number shown on the Dashboard or in Pivot_Summary — nothing here is typed by hand.

*Prepared by Mahmoud Gamal. Data: UCI Machine Learning Repository, CC BY 4.0.*
