# Superstore Sales and Profitability Analysis

**Why is a business that sells more keeping less?** An Excel PivotTable and Power BI analysis of 974 cleaned order lines (2021 to 2024) that traces falling margins to heavy discounting and one loss-making product category.

**Tools:** Excel (data cleaning, PivotTables, Summary sheet) and Power BI (dashboard)

| Headline numbers | |
|---|---|
| Total sales | $1,595,943 |
| Total profit | $95,332 |
| Profit margin | 6.0% |
| Sales, 2021 to 2024 | $377K to $472K (+25%) |
| Profit, 2021 to 2024 | $33.8K to $19.5K (-42%) |

---

## 1. Business problem

**Question:** Where is Superstore losing profit, and what is driving it?

Sales grew 25% between 2021 and 2024, but profit fell 42% and margin dropped from 9.0% to 4.1%. The analysis breaks sales and profit down by discount level, category, sub-category, region, segment and year to find where the money is leaking.

**Who would use the answer:**
- **Sales and pricing leaders** deciding discount rules.
- **Category managers** deciding which product lines to reprice or review.
- **Finance** tracking why margin is shrinking while revenue grows.

## 2. Dataset

- **Source:** an order-level sales export. The file header reads "Superstore Orders - export from old system", with a note that some rows were pasted in manually. *Add the original source or link here before publishing.*
- **Size:** 1,035 rows after removing empty rows, **974 order lines** after cleaning. Orders span 2021 to 2024.
- **Important fields:**

| Field | Use in the analysis |
|---|---|
| `Sales`, `Profit`, `Quantity` | Revenue, profit and volume. Profit margin = Profit / Sales |
| `Discount` | Share taken off the price, grouped into a `Discount Band` |
| `Category`, `Sub-Category` | Product hierarchy |
| `Region`, `State`, `Segment` | Where and to whom the sales were made |
| `Order Date` | Yearly and monthly trend |

- **Relevant limitations:** the export was hand-edited, so it needed heavy cleaning (section 3). It has no cost or list-price column, so discounting can't be separated from product cost.

## 3. Data preparation

Done in Excel. Every change is recorded in the `Change_Log` sheet, and removed rows are kept in `Excluded_Rows` so nothing disappears silently.

| Area | Issue | Action | Rows |
|---|---|---|---|
| Structure | 3 junk rows above the header | Deleted so the header sits in row 1 | 3 |
| Structure | Completely empty rows inside the data | Deleted (they stopped the Table at the first gap) | 4 |
| Text | Wrong case and extra spaces in Region, Segment, Category and Customer Name | Cleaned with `PROPER` and `TRIM` | 40 to 60 each |
| **Missing values** | Region blank | Filled in from State (for example Texas = Central) | 6 |
| | Segment blank | Set to `Unknown` (cannot be recovered) | 12 |
| | Customer Name blank | Set to `Unknown` | 10 |
| | Sales blank | Moved to `Excluded_Rows` | 5 |
| | Profit blank | Moved to `Excluded_Rows` | 5 |
| **Data types** | Order Date stored as text | Converted to real dates | 90 |
| | Ship Date stored as text | Converted to real dates | 40 |
| | Sales stored as text (with `$` or commas) | Converted to numbers | 25 |
| | Discount entered as a whole number (20 instead of 0.2) | Divided by 100 | 10 |
| **Invalid values** | Sales zero or negative | Moved to `Excluded_Rows` | 4 |
| | Quantity zero or negative | Moved to `Excluded_Rows` | 6 |
| | Discount negative | Moved to `Excluded_Rows` | 3 |
| | Profit far larger than Sales (likely data-entry error) | Moved to `Excluded_Rows` | 3 |
| **Duplicates** | Exact duplicate rows (only the Row ID differed) | Removed, first copy kept | 35 |
| **Transformation** | Discounts needed grouping for comparison | Added a `Discount Band` column | all |
| Kept on purpose | Negative profit | Kept, these are real losses and the core of the analysis | n/a |
| Kept on purpose | Ship Date earlier than Order Date | Kept and noted, ship date is not used | 8 |

**Row reconciliation:** 1,035 rows after deleting empty rows, minus 26 rows moved to `Excluded_Rows`, minus 35 duplicates, gives **974 rows** in `Clean_Data`.

## 4. Analysis

**Excel PivotTables.** The cleaned data is an Excel Table (`tblSales`), and seven PivotTables sit on top of it. Each shows Sum of Sales, Sum of Profit and a Sum of Margin (profit divided by sales), and each has a one-line insight written beside it.

| Sheet | Question it answers | Rows |
|---|---|---|
| `P1_Category` | Which category makes or loses money? | Category |
| `P2_Region` | Does region explain the margin? | Region |
| `P3_Segment` | Which customer segment is weakest? | Segment |
| `P4_SubCategory` | Which products drive profit and loss? | Sub-Category |
| `P5_Discount` | How does discount level affect margin? | Discount Band (plus order line count) |
| `P6_Cat_Discount` | Is the damage from discounting or from the category? | Discount Band by Category |
| `P7_Trend` | Is the business improving over time? | Year |

**Discount Band.** The one helper column behind `P5` and `P6`, written as an Excel formula inside the Table:

```excel
=IFS([@Discount]=0,"0%", [@Discount]<=0.2,"1-20%", [@Discount]<=0.4,"21-40%", TRUE,"40%+")
```

**Summary sheet.** Pulls the headline totals and the category and discount-band tables into one place, with two charts (below).

**Power BI.** `Superstore_Findings.pbix` loads `Clean_Data` and adds three measures (Total Sales, Total Profit, Profit Margin) that feed a one-page dashboard (section 5).

## 5. Visualisation

Each visual answers one question.

### Power BI dashboard (`Superstore_Findings.pbix`)

| Visual | Fields | Question it answers |
|---|---|---|
| KPI visuals: Total Sales, Total Profit, Profit Margin | Measures | How healthy is the business overall? |
| Line chart | Sales and Profit by month of Order Date | Is there seasonality, and do sales and profit move together? |
| Scatter chart | Profit by Discount Band | At what discount level does profit turn negative? |
| Bar chart | Sales and Profit by Region | Does region explain the profit problem? |
| Column chart | Total Sales and Total Profit | How large is profit relative to sales? |

<!-- After adding a screenshot of the dashboard, uncomment the next line:
![Power BI dashboard](images/powerbi_dashboard.png)
-->

### Excel charts

| Chart | Location | Question it answers |
|---|---|---|
| Sales and Profit by Category (bar) | `Summary` | Which category earns the profit, and which one loses it? |
| Profit by Discount Band (column) | `Summary` | How does profit change as discounts rise? |
| Sales and Profit by Year (line) | `P7_Trend` | Is profit keeping up with sales? |

## 6. Key insights

1. **Discounts above 20% destroy profit.** Margin falls from 18.8% with no discount to 4.9% at 1 to 20%, then to -18.8% at 21 to 40% and -32.1% above 40%. Lines discounted above 20% are 27% of order lines and 19% of sales, but lose $67.8K. Without them, profit would be about $163K instead of $95K.
2. **Furniture is the problem category.** It brings in $498K (31% of sales) but loses $68K, a margin of -13.7%. It loses money at every discount level above zero (-10.1% at 1 to 20% and -24.1% at 21 to 40%). Technology stays profitable up to 40% discount, while Office Supplies turns negative above 20%.
3. **Within Furniture, Tables and Bookcases do the damage.** Tables lose $48.4K (-20.0%) and Bookcases lose $18.9K (-13.9%). Chairs lose a small $2.7K.
4. **Profit depends on one product line.** Copiers earn $133K, more than the company's whole profit of $95K. Machines sell $275K (17% of sales) but earn only $615, a 0.2% margin.
5. **Technology drives the business.** It is 64% of sales at the highest margin, 15.1%.
6. **Margin has fallen every year.** Sales rose from $377K to $472K while margin fell from 9.0% to 6.1%, 5.2% and 4.1%. The business is selling more but keeping less.
7. **Region matters little, segment a bit more.** Regional margins range only from 3.8% (West) to 8.0% (East). Corporate is the weak segment: $290K in sales but only $4.6K in profit, a 1.6% margin, against 6.9% for Home Office.
8. **Sales are seasonal.** They peak in October and November and are lowest in March.

## 7. Business implications

What a decision-maker could investigate or consider next:

- **Set a discount approval rule above 20%.** This is the largest and quickest lever. Check who approves the deep discounts and whether they bring extra volume that justifies the loss.
- **Review Furniture pricing and supplier cost**, starting with Tables and Bookcases, and consider a stricter discount limit for the category.
- **Investigate Machines.** Strong sales with almost no profit points to a pricing or cost problem.
- **Protect Technology and Copiers**, and consider the risk of relying on one product line for the company's profit.
- **Look into Corporate pricing and the West region**, which have the weakest margins in their groups.
- **Plan promotions around the October and November peak** rather than discounting in slow months.
- **Track margin by discount band regularly** so the erosion shows up early.

## 8. Limitations

- **Association, not proof.** The data shows that deep discounts coincide with losses. It can't prove that discounts cause them, because there is no cost or list-price data. Heavily discounted products may already have been low-margin.
- **Excluded rows.** 26 rows with blank, zero, negative or impossible values were removed. Most look like data-entry errors, but if any were real orders, totals would shift slightly.
- **Filled and unknown values.** Six regions were filled in from State. Twelve rows have an `Unknown` segment (a 20.5% margin on very few rows), so they should not be used for segment conclusions.
- **Duplicates.** Rows were treated as duplicates when everything except the Row ID matched. Two genuinely identical orders would have been merged.
- **Small groups.** Some sub-categories (Labels, Paper, Binders) have very little revenue, so their high margins say little.
- **Ship dates.** Eight lines have a ship date before the order date. They were kept because ship date is not used.
- **Not covered:** returns, shipping and operating costs, customer lifetime value, and any forecast.

---

## Repository contents

```
├── README.md
├── Superstore_Findings.pbix        Power BI dashboard
├── data/Superstore_Project.xlsx    Raw_Data, Clean_Data, Excluded_Rows, 7 PivotTables, Summary, Change_Log
└── images/                         Add your dashboard screenshot here
```
