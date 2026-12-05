# AtliQ Hardware: Sales & Finance Analytics in Excel

Customer, market and P&L reports for AtliQ Hardware, FY2019 to FY2021, built in Excel with Power Query, Power Pivot, DAX and pivot tables.

This is my final project for the Codebasics course **Excel: Mother of Business Intelligence**. AtliQ Hardware is the made-up company used in the course, and the data comes from the course.

![FY2021 at a glance](images/slide-05.png)

## The business problem

AtliQ Hardware sells computer hardware to 67 customers in 23 markets across Asia-Pacific, Europe and North America. It sells through retail stores, its own AtliQ stores and online platforms like Amazon and Flipkart.

The company grew fast, and managers needed clear reports on sales, targets and profit. AtliQ's fiscal year runs from September to August, so FY2021 is September 2020 to August 2021.

I built four reports:

| Report | What it shows |
| --- | --- |
| Customer Performance | Net sales per customer for FY2019, FY2020 and FY2021, and growth from FY2020 to FY2021 |
| Market vs Target | FY2021 net sales against the target for each market and region |
| P&L by Year | Net sales, COGS, gross margin and GM % per year |
| P&L by Month | The same P&L for every month and quarter of FY2021 |

## How I built it

1. **Load.** Power Query loads every CSV file from one folder: customers, products, markets and monthly sales. When new files come in, a refresh updates everything.
2. **Clean.**
   - Fixed typos in customer names ("AltiQ Exclusive" and "Atliq Exclusive" became "AtliQ Exclusive").
   - Replaced "nan" regions with "NA".
   - Turned negative quantities into positive ones with `Number.Abs`.
3. **Date table.** I built a date table in Power Query from September 2018 to August 2021 and added a fiscal year column. Adding four months to a date gives its fiscal year:

   ```m
   #"Added Custom"  = Table.AddColumn(#"Renamed Columns2", "FY Month", each Date.AddMonths([month], 4)),
   #"Added Custom1" = Table.AddColumn(#"Added Custom", "FY", each Date.Year([FY Month]))
   ```

4. **Data model.** In Power Pivot, I linked the monthly sales table to the customer, product, market and date tables.

   ![Data model](images/slide-04.png)

5. **Reports.** I wrote DAX measures for net sales per year, targets, COGS, gross margin and GM %. Then I built the four reports as pivot tables, with conditional formatting and two charts.

## What I found (FY2021)

- **Sales tripled, but margin fell.** Net sales grew to $598.9M, up 204% from $196.7M in FY2020. But GM % fell every year: 41.4% in FY2019, 37.3% in FY2020 and 36.4% in FY2021. In FY2021, COGS grew a bit faster than net sales (+209% vs +204%).
- **Every market missed its target.** Total net sales were $598.9M against a $653.8M target (-8.4%).
  - Poland (-15.4%), Canada (-12.6%) and Spain (-12.4%) missed by the most.
  - The biggest gaps in dollars were in the USA ($10.2M) and India ($9.6M).
- **Amazon is the biggest customer.** It brought $82.1M, or 13.7% of net sales. AtliQ's own stores (AtliQ Exclusive and Atliq e Store) brought $114.1M, or 19.1%. All 67 customers grew in FY2021.
- **November and December are the peak.** Together they brought $152.4M, 25% of the year's sales. From January to August, sales stayed flat at $41M to $45M a month.

![Market performance vs target](images/slide-07.png)

![P&L by year](images/slide-08.png)

## What I would recommend

- **Look at costs and pricing.** Sales grew fast, but GM % kept falling.
- **Review how targets are set.** Every market missed by 4% to 15%. Start with Poland, Canada and Spain.
- **Plan early for November and December.** A quarter of yearly sales comes in these two months.
- **Keep growing AtliQ's own stores.** They bring 19% of sales, and AtliQ Exclusive grew 246% in FY2021.

## Files

| File | What it is |
| --- | --- |
| [`AtliQ_Sales_Report.xlsx`](AtliQ_Sales_Report.xlsx) | The Excel report: Customer Report, Market Report, P&L Year and P&L Month |
| [`AtliQ_Sales_Finance_Analytics.pdf`](AtliQ_Sales_Finance_Analytics.pdf) | The presentation, 11 slides |
| [`images/`](images) | All slides as pictures |
| [`certificate/`](certificate) | My course certificate |

The Power Query source still points to the data folder on my computer. To refresh the data, change the folder path in the `Sales` query.

## Tools

Excel, Power Query (M), Power Pivot, DAX, pivot tables, conditional formatting, PowerPoint

## Certificate

I completed **Excel: Mother of Business Intelligence** by Codebasics on 5 December 2026 (certificate ID CB-51-56619).

---

Sohrab Rana · [Portfolio](https://sohrabrana.github.io/) · [LinkedIn](https://www.linkedin.com/in/sohrab-rana/)
