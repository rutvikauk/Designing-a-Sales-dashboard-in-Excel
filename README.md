# E-commerce Sales Dashboard (Excel)

An interactive Excel sales dashboard that analyses e-commerce sales by product category. Users pick a product category from a drop-down (combo box) and instantly see month-by-month and region-wise sales, quantity and profit trends, along with product-level breakdowns.

## Table of Contents

- [Project Overview](#project-overview)
- [Objectives](#objectives)
- [Dataset](#dataset)
- [Project Structure](#project-structure)
- [Features](#features)
- [How It Works](#how-it-works)
- [Getting Started](#getting-started)
- [How to Use the Dashboard](#how-to-use-the-dashboard)
- [Key Excel Functions Used](#key-excel-functions-used)
- [Limitations](#limitations)
- [Future Improvements](#future-improvements)
  
  

## Project Overview

Businesses need a quick way to understand how each product category performs over time and across regions. This project uses Microsoft Excel to build a sales dashboard that:

- Summarises sales, quantity and profit by product category
- Shows monthly trends and regional performance
- Lets users choose a category from a combo box and updates the results automatically

## Objectives

- Analyse sales based on product categories.
- Let users select a product category and view trends month-by-month and product-by-product.
- Build reusable summary tables with SUMIFS and related formulas.
- Visualise results with column charts and a combined dashboard.

## Dataset

The project uses a sample e-commerce sales dataset (about 51,000 order rows) with the following key fields:

| Field | Description |
|---|---|
| Order ID | Unique order identifier |
| Order Date / Ship Date | Order placement and shipment dates |
| Aging | Days between order and shipment (used for histogram bins) |
| Ship Mode | Shipping method |
| Product Category | Category of the product (e.g. Auto & Accessories) |
| Product | Product name |
| Sales | Sales amount |
| Quantity | Units sold |
| Discount | Discount applied |
| Profit | Profit earned on the order |
| Shipping Cost | Cost of shipping the order |
| Order Priority | Priority level of the order |
| Customer ID / Customer Name | Customer identifiers |
| City, State, Country, Region | Customer location |
| Months | Month of the order |

## Project Structure

```
.
├── E_Commerce_Dashboard_Project.xlsx   # Main workbook (Sales Data, Working, Dashboard sheets)
├── Problem_Statement.pdf               # Project brief and task list
└── README.md
```

**Workbook sheets:**

- **Sales Data**: raw order-level dataset.
- **Working**: summary tables (month-wise, region-wise, product-wise), histogram bins, and the combo box helper list.
- **Dashboard**: the combo box, summary charts, and the final dashboard view.

## Features

- **Histogram analysis** of order aging using the Analysis ToolPak.
- **Month-wise table** of total sales and profit.
- **Region-wise table** of sales for the selected category.
- **Category drop-down** (combo box) linked to a cell that drives all formulas.
- **Column charts** for month-wise and region-wise results.
- **Single-page dashboard** that updates when the category changes.

## How It Works

1. The combo box in the **Dashboard** sheet is linked to a cell in **Working** (`R2`), which stores the selected index.
2. The `OFFSET` formula in `R3` returns the chosen category name from the list in `Q2:Q5`.
3. `SUMIFS` formulas in **Working** calculate sales, quantity and profit for that category, by month and by region.
4. Column charts and the dashboard read from these summary tables, so they refresh automatically.

## Getting Started

### Prerequisites

- Microsoft Excel (Windows or Microsoft 365) with the **Analysis ToolPak** add-in enabled (for the histogram step)
- Basic knowledge of charts, formulas and formatting in Excel

### Installation

1. Clone or download this repository:
   ```bash
   git clone https://github.com/[your-username]/[your-repo-name].git
   ```
2. Open `E_Commerce_Dashboard_Project.xlsx` in Excel.
3. If prompted, enable content so that the form controls and formulas work.

### Enabling the Analysis ToolPak (for the histogram)

1. Go to **File > Options > Add-ins**.
2. At the bottom, choose **Excel Add-ins** and click **Go**.
3. Tick **Analysis ToolPak** and click **OK**.

## How to Use the Dashboard

1. Open the **Dashboard** sheet.
2. Click the **Product Category** combo box and choose a category.
3. Review the updated:
   - Month-wise sales and profit table and chart
   - Region-wise sales table and chart
   - Product-level sales figures
4. To analyse another category, pick it from the drop-down again.

## Key Excel Functions Used

| Function | Purpose |
|---|---|
| `SUMIFS` | Sums sales, quantity and profit with one or more criteria (category, month, region) |
| `OFFSET` | Returns the selected category name from the list, based on the combo box index |
| Histogram (Analysis ToolPak) | Builds frequency bins for order aging |
| Combo box (Form Controls) | Lets users pick a product category |

## Limitations

- Analysis is limited to the sample dataset provided; it is not connected to a live data source.
- Summary tables must be refreshed manually if the raw data in **Sales Data** changes in size. Full-column references (e.g. `H:H`) help, but check the ranges after adding data.
- Built for Excel; formulas and form controls may behave differently in other spreadsheet tools.

## Future Improvements

- Add slicers or PivotTables for additional filters (year, region, ship mode).
- Move the data into Power Query or a database for larger datasets.
- Add KPI cards for total sales, total profit and profit margin.
- Publish the dashboard on Power BI or Google Sheets.

