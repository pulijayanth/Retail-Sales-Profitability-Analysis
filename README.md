# Retail Sales & Profitability Analysis

An end-to-end retail sales analysis built in Microsoft Excel 365. The workbook turns 500 synthetic order records into an interactive dashboard and decision-ready views of revenue, cost, profit, margins, discounting, regions, categories, salespeople, and monthly trends.

> **Portfolio data notice:** All 500 records are synthetic and created for learning and portfolio demonstration. They do not represent real customers, transactions, or company performance.

## Dashboard preview

<img width="1822" height="722" alt="Dashboard" src="https://github.com/user-attachments/assets/7c7b1b7d-b6c0-4ba3-8d98-ecfaa566be67" />
<img width="1497" height="582" alt="Dashboard_Screenshot" src="https://github.com/user-attachments/assets/04225289-b86b-4a19-840e-c675bb593f44" />


## Project goals

- Analyze sales and profitability across regions, categories, salespeople, discounts, and time.
- Use Excel formulas to calculate and validate business metrics.
- Summarize the transaction data with PivotTables and PivotCharts.
- Present the results in a filterable dashboard that supports business review.

## Dataset at a glance

| Measure | Value |
|---|---:|
| Synthetic records / orders | 500 |
| Date coverage | January 1–December 28, 2026 |
| Units sold | 4,992 |
| Total revenue | ₹56,149,965 |
| Total profit | ₹12,340,715 |

Each row represents an order record. The dataset contains the following 15 fields:

| Column | Description |
|---|---|
| `Order_ID` | Unique order identifier |
| `Order_Date` | Date of the order |
| `Region` | Sales region: East, North, South, or West |
| `Salesperson` | Salesperson assigned to the order |
| `Category` | Product category |
| `Product` | Product name |
| `Units_Sold` | Number of units in the order |
| `Unit_Price` | Selling price per unit before discount |
| `Unit_Cost` | Cost per unit |
| `Discount` | Discount rate applied to the sale |
| `Revenue` | Sales amount after discount |
| `Total_Cost` | Total cost of units sold |
| `Profit` | Revenue less total cost |
| `Profit_Margin` | Profit as a share of revenue |
| `Margin_Category` | Margin band assigned by the workbook logic |

## Headline results

### Regional performance

| Region | Revenue | Profit | Profit margin |
|---|---:|---:|---:|
| East | ₹13,121,435 | ₹3,012,785 | 22.96% |
| North | ₹11,905,085 | ₹2,562,435 | 21.52% |
| South | ₹13,459,000 | ₹2,909,250 | 21.62% |
| West | ₹17,664,445 | ₹3,856,245 | 21.83% |

West contributed the highest revenue and profit among the regions. East had the highest regional profit margin.

### Salesperson performance

| Salesperson | Orders | Revenue | Profit | Profit margin |
|---|---:|---:|---:|---:|
| Amit | 121 | ₹14,846,315 | ₹3,144,765 | 21.18% |
| Priya | 126 | ₹13,843,115 | ₹3,280,415 | 23.70% |
| Rahul | 123 | ₹11,270,550 | ₹2,353,150 | 20.88% |
| Sneha | 130 | ₹16,189,985 | ₹3,562,385 | 22.00% |

Sneha recorded the most orders and the highest revenue and profit. Priya had the highest salesperson profit margin; Rahul had the lowest revenue, profit, and margin in this comparison.

### Discount performance

| Discount | Orders | Revenue | Profit | Profit margin |
|---:|---:|---:|---:|---:|
| 0% | 143 | ₹21,474,500 | ₹5,628,100 | 26.21% |
| 5% | 110 | ₹13,254,875 | ₹3,028,775 | 22.85% |
| 8% | 1 | ₹50,600 | ₹8,600 | 17.00% |
| 10% | 120 | ₹9,015,750 | ₹1,856,350 | 20.59% |
| 15% | 126 | ₹12,354,240 | ₹1,818,890 | 14.72% |

The 0% discount group had the highest listed profit and margin. The 15% discount group had the lowest listed profit margin. The 8% discount group contains only one order, so it is not a meaningful basis for a general discount policy on its own.

### Category performance

| Category | Units sold | Revenue | Profit | Profit margin |
|---|---:|---:|---:|---:|
| Accessories | 1,599 | ₹1,348,440 | ₹614,690 | 45.59% |
| Electronics | 1,652 | ₹44,287,950 | ₹8,906,450 | 20.11% |
| Furniture | 1,741 | ₹10,513,575 | ₹2,819,575 | 26.82% |

Electronics generated the most revenue and profit. Accessories had the highest category margin, while Furniture had the most units sold. Revenue scale and margin tell different parts of the performance story.

### Monthly analysis

The workbook includes monthly revenue and profit analysis across the covered dates. Monthly figures and growth rates are not reproduced here because verified month-by-month values were not provided for this README. Use the workbook's monthly PivotTable or dashboard chart to inspect the actual trend.

## Business insights and recommendations

- **Review discount depth against profit.** The 15% discount group has a 14.72% margin, compared with 26.21% for orders without discounts. Test whether lower discount tiers can protect profitability while supporting conversion. These group comparisons are descriptive and do not establish that discounts alone caused the difference.
- **Study high-margin category practices.** Accessories has the highest listed category margin at 45.59%. Review its pricing, cost structure, and selling approach for practices that could be applied elsewhere while considering category scale.
- **Keep Electronics profitable as its largest category.** Electronics contributes the highest revenue and profit, but has a lower margin than Accessories and Furniture. Monitor costs and discounting alongside its sales volume.
- **Share effective selling practices.** Sneha leads order count, revenue, and profit, while Priya leads salesperson margin. Compare selling mix and deal patterns to identify practices worth sharing; the summary alone cannot explain the reasons for the differences.
- **Investigate regional opportunities.** West leads revenue and profit, and East leads margin. Compare local product mix, pricing, and discount patterns before deciding how to replicate performance.

## Excel tools and features

The workbook demonstrates:

- **Lookup formulas:** `XLOOKUP` and `INDEX`/`MATCH` for retrieving product or reference data.
- **Aggregations:** `SUMIFS`, `COUNTIFS`, `SUMIF`, and `COUNTIF` for conditional totals and counts.
- **Logic and error handling:** `IF`, `IFERROR`, `SWITCH`, and `CHOOSE` for classification, branching, and controlled error results.
- **Synthetic data generation:** `RANDBETWEEN` for generating sample values. Since random formulas can recalculate, the workbook's generated values may change if they remain live formulas; preserve a static copy of the dataset if exact reproducibility is needed.
- **Analysis and presentation:** Excel Tables, PivotTables, PivotCharts, slicers, a date timeline, conditional formatting, and data validation.

Formula examples below show common patterns for the named fields. Adjust table and column names to match the workbook if it uses different names.

```excel
= XLOOKUP([@Product], ProductTable[Product], ProductTable[Unit_Cost], "Not found")
= INDEX(ProductTable[Unit_Cost], MATCH([@Product], ProductTable[Product], 0))
= SUMIFS(Sales[Revenue], Sales[Region], A2, Sales[Category], B2)
= COUNTIFS(Sales[Region], A2, Sales[Discount], B2)
= IFERROR([@Profit]/[@Revenue], 0)
= IF([@Profit_Margin]>=20%, "On Track", "Review")
```

## Data quality checks

All checks below returned zero exceptions in the reviewed dataset.

| Check | Exceptions |
|---|---:|
| Duplicate order IDs / duplicate records | 0 |
| Missing values | 0 |
| Invalid units | 0 |
| Invalid prices | 0 |
| Invalid costs | 0 |
| Invalid discounts | 0 |
| Blank calculated fields | 0 |

## Workbook workflow

1. **Generate or load the synthetic records** and organize them as a structured Excel table.
2. **Check data quality** for duplicates, missing values, invalid numeric inputs, and blank calculations.
3. **Calculate transaction metrics** including revenue, total cost, profit, profit margin, and margin category.
4. **Summarize performance** with PivotTables for month, region, salesperson, category, and discount.
5. **Build PivotCharts and the dashboard** around key comparisons and trends.
6. **Add slicers and a timeline** so a reviewer can filter the views interactively.
7. **Review insights and recommendations** in the context of the selected filters.

## How to use the workbook

1. Download or clone this repository.
2. Open `Retail_Sales_Analysis.xlsx` in Microsoft Excel 365 for the best compatibility with the listed formulas and interactive dashboard controls.
3. Open the `Dashboard` sheet to review the main view.
4. Use the available region, category, and salesperson slicers and date timeline to filter dashboard summaries. Clear filters to return to the overall view.
5. Review the analysis sheets and PivotTables for supporting detail.
6. If changing source data, refresh the PivotTables and PivotCharts. Confirm that formulas, validation checks, and dashboard connections still reflect the updated table.

> **Workbook file placeholder:** Ensure the workbook is included at the repository root with the name `Retail_Sales_Analysis.xlsx`, or update the filename in these instructions to its actual location and name.

## Repository contents

```text
.
├── README.md
├── Retail_Sales_Analysis.xlsx   # Excel analysis workbook
└── Dashboard_Screenshot.png     # Dashboard image used above
```

## Limitations

- The dataset is synthetic and limited to 500 order records over the stated date range.
- Findings describe this sample and should not be treated as forecasts or evidence of causal effects.
- No product-level performance table or verified monthly values were supplied for this README, so product rankings, monthly totals, and growth rates are intentionally omitted.
- This README reports only the provided totals and group-level results; it does not add unverified average revenue or overall profit margin figures.

## Conclusion

This project demonstrates an Excel workflow from synthetic transaction data through validation, formula-based calculations, PivotTable analysis, and an interactive dashboard. It compares sales volume and profitability across key business dimensions and highlights where further investigation could support better discounting, category, regional, and sales practices.
