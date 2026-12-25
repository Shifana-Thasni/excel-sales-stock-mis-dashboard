# Sales & Stock MIS Dashboard (Excel)

An Excel MIS report for an auto parts trading company in the UAE, covering sales, product profit and stock ageing from July 2025 to 15 December 2026.

> **Note:** the data is simulated (sample data built for practice). No real company's data was used.

![Dashboard](dashboard.png)

## Business questions

1. How do revenue and profit move month by month?
2. Which products bring the most profit?
3. How much stock is old (slow-moving), and which products are causing it?

## Data

| Sheet | Rows | Contents |
|---|---|---|
| Sales | 7,509 (raw) | Invoice, date, branch, product, quantity, price, discount, cost |
| Stock | 45 | Stock on hand by batch, with the date each batch was received |
| Products | 22 | Product master: category, unit cost, unit price |
| Purchases | 468 | Purchase orders from suppliers |

## Data cleaning

| Problem found | Count | How it was fixed |
|---|---|---|
| Duplicate invoices (same sale entered twice) | 25 | Found with conditional formatting, removed with Remove Duplicates on Invoice_No |
| Negative quantities (entry errors) | 8 | Rows removed, because the real quantity could not be known |
| Missing unit costs | 10 | Filled from the product master with `XLOOKUP` |

Result: **7,476 clean sales records**.

## Calculated columns

- **Revenue** = Qty × Unit_Price × (1 − Discount)
- **Total_Cost** = Qty × Unit_Cost
- **Profit** = Revenue − Total_Cost
- **Margin** = Profit ÷ Revenue
- **Age_Days** = days since the stock batch was received
- **Age_Bucket** = 0–30, 31–60, 61–90, 90+ days (using `IFS`)
- **Stock_Value** = Qty_On_Hand × Unit_Cost

## Key findings

| KPI | Value |
|---|---|
| Total revenue | AED 3,457,762 |
| Total profit | AED 1,322,255 |
| Profit margin | 38% |
| Stock older than 90 days | 52% of stock value |

1. **Revenue peaks every July–August** (about AED 235–245K a month), around 45% above the slowest months (about AED 165K).
2. **Three products earn about 42% of total profit:** Alternator, Car Battery 70Ah and Tyre 265/65 R17. Low-priced accessories add little profit.
3. **52% of stock value (AED 106.5K) is more than 90 days old.** Tyres make up about 39% of this old stock (AED 41.7K across three sizes).

## Recommendations

- Clear old tyre stock first (promotions or bundles), since tyres age even when unused.
- Review reorder quantities for slow-moving items to free up cash.
- Plan stock of batteries and electrical parts ahead of the July–August peak.

## Note on the monthly chart

December 2026 is left out of the monthly trend because the data ends on 15 December. Including a half month would show a false drop.

## Tools

Microsoft Excel: PivotTables, PivotCharts, XLOOKUP, COUNTIF, IFS, conditional formatting, Remove Duplicates.
