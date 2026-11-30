# Amazon India – Business Performance Dashboard

**Student:** Anusrita Das  
**Tool Used:** Microsoft Excel  
**Internship Programme:** Sapphire IQ Data Analytics Internship  
**Domain:** Business and Sales Analytics

## 1. Project Overview

This project focuses on analysing Amazon India's business performance through an Excel-based management dashboard.

The dashboard was designed for a non-technical management audience to provide a consolidated overview of sales, profitability, product performance, order status, payment methods, fulfilment channels and geographic performance.

The objective is to transform order-level sales data into meaningful business insights using key performance indicators (KPIs), charts and supporting analysis.

## 2. Dataset

**Dataset:** Amazon Sales Data India

The supplied dataset contains:
- **Records:** 10,000 order records
- **Date range:** January 2024 – August 2026
- **Geographic coverage:** Multiple Indian states

The dataset includes the following fields:

| Field | Description |
|---|---|
| Order ID | Unique order identifier |
| Order Date | Date of the order |
| Product Category | Category of the purchased product |
| Product Name | Name of the product |
| Quantity | Number of units ordered |
| Unit Price | Price per unit |
| Discount Percentage | Discount applied |
| Total Sales | Sales value |
| Profit | Profit generated |
| Payment Method | Method used for payment |
| Fulfilment Method | Order fulfilment channel |
| Order Status | Delivered, shipped, returned or cancelled |
| Shipping City | Customer delivery city |
| Shipping State | Customer delivery state |

The analysis addresses four areas specified in the project brief:

1. Overall sales and profit performance, including monthly trends.
2. Category-wise and product-wise performance.
3. Order status, returns, cancellations and associated rates.
4. Payment methods, fulfilment channels and state-wise performance.

## 3. Data Preparation

The supplied sales data was organised and used as the source for the supporting analysis and dashboard.

**Data checks and preparation:**
- Reviewed the dataset structure and available fields.
- Examined the order date and numerical fields used in the analysis.
- Organised order-level data for sales, profit, quantity and order-status analysis.
- Used the available product, payment, fulfilment and geographic fields to prepare supporting summaries.
- Retained the original dataset separately from the dashboard workbook.

**Derived metrics and analysis fields:**
- Monthly sales and profit summaries were prepared for trend analysis.
- Profit margin, average order value, return rate and cancellation rate were calculated as business performance metrics.
- Product and category summaries were prepared using sales, profit and quantity.
- Order-status summaries were used to examine delivered, shipped, returned and cancelled orders.

**Treatment of cancelled and returned orders:**

Cancelled and returned orders were included in the order-status analysis. Return rate and cancellation rate were calculated using the total number of orders as the denominator.

The dashboard reports the supplied sales and profit values alongside order-status information. It does not present a separate adjusted net-sales measure after deducting returned or cancelled order revenue.

## 4. KPI Definitions

The dashboard includes the following key performance indicators.

| KPI | Calculation |
|---|---|
| Total Sales | Sum of Total Sales |
| Total Profit | Sum of Profit |
| Total Orders | Count of unique Order IDs |
| Total Units Sold | Sum of Quantity |
| Average Order Value (AOV) | Total Sales ÷ Total Orders |
| Profit Margin (%) | Total Profit ÷ Total Sales × 100 |
| Return Rate (%) | Returned Orders ÷ Total Orders × 100 |
| Cancellation Rate (%) | Cancelled Orders ÷ Total Orders × 100 |
| Delivered Orders | Count of orders with Delivered status |
| Cancelled Orders | Count of orders with Cancelled status |

**Illustrative Excel formula logic:**

```excel
Total Sales = SUM(Total_Sales_Range)

Total Profit = SUM(Profit_Range)

Total Orders = COUNTA(Order_ID_Range)

Total Units Sold = SUM(Quantity_Range)

Average Order Value = Total Sales / Total Orders

Profit Margin = (Total Profit / Total Sales) * 100

Return Rate = (Returned Orders / Total Orders) * 100

Cancellation Rate = (Cancelled Orders / Total Orders) * 100
```

These expressions explain the calculation logic behind the reported KPIs. They are not intended to represent exact cell references or to claim that every dashboard KPI card is linked to a live formula.

## 5. Dashboard Preview

![Amazon India Business Performance Dashboard](screenshots/Amazon%20India%20Dashboard%20Image.png)

The dashboard consolidates the main business performance indicators and visualisations into one management view.

**Dashboard PDF:** [View the dashboard PDF](screenshots/Amazon%20India%20Dashboard.pdf)

## 6. Key Findings

The completed analysis produced the following findings:

1. **Overall business performance:** Total sales amounted to approximately ₹15.58 crore, while total profit was approximately ₹3.32 crore. Across 10,000 orders and 24,926 units sold, the overall profit margin was approximately 21.29%.

2. **Category performance:** Electronics & Mobiles was the leading category, generating approximately ₹12.36 crore in sales and contributing around 79.3% of total sales. This indicates a substantial concentration of revenue in one category.

3. **Product performance:** Laptop Backpack was the highest-selling product by revenue, generating approximately ₹2.65 crore. Power Bank 20000mAh and 5G Smartphone were the next two leading products.

4. **Order outcomes:** Of the 10,000 orders, 8,147 were delivered, 868 were shipped, 485 were returned and 500 were cancelled. The return rate was 4.85%, and the cancellation rate was 5.00%.

5. **Payment, fulfilment and geographic performance:** UPI generated approximately ₹7.85 crore in sales. Amazon (FBA) generated approximately ₹10.75 crore in sales and contributed the highest profit among the analysed fulfilment methods. Maharashtra led state-wise sales at approximately ₹2.96 crore.

## 7. Recommendations

Based on the findings, the following business actions could be considered:

1. **Diversify category performance:** Electronics & Mobiles contributes approximately 79.3% of total sales. Management could explore opportunities to strengthen other categories and reduce dependence on a single category.

2. **Improve order outcomes:** Returned and cancelled orders together account for 9.85% of total orders. Investigating the reasons behind these outcomes could help improve order fulfilment, product information and customer experience.

3. **Optimise products, channels and markets:** Monitor inventory and demand for leading products, evaluate payment and fulfilment channel profitability, and examine opportunities for growth in high-performing markets such as Maharashtra, Karnataka and Delhi.

## 8. How to Use the Dashboard

The Excel workbook contains the main dashboard and supporting analysis worksheets.

**Main dashboard visualisations:**

| Visualisation | Purpose |
|---|---|
| Monthly Sales & Profit | Tracks monthly sales and profitability trends |
| Top 10 Products by Sales | Identifies the highest-revenue products |
| Category-wise Sales | Compares sales contributions across product categories |
| Orders by Status | Displays delivered, shipped, returned and cancelled orders |
| Sales by Payment Method | Compares revenue across payment channels |
| Sales by Fulfilment | Examines sales across fulfilment methods |
| Top 10 States by Sales | Highlights leading geographic markets |

**KPI cards:** The dashboard presents Total Sales, Total Profit, Total Orders, Units Sold, Profit Margin, Average Order Value, Return Rate, Cancellation Rate, Delivered Orders and Cancelled Orders.

**Supporting worksheets:** Additional worksheets provide detailed monthly, category, product, order-status, payment, fulfilment and state-wise analysis.

The workbook also contains slicer/filter controls for interactive exploration. Users can apply the available controls to examine the corresponding dashboard data. The displayed KPI cards should be checked against the source data when filters are applied to confirm that they respond as intended.

## 9. Limitations

- Category-wise sales, profit and units sold are available, but a separate category-wise breakdown of returned and cancelled orders is not included in the current dashboard.
- The dashboard does not calculate a separate adjusted net-sales figure after deducting returned and cancelled order revenue.
- The analysis is based on the fields and records available in the supplied dataset.
- The dashboard provides descriptive business analysis and does not establish the causes of returns, cancellations or changes in profitability.
- Interactive filtering is limited to the slicer and filter controls included in the current workbook.

## 10. Conclusion

The Amazon India Business Performance Dashboard demonstrates how Microsoft Excel can be used to organise transactional data, calculate business performance metrics and communicate findings through visual analysis.

The project highlights key revenue and profitability contributors, product performance, order outcomes, payment preferences, fulfilment performance and geographic markets.

By presenting these insights in a consolidated and accessible format, the dashboard supports management in monitoring business performance and identifying areas for further investigation and improvement.
