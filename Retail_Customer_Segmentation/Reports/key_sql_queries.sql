-- Country-level aggregation
SELECT Country, COUNT(DISTINCT InvoiceNo) AS Total_Invoices,
       SUM(Quantity) AS Total_Quantity,
       ROUND(SUM(Quantity * UnitPrice), 2) AS Total_Sales
FROM retail_transactions
GROUP BY Country ORDER BY Total_Sales DESC;

-- Customer-level RFM aggregation
WITH reference AS (SELECT date(MAX(InvoiceDate), '+1 day') AS snapshot_date FROM retail_transactions)
SELECT CustomerID,
       CAST(julianday((SELECT snapshot_date FROM reference)) - julianday(date(MAX(InvoiceDate))) AS INTEGER) AS Recency,
       COUNT(DISTINCT InvoiceNo) AS Frequency,
       ROUND(SUM(Quantity * UnitPrice), 2) AS Monetary
FROM retail_transactions GROUP BY CustomerID ORDER BY CustomerID;
