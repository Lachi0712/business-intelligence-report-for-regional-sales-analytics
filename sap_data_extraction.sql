
-- ========================================
-- SQL Scripts for SAP Data Extraction and Business Intelligence
-- Purpose: Extract data for Excel and Power BI reporting
-- Author: Business Intelligence Team
-- Date: September 2025
-- ========================================

-- 1. REGIONAL SALES PERFORMANCE EXTRACT
-- ========================================

-- Extract regional and territory-wise sales data
SELECT 
    r.region_code,
    r.region_name,
    t.territory_code,
    t.territory_name,
    d.depot_id,
    d.depot_name,
    p.product_code,
    p.product_name,
    s.sales_month,
    s.target_sales,
    s.actual_sales,
    s.margin_amount,
    s.margin_percent,
    sr.rep_id,
    sr.rep_name,
    s.customer_count,
    s.created_date,
    s.last_modified_date
FROM 
    sap_sales_data s
    INNER JOIN sap_regions r ON s.region_id = r.region_id
    INNER JOIN sap_territories t ON s.territory_id = t.territory_id
    INNER JOIN sap_depots d ON s.depot_id = d.depot_id
    INNER JOIN sap_products p ON s.product_id = p.product_id
    INNER JOIN sap_sales_reps sr ON s.rep_id = sr.rep_id
WHERE 
    s.sales_month >= DATEADD(MONTH, -12, GETDATE())  -- Last 12 months
    AND s.status = 'ACTIVE'
ORDER BY 
    r.region_name, t.territory_name, s.sales_month DESC;

-- 2. REGIONAL ALLOWANCE REPORT
-- ========================================

-- Extract territory-wise allowance data
SELECT 
    r.region_code,
    r.region_name,
    t.territory_code,
    t.territory_name,
    a.allowance_month,
    a.travel_allowance,
    a.accommodation_allowance,
    a.communication_allowance,
    a.vehicle_allowance,
    a.other_allowance,
    (a.travel_allowance + a.accommodation_allowance + 
     a.communication_allowance + a.vehicle_allowance + 
     a.other_allowance) AS total_allowance,
    a.budget_allocated,
    a.utilization_percent,
    e.employee_id,
    e.employee_name,
    e.designation
FROM 
    sap_allowances a
    INNER JOIN sap_territories t ON a.territory_id = t.territory_id
    INNER JOIN sap_regions r ON t.region_id = r.region_id
    INNER JOIN sap_employees e ON a.employee_id = e.employee_id
WHERE 
    a.allowance_month >= DATEADD(MONTH, -6, GETDATE())  -- Last 6 months
    AND a.status = 'APPROVED'
ORDER BY 
    r.region_name, t.territory_name, a.allowance_month DESC;

-- 3. INVENTORY STATUS EXTRACT
-- ========================================

-- Extract depot-wise inventory data
SELECT 
    r.region_name,
    t.territory_name,
    d.depot_id,
    d.depot_name,
    p.product_code,
    p.product_name,
    p.category,
    i.current_stock,
    i.reorder_level,
    i.max_stock_level,
    i.unit_cost,
    i.stock_value,
    CASE 
        WHEN i.current_stock <= i.reorder_level THEN 'Low'
        WHEN i.current_stock >= (i.max_stock_level * 0.8) THEN 'High'
        ELSE 'Normal'
    END AS stock_status,
    s.supplier_code,
    s.supplier_name,
    i.last_updated,
    i.last_purchase_date,
    i.lead_time_days
FROM 
    sap_inventory i
    INNER JOIN sap_depots d ON i.depot_id = d.depot_id
    INNER JOIN sap_territories t ON d.territory_id = t.territory_id
    INNER JOIN sap_regions r ON t.region_id = r.region_id
    INNER JOIN sap_products p ON i.product_id = p.product_id
    INNER JOIN sap_suppliers s ON i.supplier_id = s.supplier_id
WHERE 
    i.status = 'ACTIVE'
ORDER BY 
    r.region_name, d.depot_name, p.product_name;

-- 4. MONTHLY SALES SUMMARY FOR MANAGEMENT
-- ========================================

-- Aggregated monthly sales summary
SELECT 
    FORMAT(s.sales_month, 'yyyy-MM') AS month_year,
    r.region_name,
    COUNT(DISTINCT d.depot_id) AS depot_count,
    COUNT(DISTINCT sr.rep_id) AS rep_count,
    SUM(s.target_sales) AS total_target,
    SUM(s.actual_sales) AS total_actual,
    ROUND((SUM(s.actual_sales) / NULLIF(SUM(s.target_sales), 0)) * 100, 2) AS achievement_percent,
    SUM(s.margin_amount) AS total_margin,
    ROUND((SUM(s.margin_amount) / NULLIF(SUM(s.actual_sales), 0)) * 100, 2) AS margin_percent,
    SUM(s.customer_count) AS total_customers
FROM 
    sap_sales_data s
    INNER JOIN sap_regions r ON s.region_id = r.region_id
    INNER JOIN sap_depots d ON s.depot_id = d.depot_id
    INNER JOIN sap_sales_reps sr ON s.rep_id = sr.rep_id
WHERE 
    s.sales_month >= DATEADD(MONTH, -12, GETDATE())
    AND s.status = 'ACTIVE'
GROUP BY 
    FORMAT(s.sales_month, 'yyyy-MM'),
    r.region_name
ORDER BY 
    month_year DESC, r.region_name;

-- 5. COMPETITOR DISCOUNT ANALYSIS
-- ========================================

-- Extract competitor scheme data
SELECT 
    r.region_name,
    c.competitor_name,
    cs.scheme_name,
    cs.scheme_month,
    cs.discount_percent,
    cs.duration_days,
    cs.products_covered,
    cs.market_impact,
    cs.our_response,
    cs.response_discount,
    cs.effectiveness_score,
    cs.created_date
FROM 
    sap_competitor_schemes cs
    INNER JOIN sap_competitors c ON cs.competitor_id = c.competitor_id
    INNER JOIN sap_regions r ON cs.region_id = r.region_id
WHERE 
    cs.scheme_month >= DATEADD(MONTH, -6, GETDATE())  -- Last 6 months
    AND cs.status = 'ACTIVE'
ORDER BY 
    r.region_name, cs.scheme_month DESC, cs.discount_percent DESC;

-- 6. DAILY SALES FLASH REPORT
-- ========================================

-- Daily sales data for flash reporting
SELECT 
    CAST(s.transaction_date AS DATE) AS sales_date,
    r.region_name,
    t.territory_name,
    d.depot_name,
    COUNT(*) AS transaction_count,
    SUM(s.sales_amount) AS daily_sales,
    SUM(s.margin_amount) AS daily_margin,
    AVG(s.sales_amount) AS avg_transaction_value
FROM 
    sap_daily_transactions s
    INNER JOIN sap_depots d ON s.depot_id = d.depot_id
    INNER JOIN sap_territories t ON d.territory_id = t.territory_id
    INNER JOIN sap_regions r ON t.region_id = r.region_id
WHERE 
    s.transaction_date >= DATEADD(DAY, -7, GETDATE())  -- Last 7 days
    AND s.status = 'CONFIRMED'
GROUP BY 
    CAST(s.transaction_date AS DATE),
    r.region_name,
    t.territory_name,
    d.depot_name
ORDER BY 
    sales_date DESC, r.region_name;

-- 7. YEAR-TO-DATE PERFORMANCE
-- ========================================

-- YTD performance comparison
WITH YTD_Current AS (
    SELECT 
        r.region_name,
        SUM(s.actual_sales) AS ytd_sales,
        SUM(s.target_sales) AS ytd_target,
        SUM(s.margin_amount) AS ytd_margin
    FROM 
        sap_sales_data s
        INNER JOIN sap_regions r ON s.region_id = r.region_id
    WHERE 
        YEAR(s.sales_month) = YEAR(GETDATE())
        AND s.status = 'ACTIVE'
    GROUP BY 
        r.region_name
),
YTD_Previous AS (
    SELECT 
        r.region_name,
        SUM(s.actual_sales) AS ytd_sales_prev,
        SUM(s.target_sales) AS ytd_target_prev
    FROM 
        sap_sales_data s
        INNER JOIN sap_regions r ON s.region_id = r.region_id
    WHERE 
        YEAR(s.sales_month) = YEAR(GETDATE()) - 1
        AND MONTH(s.sales_month) <= MONTH(GETDATE())
        AND s.status = 'ACTIVE'
    GROUP BY 
        r.region_name
)
SELECT 
    c.region_name,
    c.ytd_sales,
    c.ytd_target,
    ROUND((c.ytd_sales / NULLIF(c.ytd_target, 0)) * 100, 2) AS ytd_achievement,
    c.ytd_margin,
    ROUND((c.ytd_margin / NULLIF(c.ytd_sales, 0)) * 100, 2) AS ytd_margin_percent,
    p.ytd_sales_prev,
    ROUND(((c.ytd_sales - p.ytd_sales_prev) / NULLIF(p.ytd_sales_prev, 0)) * 100, 2) AS yoy_growth
FROM 
    YTD_Current c
    LEFT JOIN YTD_Previous p ON c.region_name = p.region_name
ORDER BY 
    c.ytd_sales DESC;

-- 8. TOP PERFORMERS ANALYSIS
-- ========================================

-- Top performing depots and sales reps
SELECT 
    'DEPOT' AS performance_type,
    r.region_name,
    t.territory_name,
    d.depot_name AS performer_name,
    SUM(s.actual_sales) AS total_sales,
    ROUND((SUM(s.actual_sales) / NULLIF(SUM(s.target_sales), 0)) * 100, 2) AS achievement_percent,
    RANK() OVER (ORDER BY SUM(s.actual_sales) DESC) AS sales_rank
FROM 
    sap_sales_data s
    INNER JOIN sap_depots d ON s.depot_id = d.depot_id
    INNER JOIN sap_territories t ON d.territory_id = t.territory_id
    INNER JOIN sap_regions r ON t.region_id = r.region_id
WHERE 
    s.sales_month >= DATEADD(MONTH, -3, GETDATE())  -- Last 3 months
    AND s.status = 'ACTIVE'
GROUP BY 
    r.region_name, t.territory_name, d.depot_name

UNION ALL

SELECT 
    'SALES_REP' AS performance_type,
    r.region_name,
    t.territory_name,
    sr.rep_name AS performer_name,
    SUM(s.actual_sales) AS total_sales,
    ROUND((SUM(s.actual_sales) / NULLIF(SUM(s.target_sales), 0)) * 100, 2) AS achievement_percent,
    RANK() OVER (ORDER BY SUM(s.actual_sales) DESC) AS sales_rank
FROM 
    sap_sales_data s
    INNER JOIN sap_sales_reps sr ON s.rep_id = sr.rep_id
    INNER JOIN sap_depots d ON s.depot_id = d.depot_id
    INNER JOIN sap_territories t ON d.territory_id = t.territory_id
    INNER JOIN sap_regions r ON t.region_id = r.region_id
WHERE 
    s.sales_month >= DATEADD(MONTH, -3, GETDATE())
    AND s.status = 'ACTIVE'
GROUP BY 
    r.region_name, t.territory_name, sr.rep_name
ORDER BY 
    total_sales DESC;

-- 9. QUARTERLY BUSINESS REVIEW DATA
-- ========================================

-- Quarterly performance summary
SELECT 
    CONCAT('Q', DATEPART(QUARTER, s.sales_month), '-', YEAR(s.sales_month)) AS quarter,
    r.region_name,
    COUNT(DISTINCT t.territory_id) AS territory_count,
    COUNT(DISTINCT d.depot_id) AS depot_count,
    COUNT(DISTINCT p.product_id) AS product_count,
    SUM(s.target_sales) AS quarterly_target,
    SUM(s.actual_sales) AS quarterly_sales,
    SUM(s.margin_amount) AS quarterly_margin,
    ROUND((SUM(s.actual_sales) / NULLIF(SUM(s.target_sales), 0)) * 100, 2) AS achievement_percent,
    ROUND((SUM(s.margin_amount) / NULLIF(SUM(s.actual_sales), 0)) * 100, 2) AS margin_percent
FROM 
    sap_sales_data s
    INNER JOIN sap_regions r ON s.region_id = r.region_id
    INNER JOIN sap_territories t ON s.territory_id = t.territory_id
    INNER JOIN sap_depots d ON s.depot_id = d.depot_id
    INNER JOIN sap_products p ON s.product_id = p.product_id
WHERE 
    s.sales_month >= DATEADD(MONTH, -12, GETDATE())
    AND s.status = 'ACTIVE'
GROUP BY 
    DATEPART(QUARTER, s.sales_month),
    YEAR(s.sales_month),
    r.region_name
ORDER BY 
    quarter DESC, r.region_name;

-- 10. DATA VALIDATION AND QUALITY CHECKS
-- ========================================

-- Data quality validation queries
SELECT 
    'SALES_DATA_COMPLETENESS' AS check_type,
    COUNT(*) AS total_records,
    COUNT(CASE WHEN actual_sales IS NULL THEN 1 END) AS missing_sales,
    COUNT(CASE WHEN target_sales IS NULL THEN 1 END) AS missing_targets,
    COUNT(CASE WHEN margin_amount IS NULL THEN 1 END) AS missing_margins
FROM 
    sap_sales_data
WHERE 
    sales_month >= DATEADD(MONTH, -1, GETDATE())

UNION ALL

SELECT 
    'ALLOWANCE_DATA_COMPLETENESS' AS check_type,
    COUNT(*) AS total_records,
    COUNT(CASE WHEN total_allowance IS NULL THEN 1 END) AS missing_allowances,
    COUNT(CASE WHEN budget_allocated IS NULL THEN 1 END) AS missing_budgets,
    0 AS missing_margins
FROM 
    sap_allowances
WHERE 
    allowance_month >= DATEADD(MONTH, -1, GETDATE())

UNION ALL

SELECT 
    'INVENTORY_DATA_COMPLETENESS' AS check_type,
    COUNT(*) AS total_records,
    COUNT(CASE WHEN current_stock IS NULL THEN 1 END) AS missing_stock,
    COUNT(CASE WHEN unit_cost IS NULL THEN 1 END) AS missing_costs,
    COUNT(CASE WHEN stock_value IS NULL THEN 1 END) AS missing_values
FROM 
    sap_inventory;

-- ========================================
-- END OF SQL SCRIPTS
-- ========================================
