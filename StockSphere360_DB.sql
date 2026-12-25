CREATE DATABASE StockSphere360_DB;
GO

USE StockSphere360_DB;
GO



USE StockSphere360_DB;
GO

SELECT
    TABLE_SCHEMA,
    TABLE_NAME
FROM INFORMATION_SCHEMA.TABLES
WHERE TABLE_TYPE = 'BASE TABLE'
ORDER BY TABLE_NAME;



USE StockSphere360_DB;
GO

EXEC sp_MSforeachtable
'SELECT ''?'' AS TableName, COUNT(*) AS TotalRecords FROM ?';


select * from products;


select * from inventory;

select * from sales;


select * from stores;


select * from data_dictionary;

select * from calendar;


 =============================================   Products Data Validation ======================


 select * from products;


 SELECT
    COUNT(*) AS Total_Products,
    COUNT(Product_Name) AS Non_Null_Product_Names,
    SUM(CASE
        WHEN Product_Name IS NULL
             OR LTRIM(RTRIM(Product_Name)) = ''
        THEN 1
        ELSE 0
    END) AS Missing_Product_Names
FROM Products;

SELECT
    COUNT(*) AS Total_Products,
    COUNT(Product_Category) AS Non_Null_Categories,
    SUM(CASE
        WHEN Product_Category IS NULL
             OR LTRIM(RTRIM(Product_Category)) = ''
        THEN 1
        ELSE 0
    END) AS Missing_Categories
FROM Products;


select product_Category,sum(product_cost) as Total_Cost,sum(product_Price) as 
Total_Price from products  group by Product_Category order by Total_Price desc;




select sum(product_cost) as total_cost, sum(product_price) as total_price from products


SELECT
    Product_ID,
    Product_Name,
    Product_Cost,
    Product_Price
FROM Products
WHERE Product_Price <= Product_Cost;



SELECT
    COUNT(*) AS Total_Products,
    SUM(CASE WHEN Product_Cost IS NULL THEN 1 ELSE 0 END) AS Missing_Cost,
    SUM(CASE WHEN Product_Price IS NULL THEN 1 ELSE 0 END) AS Missing_Price
FROM Products;




============================================== Sales Data Validation ======================================


  select * from sales ;

SELECT
    COUNT(CASE
        WHEN Sale_ID IS NULL THEN 1
    END) AS Sales_Null_Count
FROM Sales;  

SELECT
    COUNT(CASE
        WHEN Product_ID IS NULL THEN 1
    END) AS product_ID_null_Count
FROM Sales;


SELECT
    Product_ID,
    COUNT(*) AS Occurrence_Count
FROM Sales
GROUP BY Product_ID
HAVING COUNT(*) > 1
ORDER BY Occurrence_Count DESC;




SELECT
    Sale_ID,
    COUNT(*) AS Occurrence_Count
FROM Sales
GROUP BY Sale_ID
HAVING COUNT(*) > 1
ORDER BY Occurrence_Count ;


select sum(units)   as total_units from sales;



SELECT
    COUNT(*) AS Total_Sales,
    COUNT(Units) AS Non_Null_Units,
    SUM(CASE
        WHEN Units IS NULL THEN 1
        ELSE 0
    END) AS Missing_Units
FROM Sales;



SELECT *
FROM Sales
WHERE Units <= 0;



============================================== Inventory  Data Validation ======================================



select * from inventory;

SELECT
    Store_ID,
    Product_ID,
    COUNT(*) AS Occurrence_Count
FROM Inventory
GROUP BY Store_ID, Product_ID
HAVING COUNT(*) > 1
ORDER BY Occurrence_Count DESC;




SELECT
    COUNT(*) AS Total_Records,
    SUM(CASE WHEN Stock_On_Hand IS NULL THEN 1 ELSE 0 END) AS Missing_Stock,
    SUM(CASE WHEN Stock_On_Hand = 0 THEN 1 ELSE 0 END) AS Zero_Stock,
    SUM(CASE WHEN Stock_On_Hand < 0 THEN 1 ELSE 0 END) AS Negative_Stock
FROM Inventory;


select sum(Stock_On_Hand) as Total_Stocks from Inventory


SELECT
    COLUMN_NAME,
    DATA_TYPE
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'Inventory'
  AND COLUMN_NAME = 'Stock_On_Hand';



  SELECT COUNT(*) AS Invalid_Stock_Values
FROM Inventory
WHERE TRY_CONVERT(INT, Stock_On_Hand) IS NULL
  AND Stock_On_Hand IS NOT NULL;


  SELECT
    SUM(TRY_CONVERT(INT, Stock_On_Hand)) AS Total_Stock
FROM Inventory;


SELECT
    Store_ID,
    COUNT(*) AS Occurrence_Count
FROM Stores
GROUP BY Store_ID
HAVING COUNT(*) > 1;





SELECT
    COUNT(*) AS Total_Stores,
    SUM(CASE WHEN Store_ID IS NULL THEN 1 ELSE 0 END) AS Missing_Store_ID,
    SUM(CASE
        WHEN Store_Name IS NULL OR LTRIM(RTRIM(Store_Name)) = ''
        THEN 1 ELSE 0
    END) AS Missing_Store_Name
FROM Stores;





SELECT
    COUNT(*) AS Total_Stores,
    SUM(CASE
        WHEN Store_City IS NULL OR LTRIM(RTRIM(Store_City)) = ''
        THEN 1 ELSE 0
    END) AS Missing_City,
    SUM(CASE
        WHEN Store_Location IS NULL OR LTRIM(RTRIM(Store_Location)) = ''
        THEN 1 ELSE 0
    END) AS Missing_Location
FROM Stores;




SELECT
    COUNT(*) AS Total_Stores,
    SUM(CASE WHEN Store_Open_Date IS NULL THEN 1 ELSE 0 END) AS Missing_Open_Dates,
    MIN(Store_Open_Date) AS Earliest_Open_Date,
    MAX(Store_Open_Date) AS Latest_Open_Date
FROM Stores;






SELECT
    Store_Name,
    COUNT(*) AS Occurrence_Count
FROM Stores
GROUP BY Store_Name
HAVING COUNT(*) > 1;

SELECT COUNT(*) AS Total_Stores
FROM Stores;



SELECT
    COUNT(*) AS Total_Sales,
    SUM(CASE WHEN Date IS NULL THEN 1 ELSE 0 END) AS Missing_Dates
FROM Sales;



SELECT
    COUNT(*) AS Total_Sales,
    SUM(CASE WHEN Store_ID IS NULL THEN 1 ELSE 0 END) AS Missing_Store_ID
FROM Sales;





SELECT
    COUNT(*) AS Total_Sales,
    SUM(CASE WHEN Product_ID IS NULL THEN 1 ELSE 0 END) AS Missing_Product_ID
FROM Sales;



SELECT
    COUNT(*) AS Total_Sales,
    SUM(CASE WHEN Product_ID IS NULL THEN 1 ELSE 0 END) AS Missing_Product_ID
FROM Sales;



SELECT COUNT(*) AS Unmatched_Product_IDs
FROM Sales s
LEFT JOIN Products p
    ON s.Product_ID = p.Product_ID
WHERE p.Product_ID IS NULL;





SELECT COUNT(*) AS Unmatched_Store_IDs
FROM Sales s
LEFT JOIN Stores st
    ON s.Store_ID = st.Store_ID
WHERE st.Store_ID IS NULL;


SELECT COUNT(*) AS Unmatched_Sales_Dates
FROM Sales s
LEFT JOIN Calendar c
    ON CAST(s.Date AS DATE) = CAST(c.Date AS DATE)
WHERE c.Date IS NULL;



SELECT
    COUNT(*) AS Total_Records,
    COUNT(DISTINCT [Date]) AS Unique_Dates,
    SUM(CASE WHEN [Date] IS NULL THEN 1 ELSE 0 END) AS Missing_Dates,
    MIN([Date]) AS Start_Date,
    MAX([Date]) AS End_Date
FROM Calendar;


SELECT COUNT(*) AS Missing_Calendar_Dates
FROM (
    SELECT DATEADD(DAY, n.number, CAST('2022-01-01' AS DATE)) AS Expected_Date
    FROM master.dbo.spt_values n
    WHERE n.type = 'P'
      AND n.number <= DATEDIFF(DAY, '2022-01-01', '2023-09-30')
) d
LEFT JOIN Calendar c
    ON CAST(c.[Date] AS DATE) = d.Expected_Date
WHERE c.[Date] IS NULL;



USE StockSphere360_DB;
GO
use 
SELECT
    table_schema,
    table_name
FROM information_schema.tables
WHERE table_schema = 'public'
  AND table_type = 'BASE TABLE'
ORDER BY table_name;


select * from sales

     ========================== Query 1 – Monthly sales performance =============================


SELECT
    YEAR(s.[Date]) AS Sales_Year,
    MONTH(s.[Date]) AS Sales_Month,

    SUM(s.Units) AS Total_Units_Sold,

    SUM(s.Units * p.Product_Price) AS Sales_Revenue,

    SUM(s.Units * p.Product_Cost) AS Total_Cost,

    SUM(s.Units * (p.Product_Price - p.Product_Cost))
        AS Gross_Profit

FROM Sales s

INNER JOIN Products p
    ON s.Product_ID = p.Product_ID

GROUP BY
    YEAR(s.[Date]),
    MONTH(s.[Date])

ORDER BY
    Sales_Year,
    Sales_Month; 



    =============================== Query 2 – Product category performance ============================= 





    SELECT
    p.Product_Category,

    SUM(s.Units) AS Total_Units_Sold,

    CAST(
        SUM(s.Units * p.Product_Price)
        AS DECIMAL(18,2)
    ) AS Sales_Revenue,

    CAST(
        SUM(s.Units * p.Product_Cost)
        AS DECIMAL(18,2)
    ) AS Total_Cost,

    CAST(
        SUM(s.Units * (p.Product_Price - p.Product_Cost))
        AS DECIMAL(18,2)
    ) AS Gross_Profit,

    CAST(
        SUM(s.Units * (p.Product_Price - p.Product_Cost)) * 100.0
        / NULLIF(SUM(s.Units * p.Product_Price), 0)
        AS DECIMAL(10,2)
    ) AS Profit_Margin_Percentage

FROM Sales s

INNER JOIN Products p
    ON s.Product_ID = p.Product_ID

GROUP BY
    p.Product_Category

ORDER BY
    Sales_Revenue DESC; 





    =================================== Query 3 – Store-wise sales performance===================



    SELECT
    st.Store_ID,
    st.Store_Name,
    st.Store_City,

    SUM(s.Units) AS Total_Units_Sold,

    CAST(
        SUM(s.Units * p.Product_Price)
        AS DECIMAL(18,2)
    ) AS Sales_Revenue,

    CAST(
        SUM(s.Units * (p.Product_Price - p.Product_Cost))
        AS DECIMAL(18,2)
    ) AS Gross_Profit

FROM Sales s

INNER JOIN Products p
    ON s.Product_ID = p.Product_ID

INNER JOIN Stores st
    ON s.Store_ID = st.Store_ID

GROUP BY
    st.Store_ID,
    st.Store_Name,
    st.Store_City

ORDER BY
    Sales_Revenue DESC;



    ================================ Query 4 – Inventory overview=======================




    SELECT
    COUNT(*) AS Total_Inventory_Records,

    COUNT(DISTINCT Store_ID) AS Total_Stores,

    COUNT(DISTINCT Product_ID) AS Total_Products,

    SUM(Stock_On_Hand) AS Total_Stock_Units,

    AVG(CAST(Stock_On_Hand AS DECIMAL(18,2)))
        AS Average_Stock_Per_Record,

    MIN(Stock_On_Hand) AS Minimum_Stock,

    MAX(Stock_On_Hand) AS Maximum_Stock

FROM Inventory;


SELECT
    DATA_TYPE,
    CHARACTER_MAXIMUM_LENGTH
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'Inventory'
  AND COLUMN_NAME = 'Stock_On_Hand';



  SELECT
    Stock_On_Hand
FROM Inventory
WHERE TRY_CONVERT(DECIMAL(18,2), Stock_On_Hand) IS NULL;


SELECT
    COUNT(*) AS Total_Inventory_Records,

    COUNT(DISTINCT Store_ID) AS Total_Stores,

    COUNT(DISTINCT Product_ID) AS Total_Products,

    SUM(TRY_CONVERT(INT, Stock_On_Hand))
        AS Total_Stock_Units,

    AVG(TRY_CONVERT(DECIMAL(18,2), Stock_On_Hand))
        AS Average_Stock_Per_Record,

    MIN(TRY_CONVERT(INT, Stock_On_Hand))
        AS Minimum_Stock,

    MAX(TRY_CONVERT(INT, Stock_On_Hand))
        AS Maximum_Stock

FROM Inventory; 



 ===================================   Query 5 – Identify products with zero stock ====================


 SELECT
    p.Product_ID,
    p.Product_Name,
    p.Product_Category,

    COUNT(i.Store_ID) AS Stores_Carrying_Product,

    SUM(TRY_CONVERT(INT, i.Stock_On_Hand))
        AS Total_Stock_Units,

    COUNT(
        CASE
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0
            THEN 1
        END
    ) AS Zero_Stock_Records

FROM Inventory i

INNER JOIN Products p
    ON i.Product_ID = p.Product_ID

GROUP BY
    p.Product_ID,
    p.Product_Name,
    p.Product_Category

HAVING
    SUM(TRY_CONVERT(INT, i.Stock_On_Hand)) = 0

ORDER BY
    Total_Stock_Units;



    =============================  Query 5 – Store-level zero-stock analysis ===============






    SELECT
    st.Store_ID,
    st.Store_Name,
    p.Product_ID,
    p.Product_Name,
    p.Product_Category,

    TRY_CONVERT(INT, i.Stock_On_Hand) AS Stock_On_Hand

FROM Inventory i

INNER JOIN Stores st
    ON i.Store_ID = st.Store_ID

INNER JOIN Products p
    ON i.Product_ID = p.Product_ID

WHERE TRY_CONVERT(INT, i.Stock_On_Hand) = 0

ORDER BY
    st.Store_Name,
    p.Product_Name;


     ============================= Query 6 – Products with the most store-level stockouts==============





     SELECT
    p.Product_ID,
    p.Product_Name,
    p.Product_Category,

    COUNT(*) AS Zero_Stock_Store_Count

FROM Inventory i

INNER JOIN Products p
    ON i.Product_ID = p.Product_ID

WHERE TRY_CONVERT(INT, i.Stock_On_Hand) = 0

GROUP BY
    p.Product_ID,
    p.Product_Name,
    p.Product_Category

ORDER BY
    Zero_Stock_Store_Count DESC,
    p.Product_Name; 




    =================================================      Query 7 – Category-wise stockout analysis ============================


    SELECT
    p.Product_Category,

    COUNT(*) AS Total_Inventory_Records,

    SUM(
        CASE
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0
            THEN 1
            ELSE 0
        END
    ) AS Zero_Stock_Records,

    CAST(
        SUM(
            CASE
                WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0
                THEN 1.0
                ELSE 0
            END
        ) * 100.0 / COUNT(*)
        AS DECIMAL(10,2)
    ) AS Stockout_Percentage,

    SUM(TRY_CONVERT(INT, i.Stock_On_Hand))
        AS Total_Stock_Units

FROM Inventory i

INNER JOIN Products p
    ON i.Product_ID = p.Product_ID

GROUP BY
    p.Product_Category

ORDER BY
    Stockout_Percentage DESC;

     
     ===================================  continue SQL analysis — Query 8      =============


     SELECT
    st.Store_ID,
    st.Store_Name,
    p.Product_ID,
    p.Product_Name,
    p.Product_Category
FROM Stores st
CROSS JOIN Products p
LEFT JOIN Inventory i
    ON i.Store_ID = st.Store_ID
   AND i.Product_ID = p.Product_ID
WHERE i.Store_ID IS NULL
ORDER BY st.Store_Name, p.Product_Name;







===============================================================    Query 9 — Missing product combinations by store  ================================





WITH Missing_Products AS
(
    SELECT
        st.Store_ID,
        st.Store_Name,
        p.Product_ID
    FROM Stores st
    CROSS JOIN Products p
    LEFT JOIN Inventory i
        ON i.Store_ID = st.Store_ID
       AND i.Product_ID = p.Product_ID
    WHERE i.Store_ID IS NULL
)
SELECT
    Store_ID,
    Store_Name,
    COUNT(*) AS Missing_Product_Count
FROM Missing_Products
GROUP BY Store_ID, Store_Name
ORDER BY Missing_Product_Count DESC, Store_Name; 


       =======================    Query 10 — Historical sales vs current inventory  ===========================================



       SELECT
    st.Store_ID,
    st.Store_Name,
    p.Product_ID,
    p.Product_Name,
    p.Product_Category,
    SUM(s.Units) AS Historical_Units_Sold,
    COALESCE(
        TRY_CONVERT(INT, i.Stock_On_Hand),
        0
    ) AS Current_Stock
FROM Sales s
INNER JOIN Stores st
    ON s.Store_ID = st.Store_ID
INNER JOIN Products p
    ON s.Product_ID = p.Product_ID
LEFT JOIN Inventory i
    ON s.Store_ID = i.Store_ID
   AND s.Product_ID = i.Product_ID
GROUP BY
    st.Store_ID,
    st.Store_Name,
    p.Product_ID,
    p.Product_Name,
    p.Product_Category,
    i.Stock_On_Hand
ORDER BY
    Historical_Units_Sold DESC;



                    =================== Stored Procedure ===================================





                    
CREATE OR ALTER PROCEDURE dbo.usp_StoreProduct_InventorySales
    @StartDate DATE,
    @EndDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    WITH SalesSummary AS
    (
        SELECT
            Store_ID,
            Product_ID,
            SUM(Units) AS Units_Sold
        FROM Sales
        WHERE [Date] >= @StartDate
          AND [Date] < DATEADD(DAY, 1, @EndDate)
        GROUP BY
            Store_ID,
            Product_ID
    )

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,
        p.Product_ID,
        p.Product_Name,
        p.Product_Category,
        i.Stock_On_Hand,
        COALESCE(s.Units_Sold, 0) AS Units_Sold

    FROM Stores st

    CROSS JOIN Products p

    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID
       AND p.Product_ID = i.Product_ID

    LEFT JOIN SalesSummary s
        ON st.Store_ID = s.Store_ID
       AND p.Product_ID = s.Product_ID

    ORDER BY
        st.Store_ID,
        p.Product_ID;
END;




EXEC dbo.usp_StoreProduct_InventorySales
    @StartDate = '2024-01-01',
    @EndDate   = '2024-12-31';






     ===========================   Stored Procedure 2 — Store-wise Inventory Summary   ================================



SELECT
    TABLE_NAME,
    COLUMN_NAME,
    DATA_TYPE
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME IN ('Inventory', 'Products')
  AND COLUMN_NAME IN
      ('Stock_On_Hand', 'Product_Cost', 'Product_Price'); 

      CREATE OR ALTER PROCEDURE dbo.usp_Store_InventorySummary
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,

        COUNT(i.Product_ID) AS Products_Recorded,

        SUM(v.Stock_Quantity) AS Total_Stock_Units,

        SUM(v.Stock_Quantity * p.Product_Cost)
            AS Inventory_Cost_Value,

        SUM(v.Stock_Quantity * p.Product_Price)
            AS Inventory_Retail_Value,

        SUM(CASE
            WHEN v.Stock_Quantity = 0 THEN 1
            ELSE 0
        END) AS Zero_Stock_Products

    FROM Stores st

    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID

    LEFT JOIN Products p
        ON i.Product_ID = p.Product_ID

    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand)
            AS Stock_Quantity
    ) v

    GROUP BY
        st.Store_ID,
        st.Store_Name,
        st.Store_City

    ORDER BY
        Inventory_Cost_Value DESC;
END;





EXEC dbo.usp_Store_InventorySummary; 



=======================================     Stored Procedure 3 — Product-wise Inventory Summary ========================



CREATE OR ALTER PROCEDURE dbo.usp_Product_InventorySummary
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        p.Product_ID,
        p.Product_Name,
        p.Product_Category,

        COUNT(i.Store_ID) AS Stores_Recorded,

        SUM(v.Stock_Quantity) AS Total_Stock_Units,

        SUM(v.Stock_Quantity * p.Product_Cost)
            AS Inventory_Cost_Value,

        SUM(v.Stock_Quantity * p.Product_Price)
            AS Inventory_Retail_Value,

        SUM(CASE
            WHEN v.Stock_Quantity = 0 THEN 1
            ELSE 0
        END) AS Zero_Stock_Stores

    FROM Products p

    LEFT JOIN Inventory i
        ON p.Product_ID = i.Product_ID

    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand)
            AS Stock_Quantity
    ) v

    GROUP BY
        p.Product_ID,
        p.Product_Name,
        p.Product_Category

    ORDER BY
        Inventory_Cost_Value DESC;
END;




EXEC dbo.usp_Product_InventorySummary;



=================================    Stored Procedure 4 — Category-wise Inventory Summary, buddy.  =========================





CREATE OR ALTER PROCEDURE dbo.usp_Category_InventorySummary
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        p.Product_Category,

        COUNT(DISTINCT p.Product_ID)
            AS Products_In_Category,

        COUNT(i.Store_ID)
            AS Inventory_Records,

        COUNT(DISTINCT i.Store_ID)
            AS Stores_Carrying_Category,

        SUM(v.Stock_Quantity)
            AS Total_Stock_Units,

        SUM(v.Stock_Quantity * p.Product_Cost)
            AS Inventory_Cost_Value,

        SUM(v.Stock_Quantity * p.Product_Price)
            AS Inventory_Retail_Value,

        SUM(CASE
            WHEN v.Stock_Quantity = 0 THEN 1
            ELSE 0
        END) AS Zero_Stock_Records

    FROM Products p

    LEFT JOIN Inventory i
        ON p.Product_ID = i.Product_ID

    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand)
            AS Stock_Quantity
    ) v

    GROUP BY
        p.Product_Category

    ORDER BY
        Inventory_Cost_Value DESC;
END;




EXEC dbo.usp_Category_InventorySummary;



 =======================   Stored Procedure 5 — Store-wise Inventory Stockout Analysis. =================



 
CREATE OR ALTER PROCEDURE dbo.usp_Store_StockoutAnalysis
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,

        COUNT(i.Product_ID) AS Products_Recorded,

        SUM(CASE
            WHEN v.Stock_Quantity = 0 THEN 1
            ELSE 0
        END) AS Zero_Stock_Products,

        SUM(CASE
            WHEN v.Stock_Quantity > 0 THEN 1
            ELSE 0
        END) AS Products_In_Stock,

        CAST(
            100.0 * SUM(CASE
                WHEN v.Stock_Quantity = 0 THEN 1
                ELSE 0
            END)
            / NULLIF(COUNT(i.Product_ID), 0)
            AS DECIMAL(10,2)
        ) AS Stockout_Percentage

    FROM Stores st

    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID

    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand)
            AS Stock_Quantity
    ) v

    GROUP BY
        st.Store_ID,
        st.Store_Name,
        st.Store_City

    ORDER BY
        Zero_Stock_Products DESC,
        Stockout_Percentage DESC;
END;





EXEC dbo.usp_Store_StockoutAnalysis;




 =============================     Stored Procedure 6 — Product Replenishment Priority ===============================




 
CREATE OR ALTER PROCEDURE dbo.usp_Product_ReplenishmentPriority
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,
        p.Product_ID,
        p.Product_Name,
        p.Product_Category,

        TRY_CONVERT(INT, i.Stock_On_Hand)
            AS Current_Stock,

        20 AS Minimum_Stock_Threshold,

        CASE
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) IS NULL
                THEN 'Missing Inventory Record'
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0
                THEN 'Out of Stock'
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) < 20
                THEN 'Replenishment Required'
            ELSE 'Stock Available'
        END AS Replenishment_Status,

        CASE
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) IS NULL
                THEN NULL
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) < 20
                THEN 20 - TRY_CONVERT(INT, i.Stock_On_Hand)
            ELSE 0
        END AS Suggested_Replenishment_Units

    FROM Stores st

    CROSS JOIN Products p

    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID
        AND p.Product_ID = i.Product_ID

    ORDER BY
        CASE
            WHEN i.Product_ID IS NULL THEN 1
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0 THEN 2
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) < 20 THEN 3
            ELSE 4
        END,
        Suggested_Replenishment_Units DESC;
END;

EXEC dbo.usp_Product_ReplenishmentPriority;







SELECT
    COUNT(*) AS Total_Rows,

    SUM(CASE
        WHEN Replenishment_Status = 'Out of Stock'
        THEN 1 ELSE 0
    END) AS Out_Of_Stock,

    SUM(CASE
        WHEN Replenishment_Status = 'Replenishment Required'
        THEN 1 ELSE 0
    END) AS Replenishment_Required,

    SUM(CASE
        WHEN Replenishment_Status = 'Missing Inventory Record'
        THEN 1 ELSE 0
    END) AS Missing_Inventory_Records

FROM
(
    SELECT
        CASE
            WHEN i.Product_ID IS NULL
                THEN 'Missing Inventory Record'
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0
                THEN 'Out of Stock'
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) < 20
                THEN 'Replenishment Required'
            ELSE 'Stock Available'
        END AS Replenishment_Status

    FROM Stores st
    CROSS JOIN Products p
    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID
        AND p.Product_ID = i.Product_ID
) AS ReplenishmentSummary;
































































