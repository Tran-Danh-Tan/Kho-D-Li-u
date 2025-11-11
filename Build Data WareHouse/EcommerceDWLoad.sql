INSERT INTO DW_Ecommerce.dbo.DimCustomer (
    Customer_ID, Age, Gender, Income_Level, Marital_Status,
    Education_Level, Occupation, Location_Name
)
SELECT 
    c.Customer_ID, c.Age, c.Gender, c.Income_Level, c.Marital_Status,
    c.Education_Level, c.Occupation, l.Location
FROM EcommerceDWStage.dbo.[EcommerceStageCustomers] c
JOIN EcommerceDWStage.dbo.[EcommerceStageLocations] l ON c.Location = l.Location; 
GO

INSERT INTO DW_Ecommerce.dbo.DimDevice (Device_Id, Device_Name)
SELECT DISTINCT Device_ID,d.Device_Used_for_Shopping
FROM EcommerceDWStage.dbo.[EcommerceStageDevices] d; 
GO

INSERT INTO DW_Ecommerce.dbo.DimPurchaseChannel (Purchase_Channel_Id, Channel_Name)
SELECT DISTINCT Purchase_Channel_ID,Purchase_Channel
FROM EcommerceDWStage.dbo.[EcommerceStagePurchases]; 
GO


INSERT INTO DW_Ecommerce.dbo.DimLocation (Location_Id,Location_Name)
SELECT DISTINCT Location_ID, Location
FROM EcommerceDWStage.dbo.[EcommerceStageLocations]; 
GO


INSERT INTO DW_Ecommerce.dbo.DimProductCategory (Product_Category_Id, Category_Name)
SELECT DISTINCT Purchase_Category_ID, Purchase_Category
FROM EcommerceDWStage.dbo.[EcommerceStagePurchaseCategories]; 
GO


INSERT INTO DW_Ecommerce.dbo.DimPaymentMethod (Payment_Method_Id, Method_Name)
SELECT DISTINCT Payment_Method_ID, Payment_Method
FROM EcommerceDWStage.dbo.[EcommerceStagePurchasePaymentMethods]; 
GO


INSERT INTO DW_Ecommerce.dbo.DimShippingPreference (Shipping_Preference_Id,Preference_Name)
SELECT DISTINCT Shipping_Preference_ID, Shipping_Preference
FROM EcommerceDWStage.dbo.[EcommerceStagePurchaseShippingPreferences]; 
GO

--Load bảng DimDate
insert into DW_Ecommerce.dbo.DimTime
(Time_Key, Date, DayOfWeek, DayName, DayOfMonth, DayOfYear,
WeekOfYear, MonthName, MonthOfYear, Quarter, QuarterName, Year, IsWeekday)
select
date_key, full_date, day_of_week, day_name, day_num_in_month,
day_num_overall, week_num_in_year, month_name, month, quarter,
case when quarter >= 1 and quarter <= 3 then 'First'
when quarter >= 4 and quarter <= 6 then 'Second'
when quarter >= 7 and quarter <= 9 then 'Third'
when quarter >= 10 and quarter <= 12 then 'Fourth'
end,
year, weekday_flag
from EcommerceDWStage.dbo.[EcommerceStageTime];
GO

INSERT INTO DW_Ecommerce.dbo.FactCustomerPurchase (
    Customer_Key, Device_Key, Purchase_Channel_Key,
    Location_Key, Product_Category_Key, Payment_Method_Key,
    Shipping_Preference_Key, Purchase_Amount, Frequency_of_Purchase,
    Product_Rating, Time_of_Purchase
)
SELECT 
    c.Customer_Key,
    dc.Device_Key,
    ch.Purchase_Channel_Key,
    l.Location_Key,
    cat.Product_Category_Key,
    pm.Payment_Method_Key,
    sh.Shipping_Preference_Key,
    p.Purchase_Amount,
    p.Frequency_of_Purchase,
    p.Product_Rating,
	DAY(p.Time_of_Purchase) + MONTH(p.Time_of_Purchase) * 100 + YEAR(p.Time_of_Purchase) * 10000
FROM EcommerceDWStage.dbo.[EcommerceStageCustomerPurchase] p
JOIN DW_Ecommerce.dbo.DimCustomer c ON c.Customer_ID = p.Customer_ID
JOIN DW_Ecommerce.dbo.DimTime t ON t.Time_Key = DAY(p.Time_of_Purchase) + MONTH(p.Time_of_Purchase) * 100 + YEAR(p.Time_of_Purchase) * 10000
JOIN DW_Ecommerce.dbo.DimDevice dc ON dc.Device_Name = p.Device_Used_for_Shopping
JOIN DW_Ecommerce.dbo.DimLocation l ON l.Location_Id = p.Location_ID
JOIN DW_Ecommerce.dbo.DimPurchaseChannel ch ON ch.Channel_Name = p.Purchase_Channel
JOIN DW_Ecommerce.dbo.DimProductCategory cat ON cat.Category_Name = p.Purchase_Category
JOIN DW_Ecommerce.dbo.DimShippingPreference sh ON sh.Preference_Name = p.Shipping_Preference
JOIN DW_Ecommerce.dbo.DimPaymentMethod pm ON pm.Method_Name = p.Payment_Method;
GO



INSERT INTO DW_Ecommerce.dbo.FactProductSatisfaction (
    Customer_Key, Time_Key, Product_Category_Key,
    Product_Rating, Return_Rate, Brand_Loyalty, Customer_Satisfaction
)
SELECT 
    dc.Customer_Key,
	DAY(p.Time_of_Purchase) + MONTH(p.Time_of_Purchase) * 100 + YEAR(p.Time_of_Purchase) * 10000 ,
    dcat.Product_Category_Key,
    p.Product_Rating,
    p.Return_Rate,
    p.Brand_Loyalty,
    p.Customer_Satisfaction
FROM EcommerceDWStage.dbo.EcommerceStageProductSatisfaction p
JOIN DW_Ecommerce.dbo.DimCustomer dc ON dc.Customer_ID = p.Customer_ID
JOIN DW_Ecommerce.dbo.DimProductCategory dcat ON dcat.Category_Name = p.Purchase_Category

GO


INSERT INTO DW_ECOMMERCE.dbo.FactPromotionEffectiveness (
    Customer_Key, Device_Key, Product_Category_Key,
    Discount_Used, Discount_Sensitivity, Engagement_with_Ads, Purchase_Intent,
    Customer_Loyalty_Program_Member
)
SELECT 
    dc.Customer_Key,
    dd.Device_Key,
    dcat.Product_Category_Key,
    pe.Discount_Used,
    pe.Discount_Sensitivity,
    pe.Engagement_with_Ads,
    pe.Purchase_Intent,
    pe.Customer_Loyalty_Program_Member
FROM EcommerceDWStage.dbo.EcommerceStagePromotionEffectiveness pe
JOIN DW_Ecommerce.dbo.DimCustomer dc ON dc.Customer_ID = pe.Customer_ID
JOIN DW_Ecommerce.dbo.DimDevice dd ON dd.Device_Name = pe.Device_Used_for_Shopping
JOIN DW_Ecommerce.dbo.DimProductCategory dcat ON dcat.Category_Name =pe.Purchase_Category;