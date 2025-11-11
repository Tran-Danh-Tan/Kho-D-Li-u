
--Customer
select Customer_ID
, Age
, Gender
, Income_Level
, Marital_Status
, Education_Level
, Occupation
, Location
into [dbo].[EcommerceStageCustomers]
from [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]; 
GO

--Device
SELECT 
    ROW_NUMBER() OVER (ORDER BY Device_Used_for_Shopping) AS Device_ID,
    Device_Used_for_Shopping
INTO [dbo].[EcommerceStageDevices]
FROM (
    SELECT DISTINCT Device_Used_for_Shopping
    FROM [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]
) AS distinct_devices;
GO

--PurchaseChannel
SELECT 
    ROW_NUMBER() OVER (ORDER BY Purchase_Channel) AS Purchase_Channel_ID,
    Purchase_Channel
INTO [dbo].[EcommerceStagePurchases]
FROM (
    SELECT DISTINCT Purchase_Channel
    FROM [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]
) AS distinct_channels;

GO


--Location
SELECT 
    ROW_NUMBER() OVER (ORDER BY Location) AS Location_ID,
    Location
INTO [dbo].[EcommerceStageLocations]
FROM (
    SELECT DISTINCT Location
    FROM [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]
) AS distinct_locations;

GO

--ProductCategory
SELECT 
    ROW_NUMBER() OVER (ORDER BY Purchase_Category) AS Purchase_Category_ID,
    Purchase_Category
INTO [dbo].[EcommerceStagePurchaseCategories]
FROM (
    SELECT DISTINCT Purchase_Category
    FROM [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]
) AS distinct_categories;
 
GO

--PaymentMethod 
SELECT 
    ROW_NUMBER() OVER (ORDER BY Payment_Method) AS Payment_Method_ID,
    Payment_Method
INTO [dbo].[EcommerceStagePurchasePaymentMethods]
FROM (
    SELECT DISTINCT Payment_Method
    FROM [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]
) AS distinct_payment_methods;
 
GO




--ShippingPreference
SELECT 
    ROW_NUMBER() OVER (ORDER BY Shipping_Preference) AS Shipping_Preference_ID,
    Shipping_Preference
INTO [dbo].[EcommerceStagePurchaseShippingPreferences]
FROM (
    SELECT DISTINCT Shipping_Preference
    FROM [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]
) AS distinct_shipping_preferences;

GO

--Time
select min(Time_of_Purchase) As StartOrderDate
, max(Time_of_Purchase) As EndOrderDate
from [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data]; 
GO
select *
into [dbo].[EcommerceStageTime]
from [Temp].[dbo].[TimeDimension]
where year between 2023 and 2025; 
GO


--Fact CustomerPurchase
SELECT 
    c.Customer_ID,
	Device_Used_for_Shopping,
	p.Purchase_Channel,
    l.Location_ID,
	Purchase_Category,
	Payment_Method,
	Shipping_Preference,
    p.Purchase_Amount,
    p.Frequency_of_Purchase,
    p.Product_Rating,
	Time_of_Purchase
into [dbo].[EcommerceStageCustomerPurchase]
FROM [DATA_ECOMMERCE].dbo.[Ecommerce_Consumer_Behavior_Analysis_Data] p
JOIN [EcommerceDWStage].dbo.[EcommerceStageCustomers] c ON p.Customer_ID = c.Customer_ID
JOIN [EcommerceDWStage].dbo.[EcommerceStageLocations] l ON c.Location = l.Location;

GO
GO



--PromotionEffectiveness
SELECT 
    Customer_ID,
	Purchase_Category,
    Device_Used_for_Shopping,
    bm.Discount_Used,
    bm.Discount_Sensitivity,
    bm.Engagement_with_Ads,
    bm.Purchase_Intent,
    bm.Customer_Loyalty_Program_Member
into [dbo].[EcommerceStagePromotionEffectiveness]
FROM [DATA_ECOMMERCE].[dbo].[Ecommerce_Consumer_Behavior_Analysis_Data] bm
GO

--ProductSatisfaction
SELECT 
    p.Customer_ID,
    p.Time_of_Purchase,
    p.Purchase_Category,
    p.Product_Rating,
    p.Return_Rate,
    p.Brand_Loyalty,
    p.Customer_Satisfaction
into [dbo].[EcommerceStageProductSatisfaction]
FROM [DATA_ECOMMERCE].dbo.[Ecommerce_Consumer_Behavior_Analysis_Data] p
GO
/*
-- Xóa bảng Customer
DROP TABLE IF EXISTS [dbo].[EcommerceStageCustomers];
GO

-- Xóa bảng Device
DROP TABLE IF EXISTS [dbo].[EcommerceStageDevices];
GO

-- Xóa bảng Purchase Channel
DROP TABLE IF EXISTS [dbo].[EcommerceStagePurchases];
GO

-- Xóa bảng Location
DROP TABLE IF EXISTS [dbo].[EcommerceStageLocations];
GO

-- Xóa bảng Purchase Category
DROP TABLE IF EXISTS [dbo].[EcommerceStagePurchaseCategories];
GO

-- Xóa bảng Payment Method
DROP TABLE IF EXISTS [dbo].[EcommerceStagePurchasePaymentMethods];
GO

-- Xóa bảng Shipping Preference
DROP TABLE IF EXISTS [dbo].[EcommerceStagePurchaseShippingPreferences];
GO

-- Xóa bảng Time
DROP TABLE IF EXISTS [dbo].[EcommerceStageTime];
GO

-- Xóa bảng Fact CustomerPurchase
DROP TABLE IF EXISTS [dbo].[EcommerceStageCustomerPurchase];
GO

-- Xóa bảng Promotion Effectiveness
DROP TABLE IF EXISTS [dbo].[EcommerceStagePromotionEffectiveness];
GO

-- Xóa bảng Product Satisfaction
DROP TABLE IF EXISTS [dbo].[EcommerceStageProductSatisfaction];
GO
*/
