USE MyPOS;
GO

IF COL_LENGTH('dbo.Sales', 'InvoiceNo') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD InvoiceNo NVARCHAR(30) NULL;
END
GO

IF COL_LENGTH('dbo.Sales', 'GrossAmount') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD GrossAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_GrossAmount DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Sales', 'DiscountText') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD DiscountText NVARCHAR(50) NULL;
END
GO

IF COL_LENGTH('dbo.Sales', 'DiscountAmount') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD DiscountAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_DiscountAmount DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Sales', 'NetAmount') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD NetAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_NetAmount DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Sales', 'PaymentType') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD PaymentType NVARCHAR(30) NULL;
END
GO

IF COL_LENGTH('dbo.Sales', 'CashReceived') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD CashReceived DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_CashReceived DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Sales', 'ChangeAmount') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD ChangeAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_ChangeAmount DEFAULT (0);
END
GO

UPDATE dbo.Sales
SET GrossAmount = CASE WHEN GrossAmount = 0 THEN TotalAmount ELSE GrossAmount END,
    NetAmount = CASE WHEN NetAmount = 0 THEN TotalAmount ELSE NetAmount END,
    CashReceived = CASE WHEN CashReceived = 0 THEN TotalAmount ELSE CashReceived END,
    PaymentType = ISNULL(PaymentType, N'เงินสด')
WHERE TotalAmount IS NOT NULL;
GO
