USE MyPOS;
GO

IF OBJECT_ID(N'dbo.Suppliers', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Suppliers
    (
        SupplierId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Suppliers PRIMARY KEY,
        SupplierCode NVARCHAR(30) NOT NULL CONSTRAINT UQ_Suppliers_SupplierCode UNIQUE,
        SupplierName NVARCHAR(150) NOT NULL,
        ContactName NVARCHAR(100) NULL,
        Phone NVARCHAR(50) NULL,
        Address NVARCHAR(255) NULL,
        IsActive BIT NOT NULL CONSTRAINT DF_Suppliers_IsActive DEFAULT (1),
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_Suppliers_CreatedAt DEFAULT (GETDATE())
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.Suppliers WHERE SupplierCode = N'SUP001')
BEGIN
    INSERT INTO dbo.Suppliers(SupplierCode, SupplierName, ContactName, Phone, Address)
    VALUES (N'SUP001', N'ผู้จำหน่าย A', N'คุณเอ', N'081-000-0001', N'กรุงเทพฯ');
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.Suppliers WHERE SupplierCode = N'SUP002')
BEGIN
    INSERT INTO dbo.Suppliers(SupplierCode, SupplierName, ContactName, Phone, Address)
    VALUES (N'SUP002', N'ผู้จำหน่าย B', N'คุณบี', N'081-000-0002', N'นนทบุรี');
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.Suppliers WHERE SupplierCode = N'SUP003')
BEGIN
    INSERT INTO dbo.Suppliers(SupplierCode, SupplierName, ContactName, Phone, Address)
    VALUES (N'SUP003', N'ผู้จำหน่าย C', N'คุณซี', N'081-000-0003', N'ปทุมธานี');
END
GO

IF COL_LENGTH('dbo.Products', 'WholesalePrice') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD WholesalePrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_WholesalePrice DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Products', 'RetailPrice') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD RetailPrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_RetailPrice DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Products', 'SpecialPrice') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD SpecialPrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_SpecialPrice DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Products', 'CostPrice') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD CostPrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_CostPrice DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Products', 'PromotionQty') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD PromotionQty INT NULL;
END
GO

IF COL_LENGTH('dbo.Products', 'PromotionPrice') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD PromotionPrice DECIMAL(18,2) NULL;
END
GO

IF COL_LENGTH('dbo.Products', 'UseWholesalePrice') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD UseWholesalePrice BIT NOT NULL CONSTRAINT DF_Products_UseWholesalePrice DEFAULT (0);
END
GO

IF COL_LENGTH('dbo.Products', 'WholesaleMinQty') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD WholesaleMinQty INT NULL;
END
GO

IF COL_LENGTH('dbo.Products', 'ImagePath') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD ImagePath NVARCHAR(255) NULL;
END
GO

IF COL_LENGTH('dbo.Products', 'ProductDescription') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD ProductDescription NVARCHAR(500) NULL;
END
GO

IF COL_LENGTH('dbo.Products', 'SupplierName') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD SupplierName NVARCHAR(150) NULL;
END
GO

IF COL_LENGTH('dbo.Products', 'Price') IS NOT NULL
BEGIN
    UPDATE dbo.Products
    SET WholesalePrice = CASE WHEN WholesalePrice = 0 THEN Price ELSE WholesalePrice END,
        RetailPrice = CASE WHEN RetailPrice = 0 THEN Price ELSE RetailPrice END,
        SpecialPrice = CASE WHEN SpecialPrice = 0 THEN Price ELSE SpecialPrice END
    WHERE Price IS NOT NULL;
END
GO

IF COL_LENGTH('dbo.Products', 'Price') IS NOT NULL
   AND NOT EXISTS (
       SELECT 1
       FROM sys.default_constraints dc
       INNER JOIN sys.columns c ON c.default_object_id = dc.object_id
       INNER JOIN sys.objects o ON o.object_id = c.object_id
       WHERE o.name = N'Products'
         AND c.name = N'Price'
   )
BEGIN
    ALTER TABLE dbo.Products ADD CONSTRAINT DF_Products_Price DEFAULT (0) FOR Price;
END
GO
