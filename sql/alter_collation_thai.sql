USE MyPOS;
GO

IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Products_Barcode' AND object_id = OBJECT_ID(N'dbo.Products'))
    DROP INDEX IX_Products_Barcode ON dbo.Products;
IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Products_SupplierName' AND object_id = OBJECT_ID(N'dbo.Products'))
    DROP INDEX IX_Products_SupplierName ON dbo.Products;
IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Suppliers_SupplierName' AND object_id = OBJECT_ID(N'dbo.Suppliers'))
    DROP INDEX IX_Suppliers_SupplierName ON dbo.Suppliers;
IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Customers_Phone' AND object_id = OBJECT_ID(N'dbo.Customers'))
    DROP INDEX IX_Customers_Phone ON dbo.Customers;
IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Customers_CustomerName' AND object_id = OBJECT_ID(N'dbo.Customers'))
    DROP INDEX IX_Customers_CustomerName ON dbo.Customers;
GO

IF EXISTS (SELECT 1 FROM sys.key_constraints WHERE name = N'UQ_Users_UserName')
    ALTER TABLE dbo.Users DROP CONSTRAINT UQ_Users_UserName;
IF EXISTS (SELECT 1 FROM sys.key_constraints WHERE name = N'UQ_Suppliers_SupplierCode')
    ALTER TABLE dbo.Suppliers DROP CONSTRAINT UQ_Suppliers_SupplierCode;
IF EXISTS (SELECT 1 FROM sys.key_constraints WHERE name = N'UQ_Customers_CustomerCode')
    ALTER TABLE dbo.Customers DROP CONSTRAINT UQ_Customers_CustomerCode;
GO

IF EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = N'CK_Customers_PriceLevel')
    ALTER TABLE dbo.Customers DROP CONSTRAINT CK_Customers_PriceLevel;
IF EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = N'CK_Customers_DiscountType')
    ALTER TABLE dbo.Customers DROP CONSTRAINT CK_Customers_DiscountType;
IF EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = N'CK_CustomerPointTransactions_Type')
    ALTER TABLE dbo.CustomerPointTransactions DROP CONSTRAINT CK_CustomerPointTransactions_Type;
GO

USE master;
GO

IF DB_ID(N'MyPOS') IS NOT NULL
BEGIN
    ALTER DATABASE MyPOS SET SINGLE_USER WITH ROLLBACK IMMEDIATE;
    ALTER DATABASE MyPOS COLLATE Thai_CI_AS;
    ALTER DATABASE MyPOS SET MULTI_USER;
END
GO

USE MyPOS;
GO

ALTER TABLE dbo.Users ALTER COLUMN UserName NVARCHAR(50) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Users ALTER COLUMN PasswordHash VARCHAR(64) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Users ALTER COLUMN FullName NVARCHAR(100) COLLATE Thai_CI_AS NOT NULL;

ALTER TABLE dbo.Suppliers ALTER COLUMN SupplierCode NVARCHAR(30) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Suppliers ALTER COLUMN SupplierName NVARCHAR(150) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Suppliers ALTER COLUMN ContactName NVARCHAR(100) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Suppliers ALTER COLUMN Phone NVARCHAR(50) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Suppliers ALTER COLUMN Address NVARCHAR(255) COLLATE Thai_CI_AS NULL;

ALTER TABLE dbo.Customers ALTER COLUMN CustomerCode NVARCHAR(30) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Customers ALTER COLUMN CustomerName NVARCHAR(150) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Customers ALTER COLUMN Phone NVARCHAR(50) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Customers ALTER COLUMN Email NVARCHAR(100) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Customers ALTER COLUMN Address NVARCHAR(255) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Customers ALTER COLUMN TaxId NVARCHAR(30) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Customers ALTER COLUMN PriceLevel NVARCHAR(20) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Customers ALTER COLUMN DiscountType NVARCHAR(10) COLLATE Thai_CI_AS NOT NULL;

ALTER TABLE dbo.Products ALTER COLUMN ProductName NVARCHAR(150) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.Products ALTER COLUMN Barcode NVARCHAR(50) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Products ALTER COLUMN ImagePath NVARCHAR(255) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Products ALTER COLUMN ProductDescription NVARCHAR(500) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Products ALTER COLUMN SupplierName NVARCHAR(150) COLLATE Thai_CI_AS NULL;

ALTER TABLE dbo.Sales ALTER COLUMN InvoiceNo NVARCHAR(30) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Sales ALTER COLUMN CustomerCode NVARCHAR(30) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Sales ALTER COLUMN CustomerName NVARCHAR(150) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Sales ALTER COLUMN DiscountText NVARCHAR(50) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Sales ALTER COLUMN PaymentType NVARCHAR(30) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.Sales ALTER COLUMN CreatedBy NVARCHAR(50) COLLATE Thai_CI_AS NOT NULL;

ALTER TABLE dbo.CustomerPointTransactions ALTER COLUMN TransactionType NVARCHAR(20) COLLATE Thai_CI_AS NOT NULL;
ALTER TABLE dbo.CustomerPointTransactions ALTER COLUMN Remark NVARCHAR(255) COLLATE Thai_CI_AS NULL;
ALTER TABLE dbo.CustomerPointTransactions ALTER COLUMN CreatedBy NVARCHAR(50) COLLATE Thai_CI_AS NULL;
GO

ALTER TABLE dbo.Users ADD CONSTRAINT UQ_Users_UserName UNIQUE(UserName);
ALTER TABLE dbo.Suppliers ADD CONSTRAINT UQ_Suppliers_SupplierCode UNIQUE(SupplierCode);
ALTER TABLE dbo.Customers ADD CONSTRAINT UQ_Customers_CustomerCode UNIQUE(CustomerCode);
GO

ALTER TABLE dbo.Customers ADD CONSTRAINT CK_Customers_PriceLevel CHECK (PriceLevel IN (N'Retail', N'Wholesale', N'Special'));
ALTER TABLE dbo.Customers ADD CONSTRAINT CK_Customers_DiscountType CHECK (DiscountType IN (N'None', N'Amount', N'Percent'));
ALTER TABLE dbo.CustomerPointTransactions ADD CONSTRAINT CK_CustomerPointTransactions_Type CHECK (TransactionType IN (N'Earn', N'Redeem', N'Adjust'));
GO

CREATE INDEX IX_Products_Barcode ON dbo.Products(Barcode);
CREATE INDEX IX_Products_SupplierName ON dbo.Products(SupplierName);
CREATE INDEX IX_Suppliers_SupplierName ON dbo.Suppliers(SupplierName);
CREATE INDEX IX_Customers_Phone ON dbo.Customers(Phone);
CREATE INDEX IX_Customers_CustomerName ON dbo.Customers(CustomerName);
GO
