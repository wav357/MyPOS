USE MyPOS;
GO

IF OBJECT_ID(N'dbo.Customers', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Customers
    (
        CustomerId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Customers PRIMARY KEY,
        CustomerCode NVARCHAR(30) NOT NULL CONSTRAINT UQ_Customers_CustomerCode UNIQUE,
        CustomerName NVARCHAR(150) NOT NULL,
        Phone NVARCHAR(50) NULL,
        Email NVARCHAR(100) NULL,
        Address NVARCHAR(255) NULL,
        TaxId NVARCHAR(30) NULL,
        PriceLevel NVARCHAR(20) NOT NULL CONSTRAINT DF_Customers_PriceLevel DEFAULT (N'Retail'),
        DiscountType NVARCHAR(10) NOT NULL CONSTRAINT DF_Customers_DiscountType DEFAULT (N'None'),
        DiscountValue DECIMAL(18,2) NOT NULL CONSTRAINT DF_Customers_DiscountValue DEFAULT (0),
        CreditDays INT NOT NULL CONSTRAINT DF_Customers_CreditDays DEFAULT (0),
        CreditLimit DECIMAL(18,2) NOT NULL CONSTRAINT DF_Customers_CreditLimit DEFAULT (0),
        PointsBalance INT NOT NULL CONSTRAINT DF_Customers_PointsBalance DEFAULT (0),
        IsActive BIT NOT NULL CONSTRAINT DF_Customers_IsActive DEFAULT (1),
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_Customers_CreatedAt DEFAULT (GETDATE()),
        UpdatedAt DATETIME NULL,
        CONSTRAINT CK_Customers_PriceLevel CHECK (PriceLevel IN (N'Retail', N'Wholesale', N'Special')),
        CONSTRAINT CK_Customers_DiscountType CHECK (DiscountType IN (N'None', N'Amount', N'Percent'))
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Customers_Phone' AND object_id = OBJECT_ID(N'dbo.Customers'))
BEGIN
    CREATE INDEX IX_Customers_Phone ON dbo.Customers(Phone);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Customers_CustomerName' AND object_id = OBJECT_ID(N'dbo.Customers'))
BEGIN
    CREATE INDEX IX_Customers_CustomerName ON dbo.Customers(CustomerName);
END
GO

IF COL_LENGTH('dbo.Sales', 'CustomerId') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD CustomerId INT NULL;
END
GO

IF COL_LENGTH('dbo.Sales', 'CustomerCode') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD CustomerCode NVARCHAR(30) NULL;
END
GO

IF COL_LENGTH('dbo.Sales', 'CustomerName') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD CustomerName NVARCHAR(150) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = N'FK_Sales_Customers')
BEGIN
    ALTER TABLE dbo.Sales ADD CONSTRAINT FK_Sales_Customers FOREIGN KEY (CustomerId) REFERENCES dbo.Customers(CustomerId);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Sales_CustomerId' AND object_id = OBJECT_ID(N'dbo.Sales'))
BEGIN
    CREATE INDEX IX_Sales_CustomerId ON dbo.Sales(CustomerId);
END
GO

IF OBJECT_ID(N'dbo.CustomerPointTransactions', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CustomerPointTransactions
    (
        PointTransactionId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_CustomerPointTransactions PRIMARY KEY,
        CustomerId INT NOT NULL,
        SaleId INT NULL,
        TransactionDate DATETIME NOT NULL CONSTRAINT DF_CustomerPointTransactions_TransactionDate DEFAULT (GETDATE()),
        TransactionType NVARCHAR(20) NOT NULL,
        Points INT NOT NULL,
        BalanceAfter INT NOT NULL,
        Remark NVARCHAR(255) NULL,
        CreatedBy NVARCHAR(50) NULL,
        CONSTRAINT FK_CustomerPointTransactions_Customers FOREIGN KEY (CustomerId) REFERENCES dbo.Customers(CustomerId),
        CONSTRAINT FK_CustomerPointTransactions_Sales FOREIGN KEY (SaleId) REFERENCES dbo.Sales(SaleId),
        CONSTRAINT CK_CustomerPointTransactions_Type CHECK (TransactionType IN (N'Earn', N'Redeem', N'Adjust'))
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_CustomerPointTransactions_CustomerId' AND object_id = OBJECT_ID(N'dbo.CustomerPointTransactions'))
BEGIN
    CREATE INDEX IX_CustomerPointTransactions_CustomerId ON dbo.CustomerPointTransactions(CustomerId);
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.Customers WHERE CustomerCode = N'C0000')
BEGIN
    INSERT INTO dbo.Customers(CustomerCode, CustomerName, Phone, PriceLevel, DiscountType, DiscountValue, CreditDays, CreditLimit)
    VALUES(N'C0000', N'ลูกค้าทั่วไป', N'0000', N'Retail', N'None', 0, 0, 0);
END
GO
