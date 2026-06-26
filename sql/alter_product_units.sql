USE MyPOS;
GO

IF COL_LENGTH('dbo.Products', 'BaseUnitName') IS NULL
BEGIN
    ALTER TABLE dbo.Products ADD BaseUnitName NVARCHAR(30) NOT NULL CONSTRAINT DF_Products_BaseUnitName DEFAULT (N'ชิ้น');
END
GO

IF OBJECT_ID(N'dbo.ProductUnits', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ProductUnits
    (
        ProductUnitId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_ProductUnits PRIMARY KEY,
        ProductId INT NOT NULL,
        UnitName NVARCHAR(30) NOT NULL,
        Barcode NVARCHAR(50) NULL,
        BaseQty INT NOT NULL CONSTRAINT DF_ProductUnits_BaseQty DEFAULT (1),
        PurchasePrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_ProductUnits_PurchasePrice DEFAULT (0),
        SalePrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_ProductUnits_SalePrice DEFAULT (0),
        IsBaseUnit BIT NOT NULL CONSTRAINT DF_ProductUnits_IsBaseUnit DEFAULT (0),
        IsPurchaseDefault BIT NOT NULL CONSTRAINT DF_ProductUnits_IsPurchaseDefault DEFAULT (0),
        IsSaleDefault BIT NOT NULL CONSTRAINT DF_ProductUnits_IsSaleDefault DEFAULT (0),
        IsActive BIT NOT NULL CONSTRAINT DF_ProductUnits_IsActive DEFAULT (1),
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_ProductUnits_CreatedAt DEFAULT (GETDATE()),
        CONSTRAINT FK_ProductUnits_Products FOREIGN KEY (ProductId) REFERENCES dbo.Products(ProductId),
        CONSTRAINT CK_ProductUnits_BaseQty CHECK (BaseQty > 0)
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_ProductUnits_ProductId' AND object_id = OBJECT_ID(N'dbo.ProductUnits'))
    CREATE INDEX IX_ProductUnits_ProductId ON dbo.ProductUnits(ProductId);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_ProductUnits_Barcode' AND object_id = OBJECT_ID(N'dbo.ProductUnits'))
    CREATE INDEX IX_ProductUnits_Barcode ON dbo.ProductUnits(Barcode);
GO

INSERT INTO dbo.ProductUnits(ProductId, UnitName, Barcode, BaseQty, PurchasePrice, SalePrice, IsBaseUnit, IsPurchaseDefault, IsSaleDefault)
SELECT p.ProductId, ISNULL(NULLIF(p.BaseUnitName, N''), N'ชิ้น'), p.Barcode, 1, p.CostPrice, p.RetailPrice, 1, 1, 1
FROM dbo.Products p
WHERE NOT EXISTS
(
    SELECT 1
    FROM dbo.ProductUnits u
    WHERE u.ProductId = p.ProductId
      AND u.IsBaseUnit = 1
);
GO
