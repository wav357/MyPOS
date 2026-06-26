USE MyPOS;
GO

IF OBJECT_ID(N'dbo.SupplierPayablePayments', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.SupplierPayablePayments
    (
        PaymentId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SupplierPayablePayments PRIMARY KEY,
        PayableId INT NOT NULL,
        SupplierId INT NOT NULL,
        PaymentDate DATETIME NOT NULL CONSTRAINT DF_SupplierPayablePayments_PaymentDate DEFAULT (GETDATE()),
        PaymentAmount DECIMAL(18,2) NOT NULL,
        PaymentType NVARCHAR(30) NOT NULL,
        Remark NVARCHAR(255) NULL,
        CreatedBy NVARCHAR(50) NULL,
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_SupplierPayablePayments_CreatedAt DEFAULT (GETDATE())
    );
END
GO

IF OBJECT_ID(N'dbo.SupplierPayables', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.SupplierPayables
    (
        PayableId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SupplierPayables PRIMARY KEY,
        SupplierId INT NOT NULL,
        PurchaseReceiptId INT NULL,
        PayableNo NVARCHAR(30) NOT NULL CONSTRAINT UQ_SupplierPayables_PayableNo UNIQUE,
        PayableDate DATETIME NOT NULL CONSTRAINT DF_SupplierPayables_PayableDate DEFAULT (GETDATE()),
        DueDate DATETIME NULL,
        OriginalAmount DECIMAL(18,2) NOT NULL,
        PaidAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_SupplierPayables_PaidAmount DEFAULT (0),
        BalanceAmount DECIMAL(18,2) NOT NULL,
        Status NVARCHAR(20) NOT NULL CONSTRAINT DF_SupplierPayables_Status DEFAULT (N'Open'),
        Remark NVARCHAR(255) NULL,
        CreatedBy NVARCHAR(50) NULL,
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_SupplierPayables_CreatedAt DEFAULT (GETDATE()),
        UpdatedAt DATETIME NULL,
        CONSTRAINT FK_SupplierPayables_Suppliers FOREIGN KEY (SupplierId) REFERENCES dbo.Suppliers(SupplierId),
        CONSTRAINT CK_SupplierPayables_Status CHECK (Status IN (N'Open', N'Partial', N'Paid', N'Void'))
    );
END
GO

IF OBJECT_ID(N'dbo.PurchaseReceiptItems', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.PurchaseReceiptItems
    (
        PurchaseReceiptItemId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_PurchaseReceiptItems PRIMARY KEY,
        PurchaseReceiptId INT NOT NULL,
        ProductId INT NOT NULL,
        Qty INT NOT NULL,
        CostPrice DECIMAL(18,2) NOT NULL,
        LineTotal DECIMAL(18,2) NOT NULL,
        CONSTRAINT FK_PurchaseReceiptItems_Products FOREIGN KEY (ProductId) REFERENCES dbo.Products(ProductId)
    );
END
GO

IF OBJECT_ID(N'dbo.PurchaseReceipts', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.PurchaseReceipts
    (
        PurchaseReceiptId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_PurchaseReceipts PRIMARY KEY,
        ReceiptNo NVARCHAR(30) NOT NULL CONSTRAINT UQ_PurchaseReceipts_ReceiptNo UNIQUE,
        ReceiptDate DATETIME NOT NULL CONSTRAINT DF_PurchaseReceipts_ReceiptDate DEFAULT (GETDATE()),
        SupplierId INT NOT NULL,
        SupplierName NVARCHAR(150) NOT NULL,
        PaymentType NVARCHAR(30) NOT NULL,
        CreditDays INT NOT NULL CONSTRAINT DF_PurchaseReceipts_CreditDays DEFAULT (0),
        DueDate DATETIME NULL,
        GrossAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_PurchaseReceipts_GrossAmount DEFAULT (0),
        DiscountAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_PurchaseReceipts_DiscountAmount DEFAULT (0),
        NetAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_PurchaseReceipts_NetAmount DEFAULT (0),
        PaidAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_PurchaseReceipts_PaidAmount DEFAULT (0),
        Status NVARCHAR(20) NOT NULL CONSTRAINT DF_PurchaseReceipts_Status DEFAULT (N'Completed'),
        Remark NVARCHAR(255) NULL,
        CreatedBy NVARCHAR(50) NULL,
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_PurchaseReceipts_CreatedAt DEFAULT (GETDATE()),
        CONSTRAINT FK_PurchaseReceipts_Suppliers FOREIGN KEY (SupplierId) REFERENCES dbo.Suppliers(SupplierId)
    );
END
GO

IF EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = N'CK_PurchaseReceipts_PaymentType')
BEGIN
    ALTER TABLE dbo.PurchaseReceipts DROP CONSTRAINT CK_PurchaseReceipts_PaymentType;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = N'FK_PurchaseReceiptItems_PurchaseReceipts')
BEGIN
    ALTER TABLE dbo.PurchaseReceiptItems
    ADD CONSTRAINT FK_PurchaseReceiptItems_PurchaseReceipts
        FOREIGN KEY (PurchaseReceiptId) REFERENCES dbo.PurchaseReceipts(PurchaseReceiptId);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = N'FK_SupplierPayables_PurchaseReceipts')
BEGIN
    ALTER TABLE dbo.SupplierPayables
    ADD CONSTRAINT FK_SupplierPayables_PurchaseReceipts
        FOREIGN KEY (PurchaseReceiptId) REFERENCES dbo.PurchaseReceipts(PurchaseReceiptId);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = N'FK_SupplierPayablePayments_Payables')
BEGIN
    ALTER TABLE dbo.SupplierPayablePayments
    ADD CONSTRAINT FK_SupplierPayablePayments_Payables
        FOREIGN KEY (PayableId) REFERENCES dbo.SupplierPayables(PayableId);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.foreign_keys WHERE name = N'FK_SupplierPayablePayments_Suppliers')
BEGIN
    ALTER TABLE dbo.SupplierPayablePayments
    ADD CONSTRAINT FK_SupplierPayablePayments_Suppliers
        FOREIGN KEY (SupplierId) REFERENCES dbo.Suppliers(SupplierId);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_PurchaseReceipts_ReceiptDate' AND object_id = OBJECT_ID(N'dbo.PurchaseReceipts'))
    CREATE INDEX IX_PurchaseReceipts_ReceiptDate ON dbo.PurchaseReceipts(ReceiptDate);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_PurchaseReceipts_SupplierId' AND object_id = OBJECT_ID(N'dbo.PurchaseReceipts'))
    CREATE INDEX IX_PurchaseReceipts_SupplierId ON dbo.PurchaseReceipts(SupplierId);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_SupplierPayables_SupplierId' AND object_id = OBJECT_ID(N'dbo.SupplierPayables'))
    CREATE INDEX IX_SupplierPayables_SupplierId ON dbo.SupplierPayables(SupplierId);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_SupplierPayables_Status' AND object_id = OBJECT_ID(N'dbo.SupplierPayables'))
    CREATE INDEX IX_SupplierPayables_Status ON dbo.SupplierPayables(Status);
GO
