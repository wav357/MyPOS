USE MyPOS;
GO

IF OBJECT_ID(N'dbo.CustomerReceivables', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CustomerReceivables
    (
        ReceivableId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_CustomerReceivables PRIMARY KEY,
        CustomerId INT NOT NULL,
        SaleId INT NOT NULL,
        InvoiceNo NVARCHAR(30) NULL,
        ReceivableDate DATETIME NOT NULL CONSTRAINT DF_CustomerReceivables_ReceivableDate DEFAULT (GETDATE()),
        DueDate DATETIME NULL,
        OriginalAmount DECIMAL(18,2) NOT NULL,
        PaidAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_CustomerReceivables_PaidAmount DEFAULT (0),
        BalanceAmount DECIMAL(18,2) NOT NULL,
        Status NVARCHAR(20) NOT NULL CONSTRAINT DF_CustomerReceivables_Status DEFAULT (N'Open'),
        Remark NVARCHAR(255) NULL,
        CreatedBy NVARCHAR(50) NULL,
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_CustomerReceivables_CreatedAt DEFAULT (GETDATE()),
        UpdatedAt DATETIME NULL,
        CONSTRAINT FK_CustomerReceivables_Customers FOREIGN KEY (CustomerId) REFERENCES dbo.Customers(CustomerId),
        CONSTRAINT FK_CustomerReceivables_Sales FOREIGN KEY (SaleId) REFERENCES dbo.Sales(SaleId),
        CONSTRAINT CK_CustomerReceivables_Status CHECK (Status IN (N'Open', N'Partial', N'Paid', N'Void'))
    );
END
GO

IF OBJECT_ID(N'dbo.CustomerReceivablePayments', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CustomerReceivablePayments
    (
        PaymentId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_CustomerReceivablePayments PRIMARY KEY,
        ReceivableId INT NOT NULL,
        CustomerId INT NOT NULL,
        PaymentDate DATETIME NOT NULL CONSTRAINT DF_CustomerReceivablePayments_PaymentDate DEFAULT (GETDATE()),
        PaymentAmount DECIMAL(18,2) NOT NULL,
        PaymentType NVARCHAR(30) NOT NULL,
        Remark NVARCHAR(255) NULL,
        CreatedBy NVARCHAR(50) NULL,
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_CustomerReceivablePayments_CreatedAt DEFAULT (GETDATE()),
        CONSTRAINT FK_CustomerReceivablePayments_Receivables FOREIGN KEY (ReceivableId) REFERENCES dbo.CustomerReceivables(ReceivableId),
        CONSTRAINT FK_CustomerReceivablePayments_Customers FOREIGN KEY (CustomerId) REFERENCES dbo.Customers(CustomerId)
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_CustomerReceivables_CustomerId' AND object_id = OBJECT_ID(N'dbo.CustomerReceivables'))
BEGIN
    CREATE INDEX IX_CustomerReceivables_CustomerId ON dbo.CustomerReceivables(CustomerId);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_CustomerReceivables_Status' AND object_id = OBJECT_ID(N'dbo.CustomerReceivables'))
BEGIN
    CREATE INDEX IX_CustomerReceivables_Status ON dbo.CustomerReceivables(Status);
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_CustomerReceivablePayments_ReceivableId' AND object_id = OBJECT_ID(N'dbo.CustomerReceivablePayments'))
BEGIN
    CREATE INDEX IX_CustomerReceivablePayments_ReceivableId ON dbo.CustomerReceivablePayments(ReceivableId);
END
GO

INSERT INTO dbo.CustomerReceivables(CustomerId, SaleId, InvoiceNo, ReceivableDate, DueDate, OriginalAmount, PaidAmount, BalanceAmount, Status, Remark, CreatedBy)
SELECT s.CustomerId,
       s.SaleId,
       s.InvoiceNo,
       s.SaleDate,
       DATEADD(day, ISNULL(c.CreditDays, 0), s.SaleDate),
       s.NetAmount,
       0,
       s.NetAmount,
       N'Open',
       N'สร้างย้อนหลังจากบิลเครดิต',
       s.CreatedBy
FROM dbo.Sales s
INNER JOIN dbo.Customers c ON c.CustomerId = s.CustomerId
WHERE s.PaymentType = N'เครดิต'
  AND s.CustomerId IS NOT NULL
  AND NOT EXISTS (SELECT 1 FROM dbo.CustomerReceivables r WHERE r.SaleId = s.SaleId);
GO
