USE MyPOS;
GO

IF OBJECT_ID(N'dbo.PosTerminals', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.PosTerminals
    (
        TerminalId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_PosTerminals PRIMARY KEY,
        TerminalCode NVARCHAR(20) NOT NULL CONSTRAINT UQ_PosTerminals_TerminalCode UNIQUE,
        TerminalName NVARCHAR(100) NOT NULL,
        BranchName NVARCHAR(100) NULL,
        IsActive BIT NOT NULL CONSTRAINT DF_PosTerminals_IsActive DEFAULT (1),
        CreatedAt DATETIME NOT NULL CONSTRAINT DF_PosTerminals_CreatedAt DEFAULT (GETDATE())
    );
END
GO

IF OBJECT_ID(N'dbo.InvoiceCounters', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.InvoiceCounters
    (
        CounterDate DATETIME NOT NULL,
        TerminalCode NVARCHAR(20) NOT NULL,
        LastNumber INT NOT NULL CONSTRAINT DF_InvoiceCounters_LastNumber DEFAULT (0),
        UpdatedAt DATETIME NOT NULL CONSTRAINT DF_InvoiceCounters_UpdatedAt DEFAULT (GETDATE()),
        CONSTRAINT PK_InvoiceCounters PRIMARY KEY (CounterDate, TerminalCode)
    );
END
GO

IF COL_LENGTH('dbo.Sales', 'TerminalCode') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD TerminalCode NVARCHAR(20) NULL;
END
GO

IF COL_LENGTH('dbo.Sales', 'TerminalName') IS NULL
BEGIN
    ALTER TABLE dbo.Sales ADD TerminalName NVARCHAR(100) NULL;
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_Sales_TerminalCode' AND object_id = OBJECT_ID(N'dbo.Sales'))
BEGIN
    CREATE INDEX IX_Sales_TerminalCode ON dbo.Sales(TerminalCode);
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.PosTerminals WHERE TerminalCode = N'POS01')
BEGIN
    INSERT INTO dbo.PosTerminals(TerminalCode, TerminalName, BranchName)
    VALUES(N'POS01', N'เครื่องขายหน้าเคาน์เตอร์ 1', N'สำนักงานใหญ่');
END
GO

UPDATE dbo.PosTerminals
SET TerminalName = N'เครื่องขายหน้าเคาน์เตอร์ 1',
    BranchName = N'สำนักงานใหญ่'
WHERE TerminalCode = N'POS01'
  AND (TerminalName LIKE N'%เธ%' OR TerminalName LIKE N'%เน%' OR BranchName LIKE N'%เธ%' OR BranchName LIKE N'%เน%');
GO

UPDATE dbo.Sales
SET TerminalCode = ISNULL(TerminalCode, N'POS01'),
    TerminalName = ISNULL(TerminalName, N'เครื่องขายหน้าเคาน์เตอร์ 1')
WHERE TerminalCode IS NULL OR TerminalName IS NULL;
GO

UPDATE dbo.Sales
SET TerminalName = N'เครื่องขายหน้าเคาน์เตอร์ 1'
WHERE TerminalCode = N'POS01'
  AND (TerminalName LIKE N'%เธ%' OR TerminalName LIKE N'%เน%');
GO
