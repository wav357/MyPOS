IF DB_ID(N'MyPOS') IS NULL
BEGIN
    CREATE DATABASE MyPOS COLLATE Thai_CI_AS;
END
GO

USE MyPOS;
GO

ALTER DATABASE MyPOS COLLATE Thai_CI_AS;
GO

IF OBJECT_ID(N'dbo.CustomerReceivablePayments', N'U') IS NOT NULL DROP TABLE dbo.CustomerReceivablePayments;
IF OBJECT_ID(N'dbo.CustomerReceivables', N'U') IS NOT NULL DROP TABLE dbo.CustomerReceivables;
IF OBJECT_ID(N'dbo.SupplierPayablePayments', N'U') IS NOT NULL DROP TABLE dbo.SupplierPayablePayments;
IF OBJECT_ID(N'dbo.SupplierPayables', N'U') IS NOT NULL DROP TABLE dbo.SupplierPayables;
IF OBJECT_ID(N'dbo.PurchaseReceiptItems', N'U') IS NOT NULL DROP TABLE dbo.PurchaseReceiptItems;
IF OBJECT_ID(N'dbo.PurchaseReceipts', N'U') IS NOT NULL DROP TABLE dbo.PurchaseReceipts;
IF OBJECT_ID(N'dbo.SaleItems', N'U') IS NOT NULL DROP TABLE dbo.SaleItems;
IF OBJECT_ID(N'dbo.Sales', N'U') IS NOT NULL DROP TABLE dbo.Sales;
IF OBJECT_ID(N'dbo.ProductUnits', N'U') IS NOT NULL DROP TABLE dbo.ProductUnits;
IF OBJECT_ID(N'dbo.Products', N'U') IS NOT NULL DROP TABLE dbo.Products;
IF OBJECT_ID(N'dbo.CustomerPointTransactions', N'U') IS NOT NULL DROP TABLE dbo.CustomerPointTransactions;
IF OBJECT_ID(N'dbo.Customers', N'U') IS NOT NULL DROP TABLE dbo.Customers;
IF OBJECT_ID(N'dbo.Suppliers', N'U') IS NOT NULL DROP TABLE dbo.Suppliers;
IF OBJECT_ID(N'dbo.InvoiceCounters', N'U') IS NOT NULL DROP TABLE dbo.InvoiceCounters;
IF OBJECT_ID(N'dbo.PosTerminals', N'U') IS NOT NULL DROP TABLE dbo.PosTerminals;
IF OBJECT_ID(N'dbo.Users', N'U') IS NOT NULL DROP TABLE dbo.Users;
GO

CREATE TABLE dbo.Users
(
    UserId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Users PRIMARY KEY,
    UserName NVARCHAR(50) NOT NULL CONSTRAINT UQ_Users_UserName UNIQUE,
    PasswordHash VARCHAR(64) NOT NULL,
    FullName NVARCHAR(100) NOT NULL,
    IsActive BIT NOT NULL CONSTRAINT DF_Users_IsActive DEFAULT (1),
    CreatedAt DATETIME NOT NULL CONSTRAINT DF_Users_CreatedAt DEFAULT (GETDATE())
);
GO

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
GO

CREATE TABLE dbo.PosTerminals
(
    TerminalId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_PosTerminals PRIMARY KEY,
    TerminalCode NVARCHAR(20) NOT NULL CONSTRAINT UQ_PosTerminals_TerminalCode UNIQUE,
    TerminalName NVARCHAR(100) NOT NULL,
    BranchName NVARCHAR(100) NULL,
    IsActive BIT NOT NULL CONSTRAINT DF_PosTerminals_IsActive DEFAULT (1),
    CreatedAt DATETIME NOT NULL CONSTRAINT DF_PosTerminals_CreatedAt DEFAULT (GETDATE())
);
GO

CREATE TABLE dbo.InvoiceCounters
(
    CounterDate DATETIME NOT NULL,
    TerminalCode NVARCHAR(20) NOT NULL,
    LastNumber INT NOT NULL CONSTRAINT DF_InvoiceCounters_LastNumber DEFAULT (0),
    UpdatedAt DATETIME NOT NULL CONSTRAINT DF_InvoiceCounters_UpdatedAt DEFAULT (GETDATE()),
    CONSTRAINT PK_InvoiceCounters PRIMARY KEY (CounterDate, TerminalCode)
);
GO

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
GO

CREATE TABLE dbo.Products
(
    ProductId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Products PRIMARY KEY,
    ProductName NVARCHAR(150) NOT NULL,
    Barcode NVARCHAR(50) NULL,
    WholesalePrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_WholesalePrice DEFAULT (0),
    RetailPrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_RetailPrice DEFAULT (0),
    SpecialPrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_SpecialPrice DEFAULT (0),
    CostPrice DECIMAL(18,2) NOT NULL CONSTRAINT DF_Products_CostPrice DEFAULT (0),
    PromotionQty INT NULL,
    PromotionPrice DECIMAL(18,2) NULL,
    UseWholesalePrice BIT NOT NULL CONSTRAINT DF_Products_UseWholesalePrice DEFAULT (0),
    WholesaleMinQty INT NULL,
    StockQty INT NOT NULL CONSTRAINT DF_Products_StockQty DEFAULT (0),
    BaseUnitName NVARCHAR(30) NOT NULL CONSTRAINT DF_Products_BaseUnitName DEFAULT (N'ชิ้น'),
    ImagePath NVARCHAR(255) NULL,
    ProductDescription NVARCHAR(500) NULL,
    SupplierName NVARCHAR(150) NULL,
    IsActive BIT NOT NULL CONSTRAINT DF_Products_IsActive DEFAULT (1),
    CreatedAt DATETIME NOT NULL CONSTRAINT DF_Products_CreatedAt DEFAULT (GETDATE())
);
GO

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
GO

CREATE TABLE dbo.Sales
(
    SaleId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Sales PRIMARY KEY,
    SaleDate DATETIME NOT NULL CONSTRAINT DF_Sales_SaleDate DEFAULT (GETDATE()),
    InvoiceNo NVARCHAR(30) NULL,
    TerminalCode NVARCHAR(20) NULL,
    TerminalName NVARCHAR(100) NULL,
    CustomerId INT NULL,
    CustomerCode NVARCHAR(30) NULL,
    CustomerName NVARCHAR(150) NULL,
    GrossAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_GrossAmount DEFAULT (0),
    DiscountText NVARCHAR(50) NULL,
    DiscountAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_DiscountAmount DEFAULT (0),
    NetAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_NetAmount DEFAULT (0),
    TotalAmount DECIMAL(18,2) NOT NULL,
    PaymentType NVARCHAR(30) NULL,
    CashReceived DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_CashReceived DEFAULT (0),
    ChangeAmount DECIMAL(18,2) NOT NULL CONSTRAINT DF_Sales_ChangeAmount DEFAULT (0),
    CreatedBy NVARCHAR(50) NOT NULL,
    CONSTRAINT FK_Sales_Customers FOREIGN KEY (CustomerId) REFERENCES dbo.Customers(CustomerId)
);
GO

CREATE TABLE dbo.SaleItems
(
    SaleItemId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_SaleItems PRIMARY KEY,
    SaleId INT NOT NULL,
    ProductId INT NOT NULL,
    Qty INT NOT NULL,
    UnitPrice DECIMAL(18,2) NOT NULL,
    LineTotal DECIMAL(18,2) NOT NULL,
    CONSTRAINT FK_SaleItems_Sales FOREIGN KEY (SaleId) REFERENCES dbo.Sales(SaleId),
    CONSTRAINT FK_SaleItems_Products FOREIGN KEY (ProductId) REFERENCES dbo.Products(ProductId)
);
GO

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
GO

CREATE TABLE dbo.PurchaseReceiptItems
(
    PurchaseReceiptItemId INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_PurchaseReceiptItems PRIMARY KEY,
    PurchaseReceiptId INT NOT NULL,
    ProductId INT NOT NULL,
    Qty INT NOT NULL,
    CostPrice DECIMAL(18,2) NOT NULL,
    LineTotal DECIMAL(18,2) NOT NULL,
    CONSTRAINT FK_PurchaseReceiptItems_PurchaseReceipts FOREIGN KEY (PurchaseReceiptId) REFERENCES dbo.PurchaseReceipts(PurchaseReceiptId),
    CONSTRAINT FK_PurchaseReceiptItems_Products FOREIGN KEY (ProductId) REFERENCES dbo.Products(ProductId)
);
GO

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
    CONSTRAINT FK_SupplierPayables_PurchaseReceipts FOREIGN KEY (PurchaseReceiptId) REFERENCES dbo.PurchaseReceipts(PurchaseReceiptId),
    CONSTRAINT CK_SupplierPayables_Status CHECK (Status IN (N'Open', N'Partial', N'Paid', N'Void'))
);
GO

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
    CreatedAt DATETIME NOT NULL CONSTRAINT DF_SupplierPayablePayments_CreatedAt DEFAULT (GETDATE()),
    CONSTRAINT FK_SupplierPayablePayments_Payables FOREIGN KEY (PayableId) REFERENCES dbo.SupplierPayables(PayableId),
    CONSTRAINT FK_SupplierPayablePayments_Suppliers FOREIGN KEY (SupplierId) REFERENCES dbo.Suppliers(SupplierId)
);
GO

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
GO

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
GO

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
GO

CREATE INDEX IX_Products_Barcode ON dbo.Products(Barcode);
CREATE INDEX IX_Products_SupplierName ON dbo.Products(SupplierName);
CREATE INDEX IX_ProductUnits_ProductId ON dbo.ProductUnits(ProductId);
CREATE INDEX IX_ProductUnits_Barcode ON dbo.ProductUnits(Barcode);
CREATE INDEX IX_Customers_Phone ON dbo.Customers(Phone);
CREATE INDEX IX_Customers_CustomerName ON dbo.Customers(CustomerName);
CREATE INDEX IX_Sales_SaleDate ON dbo.Sales(SaleDate);
CREATE INDEX IX_Sales_CustomerId ON dbo.Sales(CustomerId);
CREATE INDEX IX_Sales_TerminalCode ON dbo.Sales(TerminalCode);
CREATE INDEX IX_PurchaseReceipts_ReceiptDate ON dbo.PurchaseReceipts(ReceiptDate);
CREATE INDEX IX_PurchaseReceipts_SupplierId ON dbo.PurchaseReceipts(SupplierId);
CREATE INDEX IX_SupplierPayables_SupplierId ON dbo.SupplierPayables(SupplierId);
CREATE INDEX IX_SupplierPayables_Status ON dbo.SupplierPayables(Status);
CREATE INDEX IX_SupplierPayablePayments_PayableId ON dbo.SupplierPayablePayments(PayableId);
CREATE INDEX IX_CustomerPointTransactions_CustomerId ON dbo.CustomerPointTransactions(CustomerId);
CREATE INDEX IX_CustomerReceivables_CustomerId ON dbo.CustomerReceivables(CustomerId);
CREATE INDEX IX_CustomerReceivables_Status ON dbo.CustomerReceivables(Status);
CREATE INDEX IX_CustomerReceivablePayments_ReceivableId ON dbo.CustomerReceivablePayments(ReceivableId);
CREATE INDEX IX_Suppliers_SupplierName ON dbo.Suppliers(SupplierName);
GO

INSERT INTO dbo.Users(UserName, PasswordHash, FullName)
VALUES
(N'admin', CONVERT(VARCHAR(64), HASHBYTES('SHA1', N'admin123'), 2), N'Administrator');

INSERT INTO dbo.Suppliers(SupplierCode, SupplierName, ContactName, Phone, Address)
VALUES (N'SUP001', N'ผู้จำหน่าย A', N'คุณเอ', N'081-000-0001', N'กรุงเทพฯ');

INSERT INTO dbo.Suppliers(SupplierCode, SupplierName, ContactName, Phone, Address)
VALUES (N'SUP002', N'ผู้จำหน่าย B', N'คุณบี', N'081-000-0002', N'นนทบุรี');

INSERT INTO dbo.Suppliers(SupplierCode, SupplierName, ContactName, Phone, Address)
VALUES (N'SUP003', N'ผู้จำหน่าย C', N'คุณซี', N'081-000-0003', N'ปทุมธานี');

INSERT INTO dbo.PosTerminals(TerminalCode, TerminalName, BranchName)
VALUES (N'POS01', N'เครื่องขายหน้าเคาน์เตอร์ 1', N'สำนักงานใหญ่');

INSERT INTO dbo.Products(ProductName, Barcode, WholesalePrice, RetailPrice, SpecialPrice, CostPrice, PromotionQty, PromotionPrice, UseWholesalePrice, WholesaleMinQty, StockQty, ImagePath, ProductDescription, SupplierName)
VALUES
(N'กาแฟกระป๋อง', N'885000000001', 18.00, 20.00, 19.00, 14.00, NULL, NULL, 1, 12, 100, N'images/coffee.jpg', N'เครื่องดื่มพร้อมขาย', N'ผู้จำหน่าย A');

INSERT INTO dbo.Products(ProductName, Barcode, WholesalePrice, RetailPrice, SpecialPrice, CostPrice, PromotionQty, PromotionPrice, UseWholesalePrice, WholesaleMinQty, StockQty, ImagePath, ProductDescription, SupplierName)
VALUES
(N'น้ำดื่ม', N'885000000002', 8.00, 10.00, 9.00, 5.00, 3, 25.00, 0, NULL, 200, N'images/water.jpg', N'ขวด 600 มล.', N'ผู้จำหน่าย B');

INSERT INTO dbo.Products(ProductName, Barcode, WholesalePrice, RetailPrice, SpecialPrice, CostPrice, PromotionQty, PromotionPrice, UseWholesalePrice, WholesaleMinQty, StockQty, ImagePath, ProductDescription, SupplierName)
VALUES
(N'ขนมปัง', N'885000000003', 22.00, 25.00, 24.00, 16.00, NULL, NULL, 0, NULL, 80, N'images/bread.jpg', N'สินค้าเบเกอรี่', N'ผู้จำหน่าย C');

INSERT INTO dbo.ProductUnits(ProductId, UnitName, Barcode, BaseQty, PurchasePrice, SalePrice, IsBaseUnit, IsPurchaseDefault, IsSaleDefault)
SELECT ProductId, BaseUnitName, Barcode, 1, CostPrice, RetailPrice, 1, 1, 1
FROM dbo.Products;
GO
