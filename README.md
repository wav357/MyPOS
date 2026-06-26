# MyPOS

โปรเจ็กต์ตัวอย่าง ASP.NET Web Forms ด้วย VB.NET สำหรับเปิดด้วย Visual Studio ใช้ SQL Server และ ADO.NET โดยไม่ใช้ MVC และไม่ใช้ Entity Framework

## ไฟล์หลัก

- `MyPOS.sln`
- `MyPOS.vbproj`
- `Web.config`
- `Default.aspx`
- `Login.aspx`
- `Product.aspx`
- `POS.aspx`
- `ReportSales.aspx`
- `App_Code/Db.vb`
- `sql/create_database.sql`

## วิธีติดตั้งฐานข้อมูล

1. เปิด SQL Server Management Studio
2. รันไฟล์ `sql/create_database.sql`
3. ตรวจสอบ connection string ใน `Web.config`

ถ้ามีฐานข้อมูล `MyPOS` เดิมอยู่แล้วและไม่ต้องการลบข้อมูล ให้รันไฟล์นี้แทนเพื่อเพิ่มคอลัมน์สินค้าใหม่:

```sql
sql/alter_products_extra_fields.sql
```

ค่าเริ่มต้นแบบ SQL Authentication:

```xml
Data Source=localhost;Initial Catalog=MyPOS;User ID=YOUR_SQL_USER;Password=YOUR_SQL_PASSWORD;TrustServerCertificate=True
```

ให้แก้ `YOUR_SQL_USER` และ `YOUR_SQL_PASSWORD` เป็น user/password ของ SQL Server

ระบบใช้ connection string `MyPOSConnection` เพื่อเชื่อมต่อฐานข้อมูล `MyPOS`

ตัวอย่าง `Data Source`:

- `localhost` สำหรับ SQL Server default instance
- `.\SQLEXPRESS` สำหรับ SQL Server Express
- `localhost\SQLEXPRESS` สำหรับ SQL Server Express แบบระบุชื่อ instance

## วิธีเปิดใน Visual Studio

1. เปิด `MyPOS.sln`
2. ให้ Visual Studio โหลดโปรเจ็กต์ `MyPOS.vbproj`
3. ตั้ง `Login.aspx` หรือ `Default.aspx` เป็น Start Page
4. กด `F5` เพื่อรันผ่าน IIS Express

## บัญชีเริ่มต้น

- User: `admin`
- Password: `admin123`

## เพิ่มผู้ใช้

ตัวอย่างคำสั่งเพิ่มผู้ใช้:

```sql
INSERT INTO dbo.Users(UserName, PasswordHash, FullName)
VALUES (N'user1', CONVERT(VARCHAR(64), HASHBYTES('SHA1', N'password123'), 2), N'User One');
```

## หน้าจอในระบบ

- `Login.aspx` เข้าสู่ระบบ
- `Default.aspx` Dashboard
- `Product.aspx` เพิ่ม แก้ไข เปิด/ปิดสินค้า
- `Product.aspx` รองรับราคาขายส่ง ราคาขายหน้าร้าน ราคาพิเศษ ราคาทุน รูปภาพแบบ path ลักษณะสินค้า และผู้จำหน่าย
- Popup ผู้จำหน่ายใน `Product.aspx` ดึงข้อมูลจากตาราง `Suppliers` ในฐานข้อมูล `MyPOS`
- `POS.aspx` ขายสินค้าและตัดสต็อก โดยใช้ราคาขายหน้าร้านเป็นราคาขายหลัก
- `ReportSales.aspx` รายงานยอดขายตามช่วงวันที่
