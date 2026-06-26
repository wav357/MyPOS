<%@ Page Language="VB" ResponseEncoding="utf-8" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Globalization" %>
<%@ Import Namespace="System.IO" %>
<%@ Import Namespace="System.Web.UI.WebControls" %>

<!DOCTYPE html>
<script runat="server">
    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Session("UserName") Is Nothing Then
            Response.Redirect("Login.aspx")
        End If

        fuProductImage.Attributes("accept") = "image/*"

        If Not IsPostBack Then
            LoadProducts()
            LoadSuppliers()
            LoadProductUnits(Nothing)
        End If
    End Sub

    Private Sub LoadProducts()
        Dim sql = "SELECT ProductId, ProductName, Barcode, WholesalePrice, RetailPrice, SpecialPrice, CostPrice, PromotionQty, PromotionPrice, UseWholesalePrice, WholesaleMinQty, StockQty, ISNULL(BaseUnitName, N'ชิ้น') AS BaseUnitName, SupplierName, IsActive FROM Products ORDER BY ProductName"
        gvProducts.DataSource = Db.GetDataTable(sql)
        gvProducts.DataBind()
    End Sub

    Private Sub LoadSuppliers(Optional keyword As String = "")
        Dim sql = "SELECT SupplierId, SupplierCode, SupplierName, ContactName, Phone FROM Suppliers WHERE IsActive = 1"
        If Not String.IsNullOrWhiteSpace(keyword) Then
            sql &= " AND (SupplierName LIKE @Keyword OR SupplierCode LIKE @Keyword OR Phone LIKE @Keyword)"
            gvSuppliers.DataSource = Db.GetDataTable(sql & " ORDER BY SupplierName", New SqlParameter("@Keyword", "%" & keyword.Trim() & "%"))
        Else
            gvSuppliers.DataSource = Db.GetDataTable(sql & " ORDER BY SupplierName")
        End If
        gvSuppliers.DataBind()
    End Sub

    Protected Sub btnSearchSupplier_Click(sender As Object, e As EventArgs)
        LoadSuppliers(txtSupplierSearch.Text)
        OpenSupplierModal()
    End Sub

    Protected Sub gvSuppliers_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "SelectSupplier" Then
            txtSupplierName.Text = Convert.ToString(e.CommandArgument)
        End If
    End Sub

    Protected Sub btnSave_Click(sender As Object, e As EventArgs)
        Dim wholesalePrice As Decimal
        Dim retailPrice As Decimal
        Dim specialPrice As Decimal
        Dim costPrice As Decimal
        Dim qty As Integer
        Dim promotionQty As Object = DBNull.Value
        Dim promotionPrice As Object = DBNull.Value
        Dim wholesaleMinQty As Object = DBNull.Value

        If Not ReadMoney(txtWholesalePrice, wholesalePrice, "ราคาขายส่ง") Then Return
        If Not ReadMoney(txtRetailPrice, retailPrice, "ราคาขายหน้าร้าน") Then Return
        If Not ReadMoney(txtSpecialPrice, specialPrice, "ราคาพิเศษ") Then Return
        If Not ReadMoney(txtCostPrice, costPrice, "ราคาทุน") Then Return
        If Not ReadOptionalInteger(txtPromotionQty, promotionQty, "จำนวนโปรโมชัน") Then Return
        If Not ReadOptionalMoney(txtPromotionPrice, promotionPrice, "ราคาโปรโมชัน") Then Return
        If Not ReadOptionalInteger(txtWholesaleMinQty, wholesaleMinQty, "จำนวนขั้นต่ำราคาส่ง") Then Return

        If (promotionQty Is DBNull.Value) Xor (promotionPrice Is DBNull.Value) Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "กรุณาระบุจำนวนโปรโมชันและราคาโปรโมชันให้ครบ")
            Return
        End If

        If chkUseWholesalePrice.Checked AndAlso wholesaleMinQty Is DBNull.Value Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "กรุณาระบุจำนวนขั้นต่ำราคาส่ง")
            Return
        End If

        If Not Integer.TryParse(txtStockQty.Text, qty) OrElse qty < 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "สต็อกต้องเป็นจำนวนเต็มตั้งแต่ 0 ขึ้นไป")
            Return
        End If

        If String.IsNullOrWhiteSpace(txtProductName.Text) Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "กรุณากรอกชื่อสินค้า")
            Return
        End If

        Try
            Dim imagePath = SaveProductImage()
            Dim isEdit = Not String.IsNullOrWhiteSpace(hidProductId.Value)

            If Not isEdit Then
                Dim newId = Convert.ToInt32(Db.Scalar("INSERT INTO Products(ProductName, Barcode, WholesalePrice, RetailPrice, SpecialPrice, CostPrice, PromotionQty, PromotionPrice, UseWholesalePrice, WholesaleMinQty, StockQty, BaseUnitName, ImagePath, ProductDescription, SupplierName, IsActive) OUTPUT INSERTED.ProductId VALUES(@Name, @Barcode, @WholesalePrice, @RetailPrice, @SpecialPrice, @CostPrice, @PromotionQty, @PromotionPrice, @UseWholesalePrice, @WholesaleMinQty, @Qty, @BaseUnitName, @ImagePath, @Description, @Supplier, 1)",
                    New SqlParameter("@Name", txtProductName.Text.Trim()),
                    New SqlParameter("@Barcode", NullIfBlank(txtBarcode.Text)),
                    New SqlParameter("@WholesalePrice", wholesalePrice),
                    New SqlParameter("@RetailPrice", retailPrice),
                    New SqlParameter("@SpecialPrice", specialPrice),
                    New SqlParameter("@CostPrice", costPrice),
                    New SqlParameter("@PromotionQty", promotionQty),
                    New SqlParameter("@PromotionPrice", promotionPrice),
                    New SqlParameter("@UseWholesalePrice", chkUseWholesalePrice.Checked),
                    New SqlParameter("@WholesaleMinQty", wholesaleMinQty),
                    New SqlParameter("@Qty", qty),
                    New SqlParameter("@BaseUnitName", BaseUnitName()),
                    New SqlParameter("@ImagePath", NullIfBlank(imagePath)),
                    New SqlParameter("@Description", NullIfBlank(txtProductDescription.Text)),
                    New SqlParameter("@Supplier", NullIfBlank(txtSupplierName.Text))))
                SaveBaseUnit(newId, BaseUnitName(), txtBarcode.Text.Trim(), costPrice, retailPrice)
            Else
                Db.Execute("UPDATE Products SET ProductName = @Name, Barcode = @Barcode, WholesalePrice = @WholesalePrice, RetailPrice = @RetailPrice, SpecialPrice = @SpecialPrice, CostPrice = @CostPrice, PromotionQty = @PromotionQty, PromotionPrice = @PromotionPrice, UseWholesalePrice = @UseWholesalePrice, WholesaleMinQty = @WholesaleMinQty, StockQty = @Qty, BaseUnitName = @BaseUnitName, ImagePath = @ImagePath, ProductDescription = @Description, SupplierName = @Supplier WHERE ProductId = @Id",
                    New SqlParameter("@Name", txtProductName.Text.Trim()),
                    New SqlParameter("@Barcode", NullIfBlank(txtBarcode.Text)),
                    New SqlParameter("@WholesalePrice", wholesalePrice),
                    New SqlParameter("@RetailPrice", retailPrice),
                    New SqlParameter("@SpecialPrice", specialPrice),
                    New SqlParameter("@CostPrice", costPrice),
                    New SqlParameter("@PromotionQty", promotionQty),
                    New SqlParameter("@PromotionPrice", promotionPrice),
                    New SqlParameter("@UseWholesalePrice", chkUseWholesalePrice.Checked),
                    New SqlParameter("@WholesaleMinQty", wholesaleMinQty),
                    New SqlParameter("@Qty", qty),
                    New SqlParameter("@BaseUnitName", BaseUnitName()),
                    New SqlParameter("@ImagePath", NullIfBlank(imagePath)),
                    New SqlParameter("@Description", NullIfBlank(txtProductDescription.Text)),
                    New SqlParameter("@Supplier", NullIfBlank(txtSupplierName.Text)),
                    New SqlParameter("@Id", Convert.ToInt32(hidProductId.Value)))
                SaveBaseUnit(Convert.ToInt32(hidProductId.Value), BaseUnitName(), txtBarcode.Text.Trim(), costPrice, retailPrice)
            End If

            ClearForm()
            LoadProducts()
            LoadSuppliers()
            If isEdit Then
                ShowAlert("success", "บันทึกแก้ไขเรียบร้อย", "บันทึกการแก้ไขสินค้าเรียบร้อยแล้ว")
            Else
                ShowAlert("success", "บันทึกเรียบร้อย", "บันทึกข้อมูลสินค้าเรียบร้อยแล้ว")
            End If
        Catch ex As Exception
            ShowAlert("error", "บันทึกไม่สำเร็จ", ex.Message)
        End Try
    End Sub

    Protected Sub gvProducts_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        Dim id = Convert.ToInt32(e.CommandArgument)
        If e.CommandName = "EditProduct" Then
            Dim sql = "SELECT ProductId, ProductName, Barcode, WholesalePrice, RetailPrice, SpecialPrice, CostPrice, PromotionQty, PromotionPrice, UseWholesalePrice, WholesaleMinQty, StockQty, ISNULL(BaseUnitName, N'ชิ้น') AS BaseUnitName, ImagePath, ProductDescription, SupplierName FROM Products WHERE ProductId = @Id"
            Dim table = Db.GetDataTable(sql, New SqlParameter("@Id", id))
            If table.Rows.Count = 1 Then
                Dim row = table.Rows(0)
                hidProductId.Value = Convert.ToString(row("ProductId"))
                txtProductName.Text = Convert.ToString(row("ProductName"))
                txtBarcode.Text = Convert.ToString(row("Barcode"))
                txtWholesalePrice.Text = MoneyText(row("WholesalePrice"))
                txtRetailPrice.Text = MoneyText(row("RetailPrice"))
                txtSpecialPrice.Text = MoneyText(row("SpecialPrice"))
                txtCostPrice.Text = MoneyText(row("CostPrice"))
                txtPromotionQty.Text = IntegerText(row("PromotionQty"))
                txtPromotionPrice.Text = MoneyText(row("PromotionPrice"))
                chkUseWholesalePrice.Checked = If(row("UseWholesalePrice") Is DBNull.Value, False, Convert.ToBoolean(row("UseWholesalePrice")))
                txtWholesaleMinQty.Text = IntegerText(row("WholesaleMinQty"))
                txtStockQty.Text = Convert.ToString(row("StockQty"))
                txtBaseUnitName.Text = Convert.ToString(row("BaseUnitName"))
                txtImagePath.Text = Convert.ToString(row("ImagePath"))
                hidImagePath.Value = Convert.ToString(row("ImagePath"))
                txtProductDescription.Text = Convert.ToString(row("ProductDescription"))
                txtSupplierName.Text = Convert.ToString(row("SupplierName"))
                btnSave.Text = "บันทึกการแก้ไข"
                LoadProductUnits(id)
            End If
        ElseIf e.CommandName = "ToggleProduct" Then
            Try
                Db.Execute("UPDATE Products SET IsActive = CASE WHEN IsActive = 1 THEN 0 ELSE 1 END WHERE ProductId = @Id", New SqlParameter("@Id", id))
                LoadProducts()
                ShowAlert("success", "บันทึกเรียบร้อย", "ปรับสถานะสินค้าเรียบร้อยแล้ว")
            Catch ex As Exception
                ShowAlert("error", "บันทึกไม่สำเร็จ", ex.Message)
            End Try
        ElseIf e.CommandName = "DeleteProduct" Then
            Try
                Db.Execute("UPDATE Products SET IsActive = 0 WHERE ProductId = @Id", New SqlParameter("@Id", id))
                Db.Execute("UPDATE ProductUnits SET IsActive = 0 WHERE ProductId = @Id", New SqlParameter("@Id", id))
                LoadProducts()
                LoadSuppliers()
                ShowAlert("success", "ลบข้อมูลเรียบร้อย", "ลบข้อมูลสินค้าเรียบร้อยแล้ว")
            Catch ex As Exception
                ShowAlert("error", "ลบข้อมูลไม่สำเร็จ", ex.Message)
            End Try
        End If
    End Sub

    Protected Sub btnClear_Click(sender As Object, e As EventArgs)
        ClearForm()
    End Sub

    Protected Sub btnSaveUnit_Click(sender As Object, e As EventArgs)
        If String.IsNullOrWhiteSpace(hidUnitProductId.Value) Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "กรุณาเลือกสินค้าก่อนเพิ่มหน่วย")
            Return
        End If

        Dim productId = Convert.ToInt32(hidUnitProductId.Value)
        Dim baseQty As Integer
        Dim purchasePrice As Decimal
        Dim salePrice As Decimal

        If String.IsNullOrWhiteSpace(txtUnitName.Text) Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "กรุณากรอกชื่อหน่วย")
            Return
        End If

        If Not Integer.TryParse(txtUnitBaseQty.Text, baseQty) OrElse baseQty <= 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "ตัวคูณหน่วยต้องเป็นจำนวนเต็มมากกว่า 0")
            Return
        End If

        If Not Decimal.TryParse(txtUnitPurchasePrice.Text, purchasePrice) OrElse purchasePrice < 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "ราคาซื้อต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป")
            Return
        End If

        If Not Decimal.TryParse(txtUnitSalePrice.Text, salePrice) OrElse salePrice < 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "ราคาขายต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป")
            Return
        End If

        Try
            If chkUnitPurchaseDefault.Checked Then
                Db.Execute("UPDATE ProductUnits SET IsPurchaseDefault = 0 WHERE ProductId = @ProductId", New SqlParameter("@ProductId", productId))
            End If
            If chkUnitSaleDefault.Checked Then
                Db.Execute("UPDATE ProductUnits SET IsSaleDefault = 0 WHERE ProductId = @ProductId", New SqlParameter("@ProductId", productId))
            End If

            Db.Execute("INSERT INTO ProductUnits(ProductId, UnitName, Barcode, BaseQty, PurchasePrice, SalePrice, IsBaseUnit, IsPurchaseDefault, IsSaleDefault, IsActive) VALUES(@ProductId, @UnitName, @Barcode, @BaseQty, @PurchasePrice, @SalePrice, 0, @IsPurchaseDefault, @IsSaleDefault, 1)",
                New SqlParameter("@ProductId", productId),
                New SqlParameter("@UnitName", txtUnitName.Text.Trim()),
                New SqlParameter("@Barcode", NullIfBlank(txtUnitBarcode.Text)),
                New SqlParameter("@BaseQty", baseQty),
                New SqlParameter("@PurchasePrice", purchasePrice),
                New SqlParameter("@SalePrice", salePrice),
                New SqlParameter("@IsPurchaseDefault", chkUnitPurchaseDefault.Checked),
                New SqlParameter("@IsSaleDefault", chkUnitSaleDefault.Checked))

            ClearUnitForm()
            LoadProductUnits(productId)
            ShowAlert("success", "บันทึกเรียบร้อย", "บันทึกหน่วยสินค้าเรียบร้อยแล้ว")
        Catch ex As Exception
            ShowAlert("error", "บันทึกไม่สำเร็จ", ex.Message)
        End Try
    End Sub

    Protected Sub gvProductUnits_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        Dim unitId = Convert.ToInt32(e.CommandArgument)
        Try
            If e.CommandName = "DeleteUnit" Then
                Db.Execute("UPDATE ProductUnits SET IsActive = 0 WHERE ProductUnitId = @ProductUnitId AND IsBaseUnit = 0",
                    New SqlParameter("@ProductUnitId", unitId))
            ElseIf e.CommandName = "DefaultPurchaseUnit" Then
                Dim productId = GetUnitProductId(unitId)
                Db.Execute("UPDATE ProductUnits SET IsPurchaseDefault = CASE WHEN ProductUnitId = @ProductUnitId THEN 1 ELSE 0 END WHERE ProductId = @ProductId",
                    New SqlParameter("@ProductUnitId", unitId),
                    New SqlParameter("@ProductId", productId))
            ElseIf e.CommandName = "DefaultSaleUnit" Then
                Dim productId = GetUnitProductId(unitId)
                Db.Execute("UPDATE ProductUnits SET IsSaleDefault = CASE WHEN ProductUnitId = @ProductUnitId THEN 1 ELSE 0 END WHERE ProductId = @ProductId",
                    New SqlParameter("@ProductUnitId", unitId),
                    New SqlParameter("@ProductId", productId))
            End If

            If Not String.IsNullOrWhiteSpace(hidUnitProductId.Value) Then
                LoadProductUnits(Convert.ToInt32(hidUnitProductId.Value))
            End If
            ShowAlert("success", "บันทึกเรียบร้อย", "ปรับข้อมูลหน่วยสินค้าเรียบร้อยแล้ว")
        Catch ex As Exception
            ShowAlert("error", "บันทึกไม่สำเร็จ", ex.Message)
        End Try
    End Sub

    Private Function ReadMoney(textBox As TextBox, ByRef value As Decimal, fieldName As String) As Boolean
        If String.IsNullOrWhiteSpace(textBox.Text) Then
            value = 0D
            Return True
        End If

        If Not Decimal.TryParse(textBox.Text, value) OrElse value < 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", fieldName & " ต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป")
            Return False
        End If

        Return True
    End Function

    Private Function ReadOptionalMoney(textBox As TextBox, ByRef value As Object, fieldName As String) As Boolean
        If String.IsNullOrWhiteSpace(textBox.Text) Then
            value = DBNull.Value
            Return True
        End If

        Dim moneyValue As Decimal
        If Not Decimal.TryParse(textBox.Text, moneyValue) OrElse moneyValue <= 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", fieldName & " ต้องเป็นตัวเลขมากกว่า 0")
            Return False
        End If

        value = moneyValue
        Return True
    End Function

    Private Function ReadOptionalInteger(textBox As TextBox, ByRef value As Object, fieldName As String) As Boolean
        If String.IsNullOrWhiteSpace(textBox.Text) Then
            value = DBNull.Value
            Return True
        End If

        Dim intValue As Integer
        If Not Integer.TryParse(textBox.Text, intValue) OrElse intValue <= 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", fieldName & " ต้องเป็นจำนวนเต็มมากกว่า 0")
            Return False
        End If

        value = intValue
        Return True
    End Function

    Private Function SaveProductImage() As String
        If Not fuProductImage.HasFile Then
            Return hidImagePath.Value
        End If

        Dim extension = Path.GetExtension(fuProductImage.FileName).ToLowerInvariant()
        Dim allowed = New String() {".jpg", ".jpeg", ".png", ".gif", ".webp"}
        If Array.IndexOf(allowed, extension) < 0 Then
            Throw New ApplicationException("รองรับเฉพาะไฟล์รูปภาพ .jpg, .jpeg, .png, .gif, .webp")
        End If

        Dim uploadFolder = Server.MapPath("~/uploads/products/")
        If Not Directory.Exists(uploadFolder) Then
            Directory.CreateDirectory(uploadFolder)
        End If

        Dim fileName = DateTime.Now.ToString("yyyyMMddHHmmssfff", CultureInfo.InvariantCulture) & "_" & Guid.NewGuid().ToString("N").Substring(0, 8) & extension
        fuProductImage.SaveAs(Path.Combine(uploadFolder, fileName))
        Return "uploads/products/" & fileName
    End Function

    Private Function NullIfBlank(value As String) As Object
        If String.IsNullOrWhiteSpace(value) Then
            Return DBNull.Value
        End If
        Return value.Trim()
    End Function

    Private Function BaseUnitName() As String
        If String.IsNullOrWhiteSpace(txtBaseUnitName.Text) Then
            Return "ชิ้น"
        End If
        Return txtBaseUnitName.Text.Trim()
    End Function

    Private Sub SaveBaseUnit(productId As Integer, unitName As String, barcode As String, costPrice As Decimal, retailPrice As Decimal)
        Db.Execute("IF EXISTS (SELECT 1 FROM ProductUnits WHERE ProductId = @ProductId AND IsBaseUnit = 1) UPDATE ProductUnits SET UnitName = @UnitName, Barcode = @Barcode, BaseQty = 1, PurchasePrice = @PurchasePrice, SalePrice = @SalePrice, IsPurchaseDefault = 1, IsSaleDefault = 1, IsActive = 1 WHERE ProductId = @ProductId AND IsBaseUnit = 1 ELSE INSERT INTO ProductUnits(ProductId, UnitName, Barcode, BaseQty, PurchasePrice, SalePrice, IsBaseUnit, IsPurchaseDefault, IsSaleDefault) VALUES(@ProductId, @UnitName, @Barcode, 1, @PurchasePrice, @SalePrice, 1, 1, 1)",
            New SqlParameter("@ProductId", productId),
            New SqlParameter("@UnitName", unitName),
            New SqlParameter("@Barcode", NullIfBlank(barcode)),
            New SqlParameter("@PurchasePrice", costPrice),
            New SqlParameter("@SalePrice", retailPrice))
    End Sub

    Private Sub LoadProductUnits(productId As Integer?)
        If Not productId.HasValue Then
            gvProductUnits.DataSource = Nothing
            gvProductUnits.DataBind()
            hidUnitProductId.Value = ""
            lblUnitProductName.Text = "กรุณาเลือกสินค้าจากตารางด้านล่างก่อนเพิ่มหน่วย"
            Return
        End If

        hidUnitProductId.Value = productId.Value.ToString()
        Dim productName = Convert.ToString(Db.Scalar("SELECT ProductName FROM Products WHERE ProductId = @ProductId", New SqlParameter("@ProductId", productId.Value)))
        lblUnitProductName.Text = "สินค้า: " & productName
        gvProductUnits.DataSource = Db.GetDataTable("SELECT ProductUnitId, UnitName, Barcode, BaseQty, PurchasePrice, SalePrice, IsBaseUnit, IsPurchaseDefault, IsSaleDefault FROM ProductUnits WHERE ProductId = @ProductId AND IsActive = 1 ORDER BY IsBaseUnit DESC, BaseQty",
            New SqlParameter("@ProductId", productId.Value))
        gvProductUnits.DataBind()
    End Sub

    Private Function GetUnitProductId(unitId As Integer) As Integer
        Return Convert.ToInt32(Db.Scalar("SELECT ProductId FROM ProductUnits WHERE ProductUnitId = @ProductUnitId", New SqlParameter("@ProductUnitId", unitId)))
    End Function

    Private Sub ClearUnitForm()
        txtUnitName.Text = ""
        txtUnitBarcode.Text = ""
        txtUnitBaseQty.Text = ""
        txtUnitPurchasePrice.Text = "0.00"
        txtUnitSalePrice.Text = "0.00"
        chkUnitPurchaseDefault.Checked = False
        chkUnitSaleDefault.Checked = False
    End Sub

    Private Function MoneyText(value As Object) As String
        If value Is DBNull.Value OrElse value Is Nothing Then
            Return ""
        End If
        Return Convert.ToDecimal(value).ToString("0.00")
    End Function

    Private Function IntegerText(value As Object) As String
        If value Is DBNull.Value OrElse value Is Nothing Then
            Return ""
        End If
        Return Convert.ToString(value)
    End Function

    Private Sub ClearForm()
        hidProductId.Value = ""
        hidImagePath.Value = ""
        txtProductName.Text = ""
        txtBarcode.Text = ""
        txtWholesalePrice.Text = ""
        txtRetailPrice.Text = ""
        txtSpecialPrice.Text = ""
        txtCostPrice.Text = ""
        txtPromotionQty.Text = ""
        txtPromotionPrice.Text = ""
        chkUseWholesalePrice.Checked = False
        txtWholesaleMinQty.Text = ""
        txtStockQty.Text = ""
        txtBaseUnitName.Text = "ชิ้น"
        txtImagePath.Text = ""
        txtProductDescription.Text = ""
        txtSupplierName.Text = ""
        btnSave.Text = "บันทึกสินค้า"
        ClearUnitForm()
        LoadProductUnits(Nothing)
    End Sub

    Private Sub ShowAlert(icon As String, title As String, message As String)
        Dim script = "window.addEventListener('load', function () {" &
            "if (window.Swal) {" &
            "Swal.fire({ icon: '" & JsString(icon) & "', title: '" & JsString(title) & "', text: '" & JsString(message) & "', confirmButtonText: 'ตกลง' });" &
            "} else {" &
            "alert('" & JsString(title) & "\n" & JsString(message) & "');" &
            "}" &
            "});"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), Guid.NewGuid().ToString("N"), script, True)
    End Sub

    Private Sub OpenSupplierModal()
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "openSupplierModal", "openSupplierModal();", True)
    End Sub

    Private Function JsString(value As String) As String
        Return System.Web.HttpUtility.JavaScriptStringEncode(value)
    End Function
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - Products</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <script src="https://cdn.jsdelivr.net/npm/sweetalert2@11"></script>
    <style>
        body { font-family: "Noto Sans Thai", sans-serif; margin: 0; background: #f4f6f8; color: #1f2933; }
        header { background: #12355b; color: white; padding: 18px 28px; }
        main { max-width: 1240px; margin: 24px auto; padding: 0 16px; }
        a { color: #1f7a8c; }
        .panel { background: white; border: 1px solid #d9e2ec; border-radius: 6px; padding: 18px; margin-bottom: 18px; }
        .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 12px; }
        .wide { grid-column: 1 / -1; }
        .product-name-field { grid-column: span 2; }
        .supplier-field { grid-column: span 2; }
        label { display: block; margin-bottom: 6px; }
        input[type=text], input[type=number], textarea { width: 100%; min-height: 36px; padding: 9px; border: 1px solid #bcccdc; border-radius: 4px; box-sizing: border-box; font-family: Arial, sans-serif; }
        input[readonly] { background: #eef2f6; }
        input[type=checkbox] { width: 18px; height: 18px; vertical-align: middle; }
        textarea { min-height: 70px; resize: vertical; }
        .button { margin-top: 14px; padding: 10px 14px; background: #1f7a8c; color: white; border: 0; border-radius: 4px; cursor: pointer; }
        .secondary { background: #52606d; }
        .inline-row { display: flex; gap: 8px; align-items: stretch; }
        .inline-row input { flex: 1; }
        .inline-row .button { margin-top: 0; min-height: 36px; padding: 0 14px; display: inline-flex; align-items: center; justify-content: center; flex: 0 0 auto; }
        .supplier-search-row { max-width: 720px; }
        .preview { display: none; margin-top: 10px; max-width: 180px; max-height: 140px; border: 1px solid #d9e2ec; border-radius: 6px; object-fit: cover; }
        .table-wrap { overflow-x: auto; }
        table { width: 100%; border-collapse: collapse; background: white; min-width: 1080px; }
        th, td { padding: 10px; border: 1px solid #d9e2ec; text-align: left; }
        th { background: #e8eef3; }
        .message { color: #176c2c; margin-left: 10px; }
        .modal-backdrop { display: none; position: fixed; inset: 0; background: rgba(15, 23, 42, 0.45); z-index: 20; align-items: center; justify-content: center; padding: 18px; }
        .modal-backdrop.is-open { display: flex; }
        .modal { width: min(520px, 100%); background: white; border-radius: 6px; border: 1px solid #d9e2ec; box-shadow: 0 18px 50px rgba(15, 23, 42, 0.25); }
        .modal header { background: #12355b; color: white; padding: 14px 18px; border-radius: 6px 6px 0 0; }
        .modal-body { padding: 16px 18px; max-height: 360px; overflow: auto; }
        .supplier-grid { min-width: 0; }
        .supplier-grid table { min-width: 0; }
        .supplier-grid input[type=submit] { padding: 7px 12px; background: #1f7a8c; color: white; border: 0; border-radius: 4px; cursor: pointer; }
        .modal-actions { padding: 0 18px 18px; text-align: right; }
        .unit-title { display: flex; flex-wrap: wrap; gap: 10px; align-items: baseline; justify-content: space-between; margin-bottom: 12px; }
        .unit-title h2 { margin: 0; font-size: 22px; }
        .hint { color: #52606d; font-size: 14px; }
        .unit-grid table { min-width: 860px; }
        .unit-actions input[type=submit] { margin: 2px; padding: 7px 10px; border: 0; border-radius: 4px; background: #1f7a8c; color: white; cursor: pointer; }
        .unit-actions input[value="ลบ"] { background: #b00020; }
    </style>
</head>
<body>
    <form id="form1" runat="server" enctype="multipart/form-data">
        <asp:ScriptManager ID="ScriptManager1" runat="server" />
        <header><h1>จัดการสินค้า</h1></header>
        <main>
            <p><a href="Default.aspx">กลับหน้าหลัก</a></p>
            <div class="panel">
                <asp:HiddenField ID="hidProductId" runat="server" />
                <asp:HiddenField ID="hidImagePath" runat="server" />
                <div class="grid">
                    <div>
                        <label>บาร์โค้ด</label>
                        <asp:TextBox ID="txtBarcode" runat="server" />
                    </div>
                    <div class="product-name-field">
                        <label>ชื่อสินค้า</label>
                        <asp:TextBox ID="txtProductName" runat="server" />
                    </div>
                    <div>
                        <label>ราคาขายส่ง</label>
                        <asp:TextBox ID="txtWholesalePrice" runat="server" CssClass="money-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>ราคาขายหน้าร้าน</label>
                        <asp:TextBox ID="txtRetailPrice" runat="server" CssClass="money-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>ราคาพิเศษ</label>
                        <asp:TextBox ID="txtSpecialPrice" runat="server" CssClass="money-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>ราคาทุน</label>
                        <asp:TextBox ID="txtCostPrice" runat="server" CssClass="money-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>จำนวนโปรโมชัน</label>
                        <asp:TextBox ID="txtPromotionQty" runat="server" CssClass="number-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>ราคาโปรโมชัน</label>
                        <asp:TextBox ID="txtPromotionPrice" runat="server" CssClass="money-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>ใช้ราคาส่ง</label>
                        <asp:CheckBox ID="chkUseWholesalePrice" runat="server" Text=" เมื่อถึงจำนวนขั้นต่ำ" />
                    </div>
                    <div>
                        <label>จำนวนขั้นต่ำราคาส่ง</label>
                        <asp:TextBox ID="txtWholesaleMinQty" runat="server" CssClass="number-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>จำนวนสต็อก</label>
                        <asp:TextBox ID="txtStockQty" runat="server" CssClass="number-input" TextMode="Number" />
                    </div>
                    <div>
                        <label>หน่วยฐาน</label>
                        <asp:TextBox ID="txtBaseUnitName" runat="server" placeholder="เช่น ชิ้น, ขวด, ซอง" />
                    </div>
                    <div class="supplier-field">
                        <label>ผู้จำหน่าย</label>
                        <div class="inline-row">
                            <asp:TextBox ID="txtSupplierName" runat="server" ReadOnly="true" />
                            <button type="button" class="button" onclick="openSupplierModal()">เลือก</button>
                        </div>
                    </div>
                    <div class="wide">
                        <label>รูปภาพ</label>
                        <asp:FileUpload ID="fuProductImage" runat="server" onchange="previewProductImage(this)" />
                        <asp:TextBox ID="txtImagePath" runat="server" ReadOnly="true" />
                        <img id="imgPreview" class="preview" alt="Product preview" />
                    </div>
                    <div class="wide">
                        <label>ลักษณะสินค้า (ไม่บังคับกรอก)</label>
                        <asp:TextBox ID="txtProductDescription" runat="server" TextMode="MultiLine" />
                    </div>
                </div>
                <asp:Button ID="btnSave" runat="server" Text="บันทึกสินค้า" CssClass="button" OnClick="btnSave_Click" />
                <asp:Button ID="btnClear" runat="server" Text="ล้างฟอร์ม" CssClass="button secondary" OnClick="btnClear_Click" CausesValidation="false" />
                <asp:Label ID="lblMessage" runat="server" CssClass="message" />
            </div>
            <div class="panel">
                <div class="unit-title">
                    <h2>หน่วยสินค้า</h2>
                    <asp:Label ID="lblUnitProductName" runat="server" CssClass="hint" />
                </div>
                <asp:HiddenField ID="hidUnitProductId" runat="server" />
                <div class="grid">
                    <div>
                        <label>ชื่อหน่วย</label>
                        <asp:TextBox ID="txtUnitName" runat="server" placeholder="เช่น โหล, ลัง" />
                    </div>
                    <div>
                        <label>บาร์โค้ดหน่วยนี้</label>
                        <asp:TextBox ID="txtUnitBarcode" runat="server" />
                    </div>
                    <div>
                        <label>เท่ากับกี่หน่วยฐาน</label>
                        <asp:TextBox ID="txtUnitBaseQty" runat="server" TextMode="Number" placeholder="เช่น 12" />
                    </div>
                    <div>
                        <label>ราคาซื้อต่อหน่วยนี้</label>
                        <asp:TextBox ID="txtUnitPurchasePrice" runat="server" TextMode="Number" Text="0.00" />
                    </div>
                    <div>
                        <label>ราคาขายต่อหน่วยนี้</label>
                        <asp:TextBox ID="txtUnitSalePrice" runat="server" TextMode="Number" Text="0.00" />
                    </div>
                    <div>
                        <label>ค่าเริ่มต้น</label>
                        <asp:CheckBox ID="chkUnitPurchaseDefault" runat="server" Text=" รับสินค้าเข้า" />
                        <asp:CheckBox ID="chkUnitSaleDefault" runat="server" Text=" ขาย POS" />
                    </div>
                </div>
                <asp:Button ID="btnSaveUnit" runat="server" Text="เพิ่มหน่วยสินค้า" CssClass="button" OnClick="btnSaveUnit_Click" CausesValidation="false" />
                <div class="table-wrap unit-grid" style="margin-top: 14px;">
                    <asp:GridView ID="gvProductUnits" runat="server" AutoGenerateColumns="False" OnRowCommand="gvProductUnits_RowCommand">
                        <Columns>
                            <asp:BoundField DataField="UnitName" HeaderText="หน่วย" />
                            <asp:BoundField DataField="Barcode" HeaderText="บาร์โค้ด" />
                            <asp:BoundField DataField="BaseQty" HeaderText="ตัวคูณหน่วยฐาน" />
                            <asp:BoundField DataField="PurchasePrice" HeaderText="ราคาซื้อ" DataFormatString="{0:N2}" />
                            <asp:BoundField DataField="SalePrice" HeaderText="ราคาขาย" DataFormatString="{0:N2}" />
                            <asp:CheckBoxField DataField="IsBaseUnit" HeaderText="หน่วยฐาน" />
                            <asp:CheckBoxField DataField="IsPurchaseDefault" HeaderText="รับเข้าเริ่มต้น" />
                            <asp:CheckBoxField DataField="IsSaleDefault" HeaderText="ขายเริ่มต้น" />
                            <asp:TemplateField HeaderText="จัดการ" ItemStyle-CssClass="unit-actions">
                                <ItemTemplate>
                                    <asp:Button ID="btnDefaultPurchaseUnit" runat="server" Text="รับเข้า" CommandName="DefaultPurchaseUnit" CommandArgument='<%# Eval("ProductUnitId") %>' CausesValidation="false" />
                                    <asp:Button ID="btnDefaultSaleUnit" runat="server" Text="ขาย" CommandName="DefaultSaleUnit" CommandArgument='<%# Eval("ProductUnitId") %>' CausesValidation="false" />
                                    <asp:Button ID="btnDeleteUnit" runat="server" Text="ลบ" CommandName="DeleteUnit" CommandArgument='<%# Eval("ProductUnitId") %>' CausesValidation="false" OnClientClick="return confirm('ยืนยันการลบหน่วยสินค้านี้?');" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                        <EmptyDataTemplate>
                            เลือกสินค้าก่อนเพื่อแสดงหน่วยสินค้า
                        </EmptyDataTemplate>
                    </asp:GridView>
                </div>
            </div>
            <div class="table-wrap">
                <asp:GridView ID="gvProducts" runat="server" AutoGenerateColumns="False" OnRowCommand="gvProducts_RowCommand">
                    <Columns>
                        <asp:BoundField DataField="ProductId" HeaderText="ID" />
                        <asp:BoundField DataField="ProductName" HeaderText="สินค้า" />
                        <asp:BoundField DataField="Barcode" HeaderText="บาร์โค้ด" />
                        <asp:BoundField DataField="WholesalePrice" HeaderText="ขายส่ง" DataFormatString="{0:N2}" />
                        <asp:BoundField DataField="RetailPrice" HeaderText="หน้าร้าน" DataFormatString="{0:N2}" />
                        <asp:BoundField DataField="SpecialPrice" HeaderText="พิเศษ" DataFormatString="{0:N2}" />
                        <asp:BoundField DataField="CostPrice" HeaderText="ทุน" DataFormatString="{0:N2}" />
                        <asp:BoundField DataField="PromotionQty" HeaderText="โปรฯ จำนวน" />
                        <asp:BoundField DataField="PromotionPrice" HeaderText="โปรฯ ราคา" DataFormatString="{0:N2}" />
                        <asp:CheckBoxField DataField="UseWholesalePrice" HeaderText="ใช้ราคาส่ง" />
                        <asp:BoundField DataField="WholesaleMinQty" HeaderText="ขั้นต่ำส่ง" />
                        <asp:BoundField DataField="StockQty" HeaderText="สต็อก" />
                        <asp:BoundField DataField="BaseUnitName" HeaderText="หน่วยฐาน" />
                        <asp:BoundField DataField="SupplierName" HeaderText="ผู้จำหน่าย" />
                        <asp:CheckBoxField DataField="IsActive" HeaderText="ใช้งาน" />
                        <asp:TemplateField>
                            <ItemTemplate>
                                <asp:Button ID="btnEdit" runat="server" Text="แก้ไข" CommandName="EditProduct" CommandArgument='<%# Eval("ProductId") %>' />
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:TemplateField>
                            <ItemTemplate>
                                <asp:Button ID="btnToggle" runat="server" Text="เปิด/ปิด" CommandName="ToggleProduct" CommandArgument='<%# Eval("ProductId") %>' />
                            </ItemTemplate>
                        </asp:TemplateField>
                        <asp:TemplateField>
                            <ItemTemplate>
                                <asp:Button ID="btnDelete" runat="server" Text="ลบ" CommandName="DeleteProduct" CommandArgument='<%# Eval("ProductId") %>' OnClientClick="return confirmDeleteProduct(this);" />
                            </ItemTemplate>
                        </asp:TemplateField>
                    </Columns>
                </asp:GridView>
            </div>
        </main>

        <div id="supplierModal" class="modal-backdrop" onclick="closeSupplierModal(event)">
            <div class="modal" onclick="event.stopPropagation()">
                <header><strong>เลือกผู้จำหน่าย</strong></header>
                <div class="modal-body">
                    <label>ค้นหาผู้จำหน่าย</label>
                    <div class="inline-row supplier-search-row" style="margin-bottom: 14px;">
                        <asp:TextBox ID="txtSupplierSearch" runat="server" />
                        <asp:Button ID="btnSearchSupplier" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnSearchSupplier_Click" CausesValidation="false" />
                    </div>
                    <div class="supplier-grid">
                        <asp:GridView ID="gvSuppliers" runat="server" AutoGenerateColumns="False" OnRowCommand="gvSuppliers_RowCommand">
                            <Columns>
                                <asp:BoundField DataField="SupplierCode" HeaderText="รหัส" />
                                <asp:BoundField DataField="SupplierName" HeaderText="ผู้จำหน่าย" />
                                <asp:BoundField DataField="ContactName" HeaderText="ผู้ติดต่อ" />
                                <asp:BoundField DataField="Phone" HeaderText="โทรศัพท์" />
                                <asp:TemplateField HeaderText="เลือก">
                                    <ItemTemplate>
                                        <asp:Button ID="btnSelectSupplier" runat="server" Text="เลือก" CommandName="SelectSupplier" CommandArgument='<%# Eval("SupplierName") %>' CausesValidation="false" />
                                    </ItemTemplate>
                                </asp:TemplateField>
                            </Columns>
                            <EmptyDataTemplate>
                                ไม่พบผู้จำหน่าย
                            </EmptyDataTemplate>
                        </asp:GridView>
                    </div>
                </div>
                <div class="modal-actions">
                    <button type="button" class="button secondary" onclick="closeSupplierModal()">ปิด</button>
                </div>
            </div>
        </div>
    </form>
    <script>
        function showSaveAlert(icon, title, text) {
            if (window.Swal) {
                Swal.fire({ icon: icon, title: title, text: text, confirmButtonText: 'ตกลง' });
            } else {
                alert(title + '\n' + text);
            }
        }

        function confirmDeleteProduct(button) {
            if (!window.Swal) {
                return confirm('ยืนยันการลบข้อมูลสินค้า?');
            }

            Swal.fire({
                icon: 'warning',
                title: 'ยืนยันการลบ',
                text: 'ต้องการลบข้อมูลสินค้านี้หรือไม่?',
                showCancelButton: true,
                confirmButtonText: 'ลบข้อมูล',
                cancelButtonText: 'ยกเลิก',
                confirmButtonColor: '#b00020'
            }).then(function (result) {
                if (result.isConfirmed) {
                    button.onclick = null;
                    button.click();
                }
            });

            return false;
        }

        function openSupplierModal() {
            document.getElementById('supplierModal').classList.add('is-open');
        }

        function closeSupplierModal(event) {
            if (!event || event.target.id === 'supplierModal') {
                document.getElementById('supplierModal').classList.remove('is-open');
            }
        }

        function selectSupplier(name) {
            document.getElementById('<%= txtSupplierName.ClientID %>').value = name;
            closeSupplierModal();
        }

        function selectManualSupplier() {
            var value = document.getElementById('supplierManual').value.trim();
            if (value) {
                selectSupplier(value);
            }
        }

        function previewProductImage(input) {
            var preview = document.getElementById('imgPreview');
            var pathBox = document.getElementById('<%= txtImagePath.ClientID %>');
            if (!input.files || !input.files[0]) {
                preview.style.display = 'none';
                return;
            }

            pathBox.value = input.files[0].name;
            var reader = new FileReader();
            reader.onload = function (e) {
                preview.src = e.target.result;
                preview.style.display = 'block';
            };
            reader.readAsDataURL(input.files[0]);
        }

        document.querySelectorAll('.money-input').forEach(function (input) {
            input.setAttribute('min', '0');
            input.setAttribute('step', '0.01');
            input.setAttribute('inputmode', 'decimal');
            input.addEventListener('input', function () {
                this.value = this.value.replace(/[^0-9.]/g, '').replace(/(\..*)\./g, '$1');
            });
        });

        document.querySelectorAll('.number-input').forEach(function (input) {
            input.setAttribute('min', '0');
            input.setAttribute('step', '1');
            input.setAttribute('inputmode', 'numeric');
            input.addEventListener('input', function () {
                this.value = this.value.replace(/[^0-9]/g, '');
            });
        });

        (function showExistingImage() {
            var imagePath = document.getElementById('<%= hidImagePath.ClientID %>').value;
            var preview = document.getElementById('imgPreview');
            if (imagePath) {
                preview.src = imagePath;
                preview.style.display = 'block';
            }
        })();
    </script>
</body>
</html>


