<%@ Page Language="VB" ResponseEncoding="utf-8" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Globalization" %>
<%@ Import Namespace="System.Web.UI.WebControls" %>

<!DOCTYPE html>
<script runat="server">
    Private Property ReceiveCart As DataTable
        Get
            If Session("ReceiveCart") Is Nothing Then
                Dim table As New DataTable()
                table.Columns.Add("ProductId", GetType(Integer))
                table.Columns.Add("Barcode", GetType(String))
                table.Columns.Add("ProductName", GetType(String))
                table.Columns.Add("UnitName", GetType(String))
                table.Columns.Add("BaseQty", GetType(Integer))
                table.Columns.Add("Qty", GetType(Integer))
                table.Columns.Add("BaseStockQty", GetType(Integer))
                table.Columns.Add("CostPrice", GetType(Decimal))
                table.Columns.Add("LineTotal", GetType(Decimal))
                Session("ReceiveCart") = table
            End If
            Return DirectCast(Session("ReceiveCart"), DataTable)
        End Get
        Set(value As DataTable)
            Session("ReceiveCart") = value
        End Set
    End Property

    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Session("UserName") Is Nothing Then
            Response.Redirect("Login.aspx")
        End If

        If Not IsPostBack Then
            txtReceiptDate.Text = ThaiDateText(DateTime.Today)
            txtQty.Text = "1"
            txtCostPrice.Text = "0.00"
            txtDiscountAmount.Text = "0.00"
            LoadSuppliers()
            LoadProducts()
            BindCart()
            LoadRecentReceipts()
        End If
    End Sub

    Private Sub LoadSuppliers(Optional keyword As String = "")
        Dim sql = "SELECT SupplierId, SupplierCode, SupplierName, ContactName, Phone FROM Suppliers WHERE IsActive = 1"
        If Not String.IsNullOrWhiteSpace(keyword) Then
            sql &= " AND (SupplierCode LIKE @Keyword OR SupplierName LIKE @Keyword OR Phone LIKE @Keyword)"
            gvSuppliers.DataSource = Db.GetDataTable(sql & " ORDER BY SupplierName", New SqlParameter("@Keyword", "%" & keyword.Trim() & "%"))
        Else
            gvSuppliers.DataSource = Db.GetDataTable(sql & " ORDER BY SupplierName")
        End If
        gvSuppliers.DataBind()
    End Sub

    Private Sub LoadProducts(Optional keyword As String = "")
        Dim sql = "SELECT u.ProductUnitId, p.ProductId, ISNULL(u.Barcode, p.Barcode) AS Barcode, p.ProductName, u.UnitName, u.BaseQty, CASE WHEN u.PurchasePrice > 0 THEN u.PurchasePrice ELSE p.CostPrice * u.BaseQty END AS CostPrice, p.StockQty FROM Products p INNER JOIN ProductUnits u ON u.ProductId = p.ProductId AND u.IsActive = 1 WHERE p.IsActive = 1"
        If Not String.IsNullOrWhiteSpace(keyword) Then
            sql &= " AND (ISNULL(u.Barcode, p.Barcode) LIKE @Keyword OR p.ProductName LIKE @Keyword OR u.UnitName LIKE @Keyword)"
            gvProducts.DataSource = Db.GetDataTable(sql & " ORDER BY p.ProductName, u.BaseQty", New SqlParameter("@Keyword", "%" & keyword.Trim() & "%"))
        Else
            gvProducts.DataSource = Db.GetDataTable(sql & " ORDER BY p.ProductName, u.BaseQty")
        End If
        gvProducts.DataBind()
    End Sub

    Protected Sub btnSearchSupplier_Click(sender As Object, e As EventArgs)
        LoadSuppliers(txtSupplierSearch.Text)
        OpenModal("supplierModal")
    End Sub

    Protected Sub gvSuppliers_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "SelectSupplier" Then
            Dim args = Convert.ToString(e.CommandArgument).Split("|"c)
            hidSupplierId.Value = args(0)
            txtSupplierName.Text = args(1)
            CloseModal("supplierModal")
        End If
    End Sub

    Protected Sub btnSearchProduct_Click(sender As Object, e As EventArgs)
        LoadProducts(txtProductSearch.Text)
        OpenModal("productModal")
    End Sub

    Protected Sub gvProducts_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "SelectProduct" Then
            SetSelectedUnit(Convert.ToInt32(e.CommandArgument))
            CloseModal("productModal")
        End If
    End Sub

    Protected Sub btnFindBarcode_Click(sender As Object, e As EventArgs)
        Dim barcode = txtBarcode.Text.Trim()
        If barcode = "" Then
            ShowMessage("กรุณาป้อนบาร์โค้ด", True)
            Return
        End If

        Dim table = Db.GetDataTable("SELECT TOP 1 u.ProductUnitId FROM ProductUnits u INNER JOIN Products p ON p.ProductId = u.ProductId WHERE p.IsActive = 1 AND u.IsActive = 1 AND (u.Barcode = @Barcode OR p.Barcode = @Barcode) ORDER BY u.IsBaseUnit DESC", New SqlParameter("@Barcode", barcode))
        If table.Rows.Count = 0 Then
            ShowMessage("ไม่พบสินค้า", True)
            Return
        End If
        SetSelectedUnit(Convert.ToInt32(table.Rows(0)("ProductUnitId")))
    End Sub

    Private Sub SetSelectedUnit(productUnitId As Integer)
        Dim table = Db.GetDataTable("SELECT u.ProductUnitId, p.ProductId, ISNULL(u.Barcode, p.Barcode) AS Barcode, p.ProductName, u.UnitName, u.BaseQty, CASE WHEN u.PurchasePrice > 0 THEN u.PurchasePrice ELSE p.CostPrice * u.BaseQty END AS CostPrice FROM ProductUnits u INNER JOIN Products p ON p.ProductId = u.ProductId WHERE u.ProductUnitId = @ProductUnitId",
            New SqlParameter("@ProductUnitId", productUnitId))
        If table.Rows.Count = 0 Then
            ShowMessage("ไม่พบสินค้า", True)
            Return
        End If

        Dim row = table.Rows(0)
        hidProductId.Value = Convert.ToString(row("ProductId"))
        hidBaseQty.Value = Convert.ToString(row("BaseQty"))
        txtUnitName.Text = Convert.ToString(row("UnitName"))
        txtBarcode.Text = Convert.ToString(row("Barcode"))
        txtProductName.Text = Convert.ToString(row("ProductName"))
        txtCostPrice.Text = Convert.ToDecimal(row("CostPrice")).ToString("N2")
        txtQty.Focus()
        ShowMessage("", False)
    End Sub

    Protected Sub btnAddItem_Click(sender As Object, e As EventArgs)
        Dim productId As Integer
        Dim qty As Integer
        Dim costPrice As Decimal
        Dim baseQty As Integer

        If Not Integer.TryParse(hidProductId.Value, productId) Then
            ShowMessage("กรุณาเลือกสินค้า", True)
            Return
        End If
        If Not Integer.TryParse(txtQty.Text, qty) OrElse qty <= 0 Then
            ShowMessage("จำนวนต้องมากกว่า 0", True)
            Return
        End If
        If Not Decimal.TryParse(txtCostPrice.Text, costPrice) OrElse costPrice < 0D Then
            ShowMessage("ราคาทุนไม่ถูกต้อง", True)
            Return
        End If
        If Not Integer.TryParse(hidBaseQty.Value, baseQty) OrElse baseQty <= 0 Then
            baseQty = 1
        End If

        Dim rows = ReceiveCart.Select("ProductId = " & productId & " AND UnitName = '" & txtUnitName.Text.Replace("'", "''") & "'")
        If rows.Length > 0 Then
            rows(0)("Qty") = Convert.ToInt32(rows(0)("Qty")) + qty
            rows(0)("BaseStockQty") = Convert.ToInt32(rows(0)("Qty")) * baseQty
            rows(0)("CostPrice") = costPrice
            rows(0)("LineTotal") = Convert.ToInt32(rows(0)("Qty")) * costPrice
        Else
            Dim row = ReceiveCart.NewRow()
            row("ProductId") = productId
            row("Barcode") = txtBarcode.Text.Trim()
            row("ProductName") = txtProductName.Text.Trim()
            row("UnitName") = txtUnitName.Text.Trim()
            row("BaseQty") = baseQty
            row("Qty") = qty
            row("BaseStockQty") = qty * baseQty
            row("CostPrice") = costPrice
            row("LineTotal") = qty * costPrice
            ReceiveCart.Rows.Add(row)
        End If

        ClearProductEntry()
        BindCart()
        ShowMessage("เพิ่มรายการรับสินค้าแล้ว", False)
    End Sub

    Protected Sub gvCart_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "RemoveItem" Then
            Dim productId = Convert.ToInt32(e.CommandArgument)
            For Each row As DataRow In ReceiveCart.Select("ProductId = " & productId)
                ReceiveCart.Rows.Remove(row)
            Next
            BindCart()
        End If
    End Sub

    Protected Sub txtDiscountAmount_TextChanged(sender As Object, e As EventArgs)
        BindCart()
    End Sub

    Private Sub BindCart()
        gvCart.DataSource = ReceiveCart
        gvCart.DataBind()

        Dim gross = GetGrossAmount()
        Dim discount = GetDiscountAmount(gross)
        Dim net = gross - discount
        If net < 0D Then net = 0D

        lblGrossAmount.Text = gross.ToString("N2")
        lblDiscountAmount.Text = discount.ToString("N2")
        lblNetAmount.Text = net.ToString("N2")
    End Sub

    Private Function GetGrossAmount() As Decimal
        Dim total As Decimal = 0D
        For Each row As DataRow In ReceiveCart.Rows
            total += Convert.ToDecimal(row("LineTotal"))
        Next
        Return total
    End Function

    Private Function GetDiscountAmount(gross As Decimal) As Decimal
        Dim discount As Decimal
        If Not Decimal.TryParse(txtDiscountAmount.Text, discount) OrElse discount < 0D Then
            Return 0D
        End If
        If discount > gross Then
            Return gross
        End If
        Return discount
    End Function

    Protected Sub btnSave_Click(sender As Object, e As EventArgs)
        Dim supplierId As Integer
        Dim receiptDate As DateTime
        Dim creditDays As Integer

        If Not Integer.TryParse(hidSupplierId.Value, supplierId) Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "กรุณาเลือกผู้จำหน่าย")
            Return
        End If
        If ReceiveCart.Rows.Count = 0 Then
            ShowAlert("error", "บันทึกไม่สำเร็จ", "กรุณาเพิ่มรายการสินค้า")
            Return
        End If
        receiptDate = ParseSqlDateOrToday(txtReceiptDate.Text)
        If Not Integer.TryParse(txtCreditDays.Text, creditDays) OrElse creditDays < 0 Then
            creditDays = 0
        End If

        Dim gross = GetGrossAmount()
        Dim discount = GetDiscountAmount(gross)
        Dim net = gross - discount
        Dim isCredit = ddlPaymentType.SelectedValue = "เครดิต"
        Dim dueDate As Object = If(isCredit, CType(EnsureSqlDate(receiptDate.AddDays(creditDays)), Object), DBNull.Value)
        Dim paidAmount = If(isCredit, 0D, net)

        Using conn = Db.GetConnection()
            conn.Open()
            Using tran = conn.BeginTransaction()
                Try
                    Dim receiptNo = GenerateNo(conn, tran, "PurchaseReceipts", "ReceiptNo", "RCV", receiptDate)
                    Dim receiptId As Integer

                    Using cmd As New SqlCommand("INSERT INTO PurchaseReceipts(ReceiptNo, ReceiptDate, SupplierId, SupplierName, PaymentType, CreditDays, DueDate, GrossAmount, DiscountAmount, NetAmount, PaidAmount, Remark, CreatedBy) OUTPUT INSERTED.PurchaseReceiptId VALUES(@ReceiptNo, @ReceiptDate, @SupplierId, @SupplierName, @PaymentType, @CreditDays, @DueDate, @GrossAmount, @DiscountAmount, @NetAmount, @PaidAmount, @Remark, @CreatedBy)", conn, tran)
                        cmd.Parameters.AddWithValue("@ReceiptNo", receiptNo)
                        cmd.Parameters.AddWithValue("@ReceiptDate", receiptDate)
                        cmd.Parameters.AddWithValue("@SupplierId", supplierId)
                        cmd.Parameters.AddWithValue("@SupplierName", txtSupplierName.Text.Trim())
                        cmd.Parameters.AddWithValue("@PaymentType", ddlPaymentType.SelectedValue)
                        cmd.Parameters.AddWithValue("@CreditDays", creditDays)
                        cmd.Parameters.AddWithValue("@DueDate", dueDate)
                        cmd.Parameters.AddWithValue("@GrossAmount", gross)
                        cmd.Parameters.AddWithValue("@DiscountAmount", discount)
                        cmd.Parameters.AddWithValue("@NetAmount", net)
                        cmd.Parameters.AddWithValue("@PaidAmount", paidAmount)
                        cmd.Parameters.AddWithValue("@Remark", NullIfBlank(txtRemark.Text))
                        cmd.Parameters.AddWithValue("@CreatedBy", Convert.ToString(Session("UserName")))
                        receiptId = Convert.ToInt32(cmd.ExecuteScalar())
                    End Using

                    For Each row As DataRow In ReceiveCart.Rows
                        Using cmd As New SqlCommand("INSERT INTO PurchaseReceiptItems(PurchaseReceiptId, ProductId, Qty, CostPrice, LineTotal) VALUES(@PurchaseReceiptId, @ProductId, @Qty, @CostPrice, @LineTotal)", conn, tran)
                            cmd.Parameters.AddWithValue("@PurchaseReceiptId", receiptId)
                            cmd.Parameters.AddWithValue("@ProductId", Convert.ToInt32(row("ProductId")))
                            cmd.Parameters.AddWithValue("@Qty", Convert.ToInt32(row("BaseStockQty")))
                            cmd.Parameters.AddWithValue("@CostPrice", Convert.ToDecimal(row("CostPrice")))
                            cmd.Parameters.AddWithValue("@LineTotal", Convert.ToDecimal(row("LineTotal")))
                            cmd.ExecuteNonQuery()
                        End Using

                        Using cmd As New SqlCommand("UPDATE Products SET StockQty = StockQty + @Qty, CostPrice = @CostPrice WHERE ProductId = @ProductId", conn, tran)
                            cmd.Parameters.AddWithValue("@Qty", Convert.ToInt32(row("BaseStockQty")))
                            cmd.Parameters.AddWithValue("@CostPrice", Convert.ToDecimal(row("CostPrice")) / Convert.ToInt32(row("BaseQty")))
                            cmd.Parameters.AddWithValue("@ProductId", Convert.ToInt32(row("ProductId")))
                            cmd.ExecuteNonQuery()
                        End Using
                    Next

                    If isCredit Then
                        Dim payableNo = GenerateNo(conn, tran, "SupplierPayables", "PayableNo", "AP", receiptDate)
                        Using cmd As New SqlCommand("INSERT INTO SupplierPayables(SupplierId, PurchaseReceiptId, PayableNo, PayableDate, DueDate, OriginalAmount, BalanceAmount, Remark, CreatedBy) VALUES(@SupplierId, @PurchaseReceiptId, @PayableNo, @PayableDate, @DueDate, @OriginalAmount, @BalanceAmount, @Remark, @CreatedBy)", conn, tran)
                            cmd.Parameters.AddWithValue("@SupplierId", supplierId)
                            cmd.Parameters.AddWithValue("@PurchaseReceiptId", receiptId)
                            cmd.Parameters.AddWithValue("@PayableNo", payableNo)
                            cmd.Parameters.AddWithValue("@PayableDate", receiptDate)
                            cmd.Parameters.AddWithValue("@DueDate", dueDate)
                            cmd.Parameters.AddWithValue("@OriginalAmount", net)
                            cmd.Parameters.AddWithValue("@BalanceAmount", net)
                            cmd.Parameters.AddWithValue("@Remark", "จากใบรับสินค้า " & receiptNo)
                            cmd.Parameters.AddWithValue("@CreatedBy", Convert.ToString(Session("UserName")))
                            cmd.ExecuteNonQuery()
                        End Using
                    End If

                    tran.Commit()
                    ReceiveCart = Nothing
                    ClearHeader()
                    BindCart()
                    LoadRecentReceipts()
                    ShowAlert("success", "บันทึกเรียบร้อย", "บันทึกใบรับสินค้า " & receiptNo & " เรียบร้อยแล้ว")
                Catch ex As Exception
                    tran.Rollback()
                    ShowAlert("error", "บันทึกไม่สำเร็จ", ex.Message)
                End Try
            End Using
        End Using
    End Sub

    Private Function GenerateNo(conn As SqlConnection, tran As SqlTransaction, tableName As String, columnName As String, prefix As String, docDate As DateTime) As String
        Dim dayPrefix = prefix & docDate.ToString("yyyyMMdd", CultureInfo.InvariantCulture) & "-"
        Using cmd As New SqlCommand("SELECT COUNT(*) FROM " & tableName & " WHERE " & columnName & " LIKE @Prefix", conn, tran)
            cmd.Parameters.AddWithValue("@Prefix", dayPrefix & "%")
            Dim nextNo = Convert.ToInt32(cmd.ExecuteScalar()) + 1
            Return dayPrefix & nextNo.ToString("0000")
        End Using
    End Function

    Private Function ParseSqlDateOrToday(value As String) As DateTime
        Dim parsed As DateTime
        Dim cleanValue = value.Trim()
        Dim slashParts = cleanValue.Split("/"c)

        If slashParts.Length = 3 Then
            Dim dayValue As Integer
            Dim monthValue As Integer
            Dim yearValue As Integer

            If Integer.TryParse(slashParts(0), dayValue) AndAlso Integer.TryParse(slashParts(1), monthValue) AndAlso Integer.TryParse(slashParts(2), yearValue) Then
                If yearValue > 2400 Then yearValue -= 543
                If yearValue >= 1753 AndAlso monthValue >= 1 AndAlso monthValue <= 12 AndAlso dayValue >= 1 Then
                    Try
                        Return EnsureSqlDate(New DateTime(yearValue, monthValue, dayValue))
                    Catch
                    End Try
                End If
            End If
        End If

        Dim formats = New String() {"yyyy-MM-dd", "dd/MM/yyyy", "d/M/yyyy", "MM/dd/yyyy", "M/d/yyyy"}

        If DateTime.TryParseExact(cleanValue, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, parsed) Then
            Return EnsureSqlDate(parsed)
        End If

        If DateTime.TryParse(value, CultureInfo.CurrentCulture, DateTimeStyles.None, parsed) Then
            Return EnsureSqlDate(parsed)
        End If

        Return DateTime.Today
    End Function

    Private Function ThaiDateText(value As DateTime) As String
        Return value.ToString("dd/MM/", CultureInfo.InvariantCulture) & (value.Year + 543).ToString(CultureInfo.InvariantCulture)
    End Function

    Private Function EnsureSqlDate(value As DateTime) As DateTime
        Dim minSqlDate = New DateTime(1753, 1, 1)
        If value < minSqlDate Then
            Return DateTime.Today
        End If
        Return value
    End Function

    Private Sub LoadRecentReceipts()
        gvRecent.DataSource = Db.GetDataTable("SELECT TOP 20 ReceiptNo, ReceiptDate, SupplierName, PaymentType, NetAmount, PaidAmount, Status FROM PurchaseReceipts ORDER BY PurchaseReceiptId DESC")
        gvRecent.DataBind()
    End Sub

    Protected Sub btnClear_Click(sender As Object, e As EventArgs)
        ReceiveCart = Nothing
        ClearHeader()
        BindCart()
    End Sub

    Private Sub ClearHeader()
        hidSupplierId.Value = ""
        txtSupplierName.Text = ""
        txtReceiptDate.Text = ThaiDateText(DateTime.Today)
        ddlPaymentType.SelectedValue = "เงินสด"
        txtCreditDays.Text = ""
        txtDiscountAmount.Text = "0.00"
        txtRemark.Text = ""
        ClearProductEntry()
    End Sub

    Private Sub ClearProductEntry()
        hidProductId.Value = ""
        hidBaseQty.Value = "1"
        txtBarcode.Text = ""
        txtProductName.Text = ""
        txtUnitName.Text = ""
        txtQty.Text = "1"
        txtCostPrice.Text = "0.00"
    End Sub

    Private Function NullIfBlank(value As String) As Object
        If String.IsNullOrWhiteSpace(value) Then Return DBNull.Value
        Return value.Trim()
    End Function

    Private Sub ShowMessage(message As String, isError As Boolean)
        lblMessage.Text = message
        lblMessage.CssClass = If(isError, "message error", "message")
    End Sub

    Private Sub ShowAlert(icon As String, title As String, message As String)
        ShowMessage(title & ": " & message, icon = "error")
        Dim script = "showAlert('" & Js(icon) & "','" & Js(title) & "','" & Js(message) & "');"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), Guid.NewGuid().ToString("N"), script, True)
    End Sub

    Private Sub OpenModal(id As String)
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "open" & id, "openModal('" & id & "');", True)
    End Sub

    Private Sub CloseModal(id As String)
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "close" & id, "closeModal('" & id & "');", True)
    End Sub

    Private Function Js(value As String) As String
        Return System.Web.HttpUtility.JavaScriptStringEncode(value)
    End Function
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - รับสินค้าเข้าสต๊อก</title>
    <script src="https://cdn.jsdelivr.net/npm/sweetalert2@11"></script>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <style>
        body { font-family: "Noto Sans Thai", sans-serif; margin: 0; background: #f4f6f8; color: #111827; }
        main { max-width: 1280px; margin: 22px auto; padding: 0 16px 40px; }
        a { color: #0f6c81; font-weight: 700; }
        h1 { margin: 12px 0 16px; }
        .panel { background: white; border: 1px solid #d8dee8; border-radius: 6px; padding: 16px; margin-top: 14px; box-shadow: 0 2px 6px rgba(15, 23, 42, 0.08); }
        .grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; align-items: end; }
        .wide { grid-column: span 2; }
        label { display: block; font-weight: 800; margin-bottom: 6px; }
        input[type=text], input[type=number], input[type=date], select, textarea { width: 100%; min-height: 38px; padding: 8px 10px; border: 1px solid #b9c6d6; border-radius: 4px; box-sizing: border-box; font-size: 15px; font-family: Tahoma, Arial, sans-serif; }
        input[readonly] { background: #f8fafc; }
        .date-wrap { position: relative; display: grid; grid-template-columns: minmax(0, 1fr) 42px; }
        .date-input { min-height: 42px !important; padding-right: 42px !important; background: linear-gradient(180deg, #ffffff, #f8fafc); border-color: #9fb3c8 !important; box-shadow: inset 0 1px 0 rgba(255,255,255,0.8), 0 1px 2px rgba(15,23,42,0.08); font-weight: 700; color: #111827; }
        .date-input:focus { outline: none; border-color: #168957 !important; box-shadow: 0 0 0 3px rgba(22,137,87,0.16), inset 0 1px 0 rgba(255,255,255,0.8); }
        .date-picker-button { width: 42px; min-height: 42px; border: 1px solid #9fb3c8; border-left: 0; border-radius: 0 4px 4px 0; background: #f8fafc; color: #0f6c81; font-size: 19px; cursor: pointer; }
        .date-picker-button:hover { background: #e8f4ef; color: #168957; }
        .date-wrap .date-input { border-radius: 4px 0 0 4px; }
        .date-picker-native { position: absolute; right: 0; bottom: 0; width: 1px; height: 1px; opacity: 0; pointer-events: none; }
        textarea { min-height: 72px; resize: vertical; }
        .inline-row { display: flex; gap: 8px; align-items: stretch; }
        .inline-row input { flex: 1; min-width: 0; }
        .button { min-height: 38px; padding: 0 14px; border: 0; border-radius: 5px; background: #168957; color: white; font-weight: 800; cursor: pointer; }
        .button.secondary { background: #0f6c81; }
        .button.danger { background: #dc3545; }
        .summary { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 10px; margin-top: 12px; }
        .summary-item { background: #111827; color: white; border-radius: 6px; padding: 12px; font-weight: 900; }
        .summary-item span { display: block; color: #ffc400; font-size: 24px; margin-top: 4px; }
        .table-wrap { overflow-x: auto; margin-top: 14px; }
        table { width: 100%; border-collapse: collapse; background: white; }
        th, td { padding: 9px; border: 1px solid #d8dee8; text-align: left; }
        th { background: #f8fafc; font-weight: 900; }
        tr:nth-child(even) td { background: #f3f4f6; }
        .num { text-align: right !important; white-space: nowrap; }
        .center { text-align: center !important; white-space: nowrap; }
        .message { display: block; margin-top: 10px; color: #168957; font-weight: 800; }
        .message.error { color: #dc3545; }
        .modal-backdrop { display: none; position: fixed; inset: 0; z-index: 50; background: rgba(15,23,42,0.52); padding: 24px; box-sizing: border-box; }
        .modal-backdrop.is-open { display: block; }
        .modal { max-width: 940px; margin: 0 auto; background: white; border-radius: 7px; overflow: hidden; box-shadow: 0 18px 44px rgba(0,0,0,0.28); }
        .modal header { background: #168957; color: white; padding: 14px 18px; font-size: 18px; font-weight: 900; display: flex; justify-content: space-between; align-items: center; }
        .modal-body { padding: 16px 18px; max-height: 68vh; overflow: auto; }
        .search-row { display: grid; grid-template-columns: minmax(0, 1fr) 120px; gap: 8px; margin-bottom: 12px; }
        .close { border: 0; background: transparent; color: white; font-size: 28px; line-height: 1; cursor: pointer; }
        @media (max-width: 900px) {
            .grid, .summary { grid-template-columns: 1fr 1fr; }
            .wide { grid-column: 1 / -1; }
        }
        @media (max-width: 640px) {
            .grid, .summary, .search-row { grid-template-columns: 1fr; }
            .inline-row { flex-direction: column; }
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <asp:ScriptManager ID="ScriptManager1" runat="server" />
        <main>
            <a href="Default.aspx">กลับหน้าหลัก</a>
            <h1>รับสินค้าเข้าสต๊อก</h1>
            <asp:HiddenField ID="hidSupplierId" runat="server" />
            <asp:HiddenField ID="hidProductId" runat="server" />
            <asp:HiddenField ID="hidBaseQty" runat="server" Value="1" />

            <section class="panel">
                <div class="grid">
                    <div class="wide">
                        <label>ผู้จำหน่าย</label>
                        <div class="inline-row">
                            <asp:TextBox ID="txtSupplierName" runat="server" ReadOnly="true" />
                            <button type="button" class="button" onclick="openModal('supplierModal')">เลือก</button>
                        </div>
                    </div>
                    <div>
                        <label>วันที่รับสินค้า</label>
                        <div class="date-wrap">
                            <asp:TextBox ID="txtReceiptDate" runat="server" CssClass="date-input" placeholder="26/06/2569" inputmode="numeric" />
                            <button type="button" class="date-picker-button" onclick="openReceiptDatePicker()" title="เลือกวันที่">โ–ฆ</button>
                            <input type="date" id="receiptDatePicker" class="date-picker-native" lang="th-TH" />
                        </div>
                    </div>
                    <div>
                        <label>ประเภทชำระ</label>
                        <asp:DropDownList ID="ddlPaymentType" runat="server">
                            <asp:ListItem Text="เงินสด" Value="เงินสด" />
                            <asp:ListItem Text="เงินโอน" Value="เงินโอน" />
                            <asp:ListItem Text="เครดิต" Value="เครดิต" />
                        </asp:DropDownList>
                    </div>
                    <div>
                        <label>เครดิตกี่วัน</label>
                        <asp:TextBox ID="txtCreditDays" runat="server" TextMode="Number" placeholder="เช่น 30" />
                    </div>
                    <div>
                        <label>ส่วนลดท้ายบิล</label>
                        <asp:TextBox ID="txtDiscountAmount" runat="server" AutoPostBack="true" OnTextChanged="txtDiscountAmount_TextChanged" />
                    </div>
                    <div class="wide">
                        <label>หมายเหตุ</label>
                        <asp:TextBox ID="txtRemark" runat="server" TextMode="MultiLine" />
                    </div>
                </div>
            </section>

            <section class="panel">
                <h2>เพิ่มรายการสินค้า</h2>
                <div class="grid">
                    <div>
                        <label>บาร์โค้ด</label>
                        <div class="inline-row">
                            <asp:TextBox ID="txtBarcode" runat="server" />
                            <asp:Button ID="btnFindBarcode" runat="server" Text="ค้น" CssClass="button secondary" OnClick="btnFindBarcode_Click" CausesValidation="false" />
                        </div>
                    </div>
                    <div class="wide">
                        <label>สินค้า</label>
                        <div class="inline-row">
                            <asp:TextBox ID="txtProductName" runat="server" ReadOnly="true" />
                            <button type="button" class="button" onclick="openModal('productModal')">ค้นหาสินค้า</button>
                        </div>
                    </div>
                    <div>
                        <label>จำนวนรับเข้า</label>
                        <asp:TextBox ID="txtQty" runat="server" TextMode="Number" />
                    </div>
                    <div>
                        <label>หน่วย</label>
                        <asp:TextBox ID="txtUnitName" runat="server" ReadOnly="true" />
                    </div>
                    <div>
                        <label>ราคาทุน</label>
                        <asp:TextBox ID="txtCostPrice" runat="server" />
                    </div>
                    <div>
                        <label>&nbsp;</label>
                        <asp:Button ID="btnAddItem" runat="server" Text="เพิ่มรายการ" CssClass="button" OnClick="btnAddItem_Click" CausesValidation="false" />
                    </div>
                </div>
                <asp:Label ID="lblMessage" runat="server" CssClass="message" />
            </section>

            <section class="panel">
                <h2>รายการรับสินค้า</h2>
                <div class="table-wrap">
                    <asp:GridView ID="gvCart" runat="server" AutoGenerateColumns="False" OnRowCommand="gvCart_RowCommand">
                        <Columns>
                            <asp:BoundField DataField="Barcode" HeaderText="บาร์โค้ด" />
                            <asp:BoundField DataField="ProductName" HeaderText="สินค้า" />
                            <asp:BoundField DataField="UnitName" HeaderText="หน่วย" />
                            <asp:BoundField DataField="Qty" HeaderText="จำนวน" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="BaseStockQty" HeaderText="เพิ่มสต๊อกฐาน" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="CostPrice" HeaderText="ราคาทุน" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="LineTotal" HeaderText="รวม" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:TemplateField HeaderText="ลบ" ItemStyle-CssClass="center" HeaderStyle-CssClass="center">
                                <ItemTemplate>
                                    <asp:Button ID="btnRemove" runat="server" Text="ลบ" CssClass="button danger" CommandName="RemoveItem" CommandArgument='<%# Eval("ProductId") %>' CausesValidation="false" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                        <EmptyDataTemplate>
                            <div style="padding: 14px;">ยังไม่มีรายการรับสินค้า</div>
                        </EmptyDataTemplate>
                    </asp:GridView>
                </div>
                <div class="summary">
                    <div class="summary-item">ยอดก่อนลด <span><asp:Label ID="lblGrossAmount" runat="server" /></span></div>
                    <div class="summary-item">ส่วนลด <span><asp:Label ID="lblDiscountAmount" runat="server" /></span></div>
                    <div class="summary-item">ยอดสุทธิ <span><asp:Label ID="lblNetAmount" runat="server" /></span></div>
                </div>
                <br />
                <asp:Button ID="btnSave" runat="server" Text="บันทึกใบรับสินค้า" CssClass="button" OnClick="btnSave_Click" />
                <asp:Button ID="btnClear" runat="server" Text="ล้างรายการ" CssClass="button secondary" OnClick="btnClear_Click" CausesValidation="false" />
            </section>

            <section class="panel">
                <h2>ใบรับสินค้าล่าสุด</h2>
                <div class="table-wrap">
                    <asp:GridView ID="gvRecent" runat="server" AutoGenerateColumns="False">
                        <Columns>
                            <asp:BoundField DataField="ReceiptNo" HeaderText="เลขที่เอกสาร" />
                            <asp:BoundField DataField="ReceiptDate" HeaderText="วันที่" DataFormatString="{0:dd/MM/yyyy HH:mm}" />
                            <asp:BoundField DataField="SupplierName" HeaderText="ผู้จำหน่าย" />
                            <asp:BoundField DataField="PaymentType" HeaderText="ชำระ" />
                            <asp:BoundField DataField="NetAmount" HeaderText="ยอดสุทธิ" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="PaidAmount" HeaderText="จ่ายแล้ว" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="Status" HeaderText="สถานะ" />
                        </Columns>
                    </asp:GridView>
                </div>
            </section>
        </main>

        <div id="supplierModal" class="modal-backdrop" onclick="closeModal('supplierModal')">
            <div class="modal" onclick="event.stopPropagation()">
                <header>เลือกผู้จำหน่าย <button type="button" class="close" onclick="closeModal('supplierModal')">&times;</button></header>
                <div class="modal-body">
                    <div class="search-row">
                        <asp:TextBox ID="txtSupplierSearch" runat="server" placeholder="ค้นหารหัส ชื่อ หรือเบอร์โทร..." />
                        <asp:Button ID="btnSearchSupplier" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnSearchSupplier_Click" CausesValidation="false" />
                    </div>
                    <asp:GridView ID="gvSuppliers" runat="server" AutoGenerateColumns="False" OnRowCommand="gvSuppliers_RowCommand">
                        <Columns>
                            <asp:BoundField DataField="SupplierCode" HeaderText="รหัส" />
                            <asp:BoundField DataField="SupplierName" HeaderText="ผู้จำหน่าย" />
                            <asp:BoundField DataField="ContactName" HeaderText="ผู้ติดต่อ" />
                            <asp:BoundField DataField="Phone" HeaderText="โทรศัพท์" />
                            <asp:TemplateField HeaderText="เลือก" ItemStyle-CssClass="center" HeaderStyle-CssClass="center">
                                <ItemTemplate>
                                    <asp:Button ID="btnSelectSupplier" runat="server" Text="เลือก" CssClass="button secondary" CommandName="SelectSupplier" CommandArgument='<%# Eval("SupplierId") & "|" & Eval("SupplierName") %>' CausesValidation="false" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                    </asp:GridView>
                </div>
            </div>
        </div>

        <div id="productModal" class="modal-backdrop" onclick="closeModal('productModal')">
            <div class="modal" onclick="event.stopPropagation()">
                <header>ค้นหาสินค้า <button type="button" class="close" onclick="closeModal('productModal')">&times;</button></header>
                <div class="modal-body">
                    <div class="search-row">
                        <asp:TextBox ID="txtProductSearch" runat="server" placeholder="ค้นหาบาร์โค้ดหรือชื่อสินค้า..." />
                        <asp:Button ID="btnSearchProduct" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnSearchProduct_Click" CausesValidation="false" />
                    </div>
                    <asp:GridView ID="gvProducts" runat="server" AutoGenerateColumns="False" OnRowCommand="gvProducts_RowCommand">
                        <Columns>
                            <asp:BoundField DataField="Barcode" HeaderText="บาร์โค้ด" />
                            <asp:BoundField DataField="ProductName" HeaderText="สินค้า" />
                            <asp:BoundField DataField="UnitName" HeaderText="หน่วย" />
                            <asp:BoundField DataField="BaseQty" HeaderText="ตัวคูณ" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="CostPrice" HeaderText="ราคาทุน" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:BoundField DataField="StockQty" HeaderText="คงเหลือ" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                            <asp:TemplateField HeaderText="เลือก" ItemStyle-CssClass="center" HeaderStyle-CssClass="center">
                                <ItemTemplate>
                                    <asp:Button ID="btnSelectProduct" runat="server" Text="เลือก" CssClass="button secondary" CommandName="SelectProduct" CommandArgument='<%# Eval("ProductUnitId") %>' CausesValidation="false" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                    </asp:GridView>
                </div>
            </div>
        </div>
    </form>
    <script>
        function openModal(id) { document.getElementById(id).classList.add('is-open'); }
        function closeModal(id) { document.getElementById(id).classList.remove('is-open'); }
        function pad2(value) { return String(value).padStart(2, '0'); }
        function formatThaiDate(date) {
            return pad2(date.getDate()) + '/' + pad2(date.getMonth() + 1) + '/' + (date.getFullYear() + 543);
        }
        function toIsoDate(date) {
            return date.getFullYear() + '-' + pad2(date.getMonth() + 1) + '-' + pad2(date.getDate());
        }
        function parseThaiDateText(value) {
            var parts = value.trim().split('/');
            if (parts.length !== 3) return null;
            var day = parseInt(parts[0], 10);
            var month = parseInt(parts[1], 10);
            var year = parseInt(parts[2], 10);
            if (!day || !month || !year) return null;
            if (year > 2400) year -= 543;
            var date = new Date(year, month - 1, day);
            if (date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) return null;
            return date;
        }
        function syncReceiptPickerFromText() {
            var textBox = document.getElementById('<%= txtReceiptDate.ClientID %>');
            var picker = document.getElementById('receiptDatePicker');
            var date = parseThaiDateText(textBox.value);
            if (date) picker.value = toIsoDate(date);
        }
        function openReceiptDatePicker() {
            var picker = document.getElementById('receiptDatePicker');
            syncReceiptPickerFromText();
            if (picker.showPicker) {
                picker.showPicker();
            } else {
                picker.click();
            }
        }
        function setupReceiptThaiDate() {
            var textBox = document.getElementById('<%= txtReceiptDate.ClientID %>');
            var picker = document.getElementById('receiptDatePicker');
            syncReceiptPickerFromText();
            picker.addEventListener('change', function () {
                if (!picker.value) return;
                var parts = picker.value.split('-');
                var date = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
                textBox.value = formatThaiDate(date);
            });
            textBox.addEventListener('blur', function () {
                var date = parseThaiDateText(textBox.value);
                if (date) {
                    textBox.value = formatThaiDate(date);
                    picker.value = toIsoDate(date);
                }
            });
        }
        function showAlert(icon, title, text) {
            if (window.Swal) {
                Swal.fire({ icon: icon, title: title, text: text, confirmButtonText: 'ตกลง' });
            } else {
                alert(title + '\n' + text);
            }
        }
        document.addEventListener('DOMContentLoaded', setupReceiptThaiDate);
    </script>
</body>
</html>


