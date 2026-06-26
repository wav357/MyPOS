<%@ Page Language="VB" ResponseEncoding="utf-8" %>
<%@ Import Namespace="System.Configuration" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Globalization" %>
<%@ Import Namespace="System.Linq" %>
<%@ Import Namespace="System.Text" %>
<%@ Import Namespace="System.Web.UI.WebControls" %>

<!DOCTYPE html>
<script runat="server">
    Private Property Cart As DataTable
        Get
            If Session("Cart") Is Nothing Then
                Dim table As New DataTable()
                table.Columns.Add("ProductId", GetType(Integer))
                table.Columns.Add("ProductName", GetType(String))
                table.Columns.Add("Price", GetType(Decimal))
                table.Columns.Add("Qty", GetType(Integer))
                table.Columns.Add("LineTotal", GetType(Decimal))
                table.Columns.Add("LineNo", GetType(Integer))
                table.Columns.Add("ProductUnitId", GetType(Integer))
                table.Columns.Add("UnitName", GetType(String))
                table.Columns.Add("BaseQty", GetType(Integer))
                table.Columns.Add("RetailPrice", GetType(Decimal))
                table.Columns.Add("WholesalePrice", GetType(Decimal))
                table.Columns.Add("SpecialPrice", GetType(Decimal))
                table.Columns.Add("PromotionQty", GetType(Integer))
                table.Columns.Add("PromotionPrice", GetType(Decimal))
                table.Columns.Add("UseWholesalePrice", GetType(Boolean))
                table.Columns.Add("WholesaleMinQty", GetType(Integer))
                Session("Cart") = table
            End If
            EnsureCartColumns(DirectCast(Session("Cart"), DataTable))
            Return DirectCast(Session("Cart"), DataTable)
        End Get
        Set(value As DataTable)
            Session("Cart") = value
        End Set
    End Property

    Private Sub EnsureCartColumns(table As DataTable)
        If Not table.Columns.Contains("RetailPrice") Then table.Columns.Add("RetailPrice", GetType(Decimal))
        If Not table.Columns.Contains("WholesalePrice") Then table.Columns.Add("WholesalePrice", GetType(Decimal))
        If Not table.Columns.Contains("SpecialPrice") Then table.Columns.Add("SpecialPrice", GetType(Decimal))
        If Not table.Columns.Contains("PromotionQty") Then table.Columns.Add("PromotionQty", GetType(Integer))
        If Not table.Columns.Contains("PromotionPrice") Then table.Columns.Add("PromotionPrice", GetType(Decimal))
        If Not table.Columns.Contains("UseWholesalePrice") Then table.Columns.Add("UseWholesalePrice", GetType(Boolean))
        If Not table.Columns.Contains("WholesaleMinQty") Then table.Columns.Add("WholesaleMinQty", GetType(Integer))
        If Not table.Columns.Contains("LineNo") Then table.Columns.Add("LineNo", GetType(Integer))
        If Not table.Columns.Contains("ProductUnitId") Then table.Columns.Add("ProductUnitId", GetType(Integer))
        If Not table.Columns.Contains("UnitName") Then table.Columns.Add("UnitName", GetType(String))
        If Not table.Columns.Contains("BaseQty") Then table.Columns.Add("BaseQty", GetType(Integer))

        For Each row As DataRow In table.Rows
            If row.IsNull("ProductUnitId") Then row("ProductUnitId") = 0
            If row.IsNull("UnitName") Then row("UnitName") = ""
            If row.IsNull("BaseQty") Then row("BaseQty") = 1
            If row.IsNull("RetailPrice") Then row("RetailPrice") = row("Price")
            If row.IsNull("WholesalePrice") Then row("WholesalePrice") = 0D
            If row.IsNull("SpecialPrice") Then row("SpecialPrice") = 0D
            If row.IsNull("PromotionQty") Then row("PromotionQty") = 0
            If row.IsNull("PromotionPrice") Then row("PromotionPrice") = 0D
            If row.IsNull("UseWholesalePrice") Then row("UseWholesalePrice") = False
            If row.IsNull("WholesaleMinQty") Then row("WholesaleMinQty") = 0
            If row.IsNull("LineNo") Then row("LineNo") = NextCartLineNo()
        Next
    End Sub

    Private Function NextCartLineNo() As Integer
        Dim value = If(Session("CartLineNo") Is Nothing, 0, Convert.ToInt32(Session("CartLineNo"))) + 1
        Session("CartLineNo") = value
        Return value
    End Function

    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Session("UserName") Is Nothing Then
            Response.Redirect("Login.aspx")
        End If

        lblTerminalCode.Text = GetTerminalCode()

        If Not IsPostBack Then
            txtQty.Text = "1"
            SetDefaultCustomer()
            LoadProductSearch()
            BindCart()
        End If
    End Sub

    Protected Sub btnFindCustomer_Click(sender As Object, e As EventArgs)
        Dim keyword = txtCustomerPhone.Text.Trim()
        If String.IsNullOrWhiteSpace(keyword) Then
            SetDefaultCustomer()
            Return
        End If

        Dim customer = Db.GetDataTable("SELECT TOP 1 CustomerId, CustomerCode, CustomerName, PriceLevel, DiscountType, DiscountValue, CreditDays, PointsBalance FROM Customers WHERE IsActive = 1 AND (CustomerCode = @Keyword OR Phone = @Keyword OR CustomerName LIKE @LikeKeyword) ORDER BY CASE WHEN CustomerCode = @Keyword OR Phone = @Keyword THEN 0 ELSE 1 END, CustomerName",
            New SqlParameter("@Keyword", keyword),
            New SqlParameter("@LikeKeyword", "%" & keyword & "%"))

        If customer.Rows.Count = 0 Then
            SetDefaultCustomer()
            ShowMessage("ไม่พบลูกค้า ใช้ลูกค้าทั่วไป", True)
            Return
        End If

        Dim row = customer.Rows(0)
        hidCustomerId.Value = Convert.ToString(row("CustomerId"))
        hidCustomerPriceLevel.Value = Convert.ToString(row("PriceLevel"))
        txtCustomerCode.Text = Convert.ToString(row("CustomerCode"))
        txtCustomerName.Text = Convert.ToString(row("CustomerName"))
        txtCustomerNote.Text = BuildCustomerNote(row)
        RepriceCart()
    End Sub

    Private Sub SetDefaultCustomer()
        hidCustomerId.Value = ""
        hidCustomerPriceLevel.Value = "Retail"
        txtCustomerCode.Text = "C0000"
        txtCustomerName.Text = "ลูกค้าทั่วไป"
        txtCustomerNote.Text = "-"
        RepriceCart()
    End Sub

    Private Function BuildCustomerNote(row As DataRow) As String
        Dim priceLevel = Convert.ToString(row("PriceLevel"))
        Dim discountType = Convert.ToString(row("DiscountType"))
        Dim discountValue = Convert.ToDecimal(row("DiscountValue"))
        Dim creditDays = Convert.ToInt32(row("CreditDays"))
        Dim points = Convert.ToInt32(row("PointsBalance"))
        Dim note = "ราคา: " & priceLevel

        If discountType = "Percent" AndAlso discountValue > 0D Then
            note &= ", ลด " & discountValue.ToString("N2") & "%"
        ElseIf discountType = "Amount" AndAlso discountValue > 0D Then
            note &= ", ลด " & discountValue.ToString("N2") & " บาท"
        End If

        note &= ", เครดิต " & creditDays.ToString("N0") & " วัน"
        note &= ", แต้ม " & points.ToString("N0")
        Return note
    End Function

    Protected Sub txtBarcodeSearch_TextChanged(sender As Object, e As EventArgs)
        AddProduct(txtBarcodeSearch.Text.Trim())
        txtBarcodeSearch.Text = ""
        txtBarcodeSearch.Focus()
    End Sub

    Protected Sub btnAddByBarcode_Click(sender As Object, e As EventArgs)
        AddProduct(txtBarcodeSearch.Text.Trim())
        txtBarcodeSearch.Text = ""
        txtBarcodeSearch.Focus()
    End Sub

    Protected Sub btnFindProduct_Click(sender As Object, e As EventArgs)
        LoadProductSearch(txtBarcodeSearch.Text.Trim())
        OpenProductModal()
    End Sub

    Protected Sub btnModalProductSearch_Click(sender As Object, e As EventArgs)
        LoadProductSearch(txtModalProductSearch.Text.Trim())
        OpenProductModal()
    End Sub

    Protected Sub gvProductSearch_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "SelectProduct" Then
            AddProductByUnitId(Convert.ToInt32(e.CommandArgument))
            CloseProductModal()
        End If
    End Sub

    Protected Sub gvProductSearch_PageIndexChanging(sender As Object, e As GridViewPageEventArgs)
        gvProductSearch.PageIndex = e.NewPageIndex
        LoadProductSearch(txtModalProductSearch.Text.Trim())
        OpenProductModal()
    End Sub

    Protected Sub txtDiscount_TextChanged(sender As Object, e As EventArgs)
        BindCart()
    End Sub

    Protected Sub gvCart_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "RemoveItem" Then
            Dim productUnitId = Convert.ToInt32(e.CommandArgument)
            For Each row As DataRow In Cart.Select("ProductUnitId = " & productUnitId)
                Cart.Rows.Remove(row)
            Next
            BindCart()
        End If
    End Sub

    Protected Sub txtRowQty_TextChanged(sender As Object, e As EventArgs)
        Dim qtyBox = DirectCast(sender, TextBox)
        Dim row = DirectCast(qtyBox.NamingContainer, GridViewRow)
        Dim productId = Convert.ToInt32(gvCart.DataKeys(row.RowIndex).Value)
        Dim qty As Integer

        If Not Integer.TryParse(qtyBox.Text, qty) OrElse qty <= 0 Then
            ShowMessage("จำนวนต้องมากกว่า 0", True)
            BindCart()
            Return
        End If

        Dim product = Db.GetDataTable("SELECT StockQty FROM Products WHERE ProductId = @Id", New SqlParameter("@Id", productId))
        If product.Rows.Count = 0 Then
            ShowMessage("ไม่พบสินค้า", True)
            BindCart()
            Return
        End If

        If qty > Convert.ToInt32(product.Rows(0)("StockQty")) Then
            ShowMessage("จำนวนเกินสต๊อก", True)
            BindCart()
            Return
        End If

        For Each item As DataRow In Cart.Select("ProductId = " & productId)
            item("Qty") = qty
            ApplyCartPricing(item)
        Next
        BindCart()
    End Sub

    Protected Sub btnCheckout_Click(sender As Object, e As EventArgs)
        If Cart.Rows.Count = 0 Then
            ShowMessage("กรุณาเพิ่มสินค้า", True)
            Return
        End If

        Dim grossTotal = GetGrossTotal()
        Dim discountAmount = GetDiscountAmount(grossTotal)
        Dim netTotal = Math.Max(0D, grossTotal - discountAmount)
        Dim paymentName = hidPaymentType.Value.Trim()
        If String.IsNullOrWhiteSpace(paymentName) AndAlso TypeOf sender Is Button Then
            paymentName = DirectCast(sender, Button).CommandArgument
        End If
        If String.IsNullOrWhiteSpace(paymentName) Then
            paymentName = "เงินสด"
        End If
        Dim paymentDisplayName = GetPaymentDisplayName(paymentName)

        Dim cashReceived As Decimal = netTotal
        If Not Decimal.TryParse(hidCashReceived.Value, NumberStyles.Number, CultureInfo.InvariantCulture, cashReceived) Then
            Decimal.TryParse(hidCashReceived.Value, cashReceived)
        End If

        If paymentDisplayName = "เงินสด" AndAlso cashReceived < netTotal Then
            ShowMessage("รับเงินมาน้อยกว่ายอดชำระ", True)
            BindCart()
            Return
        End If

        If paymentDisplayName = "เครดิต" Then
            cashReceived = 0D
        ElseIf paymentDisplayName <> "เงินสด" Then
            cashReceived = netTotal
        End If

        Dim changeAmount = Math.Max(0D, cashReceived - netTotal)
        Dim saleCustomerId As Integer
        Dim hasCustomer = Integer.TryParse(hidCustomerId.Value, saleCustomerId)
        Dim terminalCode = GetTerminalCode()
        Dim terminalName = GetTerminalName()
        If paymentDisplayName = "เครดิต" AndAlso Not hasCustomer Then
            ShowMessage("ขายเครดิตต้องเลือกลูกค้าก่อน", True)
            BindCart()
            Return
        End If

        Dim earnedPoints = If(hasCustomer, Convert.ToInt32(Math.Floor(netTotal / 100D)), 0)

        Using conn = Db.GetConnection()
            conn.Open()
            Using tran = conn.BeginTransaction()
                Try
                    EnsureTerminal(conn, tran, terminalCode, terminalName)
                    Dim saleId As Integer
                    Dim invoiceNo As String = Nothing
                    Using cmd As New SqlCommand("INSERT INTO Sales(SaleDate, TerminalCode, TerminalName, CustomerId, CustomerCode, CustomerName, GrossAmount, DiscountText, DiscountAmount, NetAmount, TotalAmount, PaymentType, CashReceived, ChangeAmount, CreatedBy) OUTPUT INSERTED.SaleId VALUES(GETDATE(), @TerminalCode, @TerminalName, @CustomerId, @CustomerCode, @CustomerName, @GrossAmount, @DiscountText, @DiscountAmount, @NetAmount, @TotalAmount, @PaymentType, @CashReceived, @ChangeAmount, @User)", conn, tran)
                        cmd.Parameters.AddWithValue("@TerminalCode", terminalCode)
                        cmd.Parameters.AddWithValue("@TerminalName", terminalName)
                        If hasCustomer Then
                            cmd.Parameters.AddWithValue("@CustomerId", saleCustomerId)
                        Else
                            cmd.Parameters.AddWithValue("@CustomerId", DBNull.Value)
                        End If
                        cmd.Parameters.AddWithValue("@CustomerCode", txtCustomerCode.Text.Trim())
                        cmd.Parameters.AddWithValue("@CustomerName", txtCustomerName.Text.Trim())
                        cmd.Parameters.AddWithValue("@GrossAmount", grossTotal)
                        cmd.Parameters.AddWithValue("@DiscountText", txtDiscount.Text.Trim())
                        cmd.Parameters.AddWithValue("@DiscountAmount", discountAmount)
                        cmd.Parameters.AddWithValue("@NetAmount", netTotal)
                        cmd.Parameters.AddWithValue("@TotalAmount", netTotal)
                        cmd.Parameters.AddWithValue("@PaymentType", paymentDisplayName)
                        cmd.Parameters.AddWithValue("@CashReceived", cashReceived)
                        cmd.Parameters.AddWithValue("@ChangeAmount", changeAmount)
                        cmd.Parameters.AddWithValue("@User", Convert.ToString(Session("UserName")))
                        saleId = Convert.ToInt32(cmd.ExecuteScalar())
                    End Using

                    invoiceNo = GenerateInvoiceNo(conn, tran, terminalCode)
                    Using cmd As New SqlCommand("UPDATE Sales SET InvoiceNo = @InvoiceNo WHERE SaleId = @SaleId", conn, tran)
                        cmd.Parameters.AddWithValue("@InvoiceNo", invoiceNo)
                        cmd.Parameters.AddWithValue("@SaleId", saleId)
                        cmd.ExecuteNonQuery()
                    End Using

                    If paymentDisplayName = "เครดิต" AndAlso hasCustomer Then
                        Using cmd As New SqlCommand("INSERT INTO CustomerReceivables(CustomerId, SaleId, InvoiceNo, ReceivableDate, DueDate, OriginalAmount, PaidAmount, BalanceAmount, Status, Remark, CreatedBy) SELECT @CustomerId, @SaleId, @InvoiceNo, GETDATE(), DATEADD(day, ISNULL(CreditDays, 0), GETDATE()), @Amount, 0, @Amount, N'Open', @Remark, @CreatedBy FROM Customers WHERE CustomerId = @CustomerId AND IsActive = 1", conn, tran)
                            cmd.Parameters.AddWithValue("@CustomerId", saleCustomerId)
                            cmd.Parameters.AddWithValue("@SaleId", saleId)
                            cmd.Parameters.AddWithValue("@InvoiceNo", invoiceNo)
                            cmd.Parameters.AddWithValue("@Amount", netTotal)
                            cmd.Parameters.AddWithValue("@Remark", "ลูกหนี้จากบิลเครดิต " & invoiceNo)
                            cmd.Parameters.AddWithValue("@CreatedBy", Convert.ToString(Session("UserName")))
                            If cmd.ExecuteNonQuery() <> 1 Then
                                Throw New ApplicationException("ไม่สามารถสร้างรายการลูกหนี้ได้")
                            End If
                        End Using
                    End If

                    If hasCustomer AndAlso earnedPoints > 0 Then
                        Dim balanceAfter As Integer
                        Dim pointUpdated = False
                        Using cmd As New SqlCommand("UPDATE Customers SET PointsBalance = PointsBalance + @Points, UpdatedAt = GETDATE() OUTPUT INSERTED.PointsBalance WHERE CustomerId = @CustomerId AND IsActive = 1", conn, tran)
                            cmd.Parameters.AddWithValue("@Points", earnedPoints)
                            cmd.Parameters.AddWithValue("@CustomerId", saleCustomerId)
                            Dim result = cmd.ExecuteScalar()
                            If result IsNot Nothing AndAlso result IsNot DBNull.Value Then
                                balanceAfter = Convert.ToInt32(result)
                                pointUpdated = True
                            End If
                        End Using

                        If pointUpdated Then
                            Using cmd As New SqlCommand("INSERT INTO CustomerPointTransactions(CustomerId, SaleId, TransactionType, Points, BalanceAfter, Remark, CreatedBy) VALUES(@CustomerId, @SaleId, N'Earn', @Points, @BalanceAfter, @Remark, @CreatedBy)", conn, tran)
                                cmd.Parameters.AddWithValue("@CustomerId", saleCustomerId)
                                cmd.Parameters.AddWithValue("@SaleId", saleId)
                                cmd.Parameters.AddWithValue("@Points", earnedPoints)
                                cmd.Parameters.AddWithValue("@BalanceAfter", balanceAfter)
                                cmd.Parameters.AddWithValue("@Remark", "สะสมแต้มจากบิล " & invoiceNo)
                                cmd.Parameters.AddWithValue("@CreatedBy", Convert.ToString(Session("UserName")))
                                cmd.ExecuteNonQuery()
                            End Using
                        End If
                    End If

                    For Each item As DataRow In Cart.Rows
                        Using cmd As New SqlCommand("INSERT INTO SaleItems(SaleId, ProductId, Qty, UnitPrice, LineTotal) VALUES(@SaleId, @ProductId, @Qty, @UnitPrice, @LineTotal)", conn, tran)
                            cmd.Parameters.AddWithValue("@SaleId", saleId)
                            cmd.Parameters.AddWithValue("@ProductId", item("ProductId"))
                            cmd.Parameters.AddWithValue("@Qty", Convert.ToInt32(item("Qty")) * Convert.ToInt32(item("BaseQty")))
                            cmd.Parameters.AddWithValue("@UnitPrice", item("Price"))
                            cmd.Parameters.AddWithValue("@LineTotal", item("LineTotal"))
                            cmd.ExecuteNonQuery()
                        End Using

                        Using cmd As New SqlCommand("UPDATE Products SET StockQty = StockQty - @Qty WHERE ProductId = @ProductId AND StockQty >= @Qty", conn, tran)
                            cmd.Parameters.AddWithValue("@Qty", item("Qty"))
                            cmd.Parameters.AddWithValue("@ProductId", item("ProductId"))
                            If cmd.ExecuteNonQuery() <> 1 Then
                                Throw New ApplicationException("สต๊อกสินค้าไม่พอ")
                            End If
                        End Using
                    Next

                    tran.Commit()
                    litReceiptItems.Text = BuildReceiptItemsHtml()
                    litDocumentItems.Text = BuildDocumentItemsHtml()
                    litDeliveryItems.Text = BuildDocumentItemsHtml()
                    lblReceiptInvoice.Text = invoiceNo
                    lblReceiptTerminal.Text = terminalCode
                    lblReceiptDate.Text = DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture)
                    lblReceiptPayment.Text = paymentDisplayName
                    lblReceiptGross.Text = grossTotal.ToString("N2")
                    lblReceiptDiscount.Text = discountAmount.ToString("N2")
                    lblReceiptNet.Text = netTotal.ToString("N2")
                    lblReceiptReceived.Text = cashReceived.ToString("N2")
                    lblReceiptChange.Text = changeAmount.ToString("N2")
                    lblDocumentTitle.Text = "ใบเสร็จรับเงิน"
                    lblDocumentInvoice.Text = invoiceNo
                    lblDocumentDate.Text = DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture)
                    lblDocumentTerminal.Text = terminalCode
                    lblDocumentCustomer.Text = txtCustomerName.Text.Trim()
                    lblDocumentPayment.Text = paymentDisplayName
                    lblDocumentGross.Text = grossTotal.ToString("N2")
                    lblDocumentDiscount.Text = discountAmount.ToString("N2")
                    lblDocumentNet.Text = netTotal.ToString("N2")
                    lblDeliveryInvoice.Text = invoiceNo
                    lblDeliveryDate.Text = DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture)
                    lblDeliveryCustomer.Text = txtCustomerName.Text.Trim()
                    lblDeliveryAddress.Text = txtCustomerNote.Text.Trim()
                    lblDeliveryNet.Text = netTotal.ToString("N2")
                    Cart = Nothing
                    Session("CartLineNo") = Nothing
                    txtDiscount.Text = ""
                    lblInvoice.Text = invoiceNo
                    ShowMessage("ขายสำเร็จ (" & paymentDisplayName & ") เลขที่บิล " & saleId, False)
                    BindCart()
                    Dim isCreditReceipt As String = "false"
                    If paymentDisplayName = "เครดิต" Then
                        isCreditReceipt = "true"
                    End If
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "choosePrintDocument", "window.setTimeout(function(){ showPrintChoice(" & isCreditReceipt & "); }, 300);", True)
                Catch ex As Exception
                    tran.Rollback()
                    ShowMessage("ขายไม่สำเร็จ: " & ex.Message, True)
                End Try
            End Using
        End Using
    End Sub

    Protected Sub btnClear_Click(sender As Object, e As EventArgs)
        Cart = Nothing
        Session("CartLineNo") = Nothing
        txtDiscount.Text = ""
        lblInvoice.Text = "-"
        BindCart()
    End Sub

    Private Sub AddProduct(keyword As String)
        Dim qty As Integer
        If String.IsNullOrWhiteSpace(keyword) Then
            ShowMessage("กรุณาระบุบาร์โค้ดหรือชื่อสินค้า", True)
            Return
        End If

        If Not Integer.TryParse(txtQty.Text, qty) OrElse qty <= 0 Then
            ShowMessage("จำนวนต้องมากกว่า 0", True)
            Return
        End If

        Dim sql = "SELECT TOP 1 p.ProductId, u.ProductUnitId, p.ProductName, u.UnitName, u.BaseQty, CASE WHEN u.SalePrice > 0 THEN u.SalePrice ELSE p.RetailPrice * u.BaseQty END AS RetailPrice, p.WholesalePrice * u.BaseQty AS WholesalePrice, p.SpecialPrice * u.BaseQty AS SpecialPrice, p.PromotionQty, p.PromotionPrice, p.UseWholesalePrice, p.WholesaleMinQty, p.StockQty FROM Products p INNER JOIN ProductUnits u ON u.ProductId = p.ProductId AND u.IsActive = 1 WHERE p.IsActive = 1 AND p.StockQty > 0 AND (u.Barcode = @Keyword OR p.Barcode = @Keyword OR p.ProductName LIKE @LikeKeyword) ORDER BY CASE WHEN u.Barcode = @Keyword THEN 0 WHEN p.Barcode = @Keyword THEN 1 ELSE 2 END, p.ProductName, u.BaseQty"
        Dim product = Db.GetDataTable(sql,
            New SqlParameter("@Keyword", keyword),
            New SqlParameter("@LikeKeyword", "%" & keyword & "%"))

        If product.Rows.Count = 0 Then
            ShowMessage("ไม่พบสินค้า", True)
            Return
        End If

        Dim row = product.Rows(0)
        Dim productId = Convert.ToInt32(row("ProductId"))
        Dim productUnitId = Convert.ToInt32(row("ProductUnitId"))
        Dim baseQty = Convert.ToInt32(row("BaseQty"))
        Dim currentBaseQty = Cart.Select("ProductId = " & productId).Sum(Function(r) Convert.ToInt32(r("Qty")) * Convert.ToInt32(r("BaseQty")))
        If currentBaseQty + (qty * baseQty) > Convert.ToInt32(row("StockQty")) Then
            ShowMessage("จำนวนเกินสต๊อก", True)
            Return
        End If

        Dim existing = Cart.Select("ProductId = " & productId & " AND ProductUnitId = " & productUnitId)
        If existing.Length = 1 Then
            existing(0)("Qty") = Convert.ToInt32(existing(0)("Qty")) + qty
            ApplyCartPricing(existing(0))
            existing(0)("LineNo") = NextCartLineNo()
        Else
            Dim item = Cart.NewRow()
            item("ProductId") = productId
            item("ProductUnitId") = productUnitId
            item("UnitName") = Convert.ToString(row("UnitName"))
            item("BaseQty") = baseQty
            item("ProductName") = Convert.ToString(row("ProductName")) & " (" & Convert.ToString(row("UnitName")) & ")"
            item("Qty") = qty
            item("LineNo") = NextCartLineNo()
            SetPricingFields(item, row)
            ApplyCartPricing(item)
            Cart.Rows.Add(item)
        End If

        txtQty.Text = "1"
        ShowMessage("", False)
        BindCart()
    End Sub

    Private Sub AddProductByUnitId(productUnitId As Integer)
        Dim qty As Integer
        If Not Integer.TryParse(txtQty.Text, qty) OrElse qty <= 0 Then
            ShowMessage("จำนวนต้องมากกว่า 0", True)
            Return
        End If

        Dim product = Db.GetDataTable("SELECT TOP 1 p.ProductId, u.ProductUnitId, p.ProductName, u.UnitName, u.BaseQty, CASE WHEN u.SalePrice > 0 THEN u.SalePrice ELSE p.RetailPrice * u.BaseQty END AS RetailPrice, p.WholesalePrice * u.BaseQty AS WholesalePrice, p.SpecialPrice * u.BaseQty AS SpecialPrice, p.PromotionQty, p.PromotionPrice, p.UseWholesalePrice, p.WholesaleMinQty, p.StockQty FROM Products p INNER JOIN ProductUnits u ON u.ProductId = p.ProductId AND u.IsActive = 1 WHERE u.ProductUnitId = @Id AND p.IsActive = 1 AND p.StockQty > 0", New SqlParameter("@Id", productUnitId))
        If product.Rows.Count = 0 Then
            ShowMessage("ไม่พบสินค้า", True)
            Return
        End If

        Dim row = product.Rows(0)
        Dim productId = Convert.ToInt32(row("ProductId"))
        Dim baseQty = Convert.ToInt32(row("BaseQty"))
        Dim currentBaseQty = Cart.Select("ProductId = " & productId).Sum(Function(r) Convert.ToInt32(r("Qty")) * Convert.ToInt32(r("BaseQty")))
        If currentBaseQty + (qty * baseQty) > Convert.ToInt32(row("StockQty")) Then
            ShowMessage("จำนวนเกินสต๊อก", True)
            Return
        End If

        Dim existing = Cart.Select("ProductId = " & productId & " AND ProductUnitId = " & productUnitId)
        If existing.Length = 1 Then
            existing(0)("Qty") = Convert.ToInt32(existing(0)("Qty")) + qty
            ApplyCartPricing(existing(0))
            existing(0)("LineNo") = NextCartLineNo()
        Else
            Dim item = Cart.NewRow()
            item("ProductId") = productId
            item("ProductUnitId") = productUnitId
            item("UnitName") = Convert.ToString(row("UnitName"))
            item("BaseQty") = baseQty
            item("ProductName") = Convert.ToString(row("ProductName")) & " (" & Convert.ToString(row("UnitName")) & ")"
            item("Qty") = qty
            item("LineNo") = NextCartLineNo()
            SetPricingFields(item, row)
            ApplyCartPricing(item)
            Cart.Rows.Add(item)
        End If

        txtQty.Text = "1"
        ShowMessage("", False)
        BindCart()
    End Sub

    Private Sub LoadProductSearch(Optional keyword As String = "")
        Dim sql = "SELECT p.ProductId, u.ProductUnitId, ISNULL(u.Barcode, p.Barcode) AS Barcode, p.ProductName, u.UnitName, u.BaseQty, CASE WHEN u.SalePrice > 0 THEN u.SalePrice ELSE p.RetailPrice * u.BaseQty END AS RetailPrice, p.WholesalePrice * u.BaseQty AS WholesalePrice, p.SpecialPrice * u.BaseQty AS SpecialPrice, p.StockQty FROM Products p INNER JOIN ProductUnits u ON u.ProductId = p.ProductId AND u.IsActive = 1 WHERE p.IsActive = 1 AND p.StockQty > 0"
        If Not String.IsNullOrWhiteSpace(keyword) Then
            sql &= " AND (ISNULL(u.Barcode, p.Barcode) LIKE @Keyword OR p.ProductName LIKE @Keyword OR u.UnitName LIKE @Keyword)"
            gvProductSearch.DataSource = Db.GetDataTable(sql & " ORDER BY p.ProductName, u.BaseQty", New SqlParameter("@Keyword", "%" & keyword.Trim() & "%"))
        Else
            gvProductSearch.DataSource = Db.GetDataTable(sql & " ORDER BY p.ProductName, u.BaseQty")
        End If
        gvProductSearch.DataBind()
    End Sub

    Private Sub SetPricingFields(item As DataRow, product As DataRow)
        item("RetailPrice") = Convert.ToDecimal(product("RetailPrice"))
        item("WholesalePrice") = If(product("WholesalePrice") Is DBNull.Value, 0D, Convert.ToDecimal(product("WholesalePrice")))
        item("SpecialPrice") = If(product("SpecialPrice") Is DBNull.Value, 0D, Convert.ToDecimal(product("SpecialPrice")))
        item("PromotionQty") = If(product("PromotionQty") Is DBNull.Value, 0, Convert.ToInt32(product("PromotionQty")))
        item("PromotionPrice") = If(product("PromotionPrice") Is DBNull.Value, 0D, Convert.ToDecimal(product("PromotionPrice")))
        item("UseWholesalePrice") = If(product("UseWholesalePrice") Is DBNull.Value, False, Convert.ToBoolean(product("UseWholesalePrice")))
        item("WholesaleMinQty") = If(product("WholesaleMinQty") Is DBNull.Value, 0, Convert.ToInt32(product("WholesaleMinQty")))
    End Sub

    Private Sub RepriceCart()
        If Session("Cart") Is Nothing Then
            Return
        End If

        For Each item As DataRow In Cart.Rows
            ApplyCartPricing(item)
        Next
        BindCart()
    End Sub

    Private Sub ApplyCartPricing(item As DataRow)
        Dim qty = Convert.ToInt32(item("Qty"))
        Dim retailPrice = Convert.ToDecimal(item("RetailPrice"))
        Dim wholesalePrice = Convert.ToDecimal(item("WholesalePrice"))
        Dim specialPrice = Convert.ToDecimal(item("SpecialPrice"))
        Dim promotionQty = Convert.ToInt32(item("PromotionQty"))
        Dim promotionPrice = Convert.ToDecimal(item("PromotionPrice"))
        Dim useWholesalePrice = Convert.ToBoolean(item("UseWholesalePrice"))
        Dim wholesaleMinQty = Convert.ToInt32(item("WholesaleMinQty"))
        Dim customerPriceLevel = hidCustomerPriceLevel.Value
        Dim lineTotal As Decimal

        If customerPriceLevel = "Wholesale" AndAlso wholesalePrice > 0D Then
            lineTotal = qty * wholesalePrice
            item("Price") = wholesalePrice
        ElseIf customerPriceLevel = "Special" AndAlso specialPrice > 0D Then
            lineTotal = qty * specialPrice
            item("Price") = specialPrice
        ElseIf useWholesalePrice AndAlso wholesaleMinQty > 0 AndAlso qty >= wholesaleMinQty AndAlso wholesalePrice > 0D Then
            lineTotal = qty * wholesalePrice
            item("Price") = wholesalePrice
        ElseIf promotionQty > 0 AndAlso promotionPrice > 0D Then
            Dim setCount = qty \ promotionQty
            Dim remainQty = qty Mod promotionQty
            lineTotal = (setCount * promotionPrice) + (remainQty * retailPrice)
            item("Price") = retailPrice
        Else
            lineTotal = qty * retailPrice
            item("Price") = retailPrice
        End If

        item("LineTotal") = lineTotal
    End Sub

    Private Sub BindCart()
        Dim view = Cart.DefaultView
        view.Sort = "LineNo DESC"
        gvCart.DataSource = view
        gvCart.DataBind()

        Dim grossTotal = GetGrossTotal()
        Dim discountAmount = GetDiscountAmount(grossTotal)
        Dim netTotal = Math.Max(0D, grossTotal - discountAmount)

        lblGrandTotal.Text = grossTotal.ToString("N2")
        lblDiscountAmount.Text = discountAmount.ToString("N2")
        lblNetTotal.Text = netTotal.ToString("N2")
        hidNetTotal.Value = netTotal.ToString("0.00", CultureInfo.InvariantCulture)
        lblItemCount.Text = Cart.Rows.Count.ToString("N0")
        lblQtyCount.Text = Cart.AsEnumerable().Sum(Function(r) r.Field(Of Integer)("Qty")).ToString("N0")
    End Sub

    Private Function BuildReceiptItemsHtml() As String
        Dim html As New StringBuilder()
        For Each item As DataRow In Cart.Rows
            html.Append("<div class=""receipt-item"">")
            html.Append("<div class=""receipt-name"">")
            html.Append(Server.HtmlEncode(Convert.ToString(item("ProductName"))))
            html.Append("</div><div class=""receipt-line""><span>")
            html.Append(Convert.ToInt32(item("Qty")).ToString("N0"))
            html.Append(" x ")
            html.Append(Convert.ToDecimal(item("Price")).ToString("N2"))
            html.Append("</span><span>")
            html.Append(Convert.ToDecimal(item("LineTotal")).ToString("N2"))
            html.Append("</span></div></div>")
        Next
        Return html.ToString()
    End Function

    Private Function BuildDocumentItemsHtml() As String
        Dim html As New StringBuilder()
        Dim index As Integer = 1
        For Each item As DataRow In Cart.Rows
            html.Append("<tr><td class=""doc-center"">")
            html.Append(index.ToString("N0"))
            html.Append("</td><td>")
            html.Append(Server.HtmlEncode(Convert.ToString(item("ProductName"))))
            html.Append("</td><td class=""doc-num"">")
            html.Append(Convert.ToInt32(item("Qty")).ToString("N0"))
            html.Append("</td><td class=""doc-num"">")
            html.Append(Convert.ToDecimal(item("Price")).ToString("N2"))
            html.Append("</td><td class=""doc-num"">")
            html.Append(Convert.ToDecimal(item("LineTotal")).ToString("N2"))
            html.Append("</td></tr>")
            index += 1
        Next
        Return html.ToString()
    End Function

    Private Function GetGrossTotal() As Decimal
        If Cart.Rows.Count = 0 Then
            Return 0D
        End If
        Return Cart.AsEnumerable().Sum(Function(r) r.Field(Of Decimal)("LineTotal"))
    End Function

    Private Function GetDiscountAmount(grossTotal As Decimal) As Decimal
        Dim raw = txtDiscount.Text.Trim()
        If String.IsNullOrWhiteSpace(raw) OrElse grossTotal <= 0D Then
            Return 0D
        End If

        Dim value As Decimal
        If raw.EndsWith("%") Then
            If Decimal.TryParse(raw.TrimEnd("%"c), value) AndAlso value > 0D Then
                Return Math.Min(grossTotal, grossTotal * value / 100D)
            End If
        ElseIf Decimal.TryParse(raw, value) AndAlso value > 0D Then
            Return Math.Min(grossTotal, value)
        End If

        Return 0D
    End Function

    Private Sub ShowMessage(message As String, isError As Boolean)
        lblMessage.Text = message
        lblMessage.CssClass = If(isError, "message error", "message")
    End Sub

    Private Function GetPaymentDisplayName(paymentName As String) As String
        If paymentName.Contains("โอน") Then
            Return "เงินโอน"
        End If

        If paymentName.Contains("เครดิต") Then
            Return "เครดิต"
        End If

        Return "เงินสด"
    End Function

    Private Function GetTerminalCode() As String
        Dim value = ConfigurationManager.AppSettings("TerminalCode")
        If String.IsNullOrWhiteSpace(value) Then
            Return "POS01"
        End If
        Return value.Trim().ToUpperInvariant()
    End Function

    Private Function GetTerminalName() As String
        Dim value = ConfigurationManager.AppSettings("TerminalName")
        If String.IsNullOrWhiteSpace(value) Then
            Return GetTerminalCode()
        End If
        Return value.Trim()
    End Function

    Private Sub EnsureTerminal(conn As SqlConnection, tran As SqlTransaction, terminalCode As String, terminalName As String)
        Using cmd As New SqlCommand("IF EXISTS (SELECT 1 FROM PosTerminals WHERE TerminalCode = @TerminalCode) UPDATE PosTerminals SET TerminalName = @TerminalName WHERE TerminalCode = @TerminalCode ELSE INSERT INTO PosTerminals(TerminalCode, TerminalName, BranchName) VALUES(@TerminalCode, @TerminalName, N'สำนักงานใหญ่')", conn, tran)
            cmd.Parameters.AddWithValue("@TerminalCode", terminalCode)
            cmd.Parameters.AddWithValue("@TerminalName", terminalName)
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Function GenerateInvoiceNo(conn As SqlConnection, tran As SqlTransaction, terminalCode As String) As String
        Dim counterDate = DateTime.Today
        Dim nextNumber As Integer

        Using cmd As New SqlCommand("UPDATE InvoiceCounters WITH (UPDLOCK, HOLDLOCK) SET LastNumber = LastNumber + 1, UpdatedAt = GETDATE() OUTPUT INSERTED.LastNumber WHERE CounterDate = @CounterDate AND TerminalCode = @TerminalCode", conn, tran)
            cmd.Parameters.AddWithValue("@CounterDate", counterDate)
            cmd.Parameters.AddWithValue("@TerminalCode", terminalCode)
            Dim result = cmd.ExecuteScalar()
            If result IsNot Nothing AndAlso result IsNot DBNull.Value Then
                nextNumber = Convert.ToInt32(result)
            End If
        End Using

        If nextNumber = 0 Then
            Using cmd As New SqlCommand("INSERT INTO InvoiceCounters(CounterDate, TerminalCode, LastNumber) VALUES(@CounterDate, @TerminalCode, 1)", conn, tran)
                cmd.Parameters.AddWithValue("@CounterDate", counterDate)
                cmd.Parameters.AddWithValue("@TerminalCode", terminalCode)
                cmd.ExecuteNonQuery()
            End Using
            nextNumber = 1
        End If

        Return terminalCode & "-" & DateTime.Now.ToString("yyMMdd", CultureInfo.InvariantCulture) & "-" & nextNumber.ToString("0000", CultureInfo.InvariantCulture)
    End Function

    Private Sub OpenProductModal()
        hidProductModalOpen.Value = "1"
    End Sub

    Private Sub CloseProductModal()
        hidProductModalOpen.Value = "0"
    End Sub
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - POS</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <style>
        html { min-height: 100%; }
        body { font-family: "Noto Sans Thai", sans-serif; margin: 0; min-height: 100vh; overflow-y: auto; overflow-x: hidden; background: #f5f6f8; color: #111827; }
        main { min-height: calc(100vh - 58px); padding: 8px 8px 70px; box-sizing: border-box; overflow: visible; }
        a { color: #0874a6; font-weight: 600; }
        .pos-layout { display: grid; grid-template-columns: minmax(0, 1fr) clamp(360px, 34vw, 440px); gap: 16px; align-items: start; }
        .pos-layout > section, .pos-layout > aside { min-width: 0; }
        .panel { background: white; border: 1px solid #d1d5db; border-radius: 6px; box-shadow: 0 2px 6px rgba(15, 23, 42, 0.12); }
        .search-panel { position: relative; padding: 16px; min-width: 0; }
        .terminal-badge { position: absolute; top: 14px; right: 16px; min-width: 112px; padding: 8px 14px; border: 2px solid #ef4444; border-radius: 8px; color: #dc2626; background: white; text-align: center; font-size: 22px; line-height: 1; font-weight: 900; letter-spacing: 0; }
        .search-panel > .field-label { padding-right: 160px; }
        .field-label { display: block; margin-bottom: 8px; font-weight: 700; }
        .input-row { display: grid; grid-template-columns: 180px 96px; gap: 6px; align-items: stretch; justify-content: start; margin-bottom: 12px; }
        .customer-row { display: grid; grid-template-columns: minmax(88px, 118px) minmax(128px, 220px) minmax(0, 1fr); gap: 8px; }
        .customer-row input, .barcode-row input { min-width: 0; }
        input[type=text], input[type=number] { width: 100%; min-height: 37px; padding: 8px 10px; border: 1px solid #cbd5e1; border-radius: 4px; box-sizing: border-box; font-size: 15px; }
        input[readonly] { background: #f8fafc; }
        .button { min-height: 37px; padding: 0 14px; border: 0; border-radius: 5px; background: #168957; color: white; font-weight: 700; font-size: 16px; cursor: pointer; }
        .divider { border-top: 1px solid #d1d5db; margin: 16px 0; }
        .barcode-label { color: #1264ff; font-weight: 700; margin-bottom: 8px; }
        .barcode-row { display: grid; grid-template-columns: minmax(160px, 1fr) 82px 156px; gap: 8px; align-items: stretch; }
        .qty-small { max-width: 82px; text-align: center; }
        .barcode-message { margin-top: 4px; }
        .barcode-message .field-label { display: none; }
        .cart-panel { margin-top: 16px; overflow-y: auto; overflow-x: hidden; height: calc(100vh - 320px); min-height: 160px; border: 1px solid #d8dee8; padding-bottom: 48px; box-sizing: border-box; }
        .cart-panel table { width: 100%; border-collapse: collapse; background: white; }
        .cart-panel th, .cart-panel td { padding: 10px; border: 1px solid #d8dee8; text-align: left; line-height: 1.2; }
        .cart-panel th { position: sticky; top: 0; z-index: 1; background: #f8fafc; color: #111827; font-size: 15px; font-weight: 900; }
        .cart-panel tr:nth-child(odd) td { background: #ffffff; }
        .cart-panel tr:nth-child(even) td { background: #e9e9e9; }
        .cart-panel tr:hover td { background: #eef6ff; }
        .cart-panel input[type=text] { min-height: 30px; padding: 4px 8px; text-align: center; }
        .cart-col-no { width: 58px; text-align: center !important; white-space: nowrap; }
        .cart-col-product { width: auto; }
        .cart-col-price, .cart-col-total { width: 120px; text-align: right !important; white-space: nowrap; }
        .cart-col-qty { width: 92px; text-align: center !important; white-space: nowrap; }
        .cart-col-action { width: 72px; text-align: center !important; white-space: nowrap; }
        .cart-panel th.cart-col-price, .cart-panel th.cart-col-total { text-align: right !important; }
        .cart-panel th.cart-col-no, .cart-panel th.cart-col-qty, .cart-panel th.cart-col-action { text-align: center !important; }
        .delete-btn { background: #dc3545; color: white; border: 0; border-radius: 4px; padding: 6px 10px; cursor: pointer; font-weight: 700; }
        .product-modal-backdrop { display: none; position: fixed; inset: 0; z-index: 30; background: rgba(17, 24, 39, 0.5); align-items: center; justify-content: center; padding: 18px; }
        .product-modal-backdrop.is-open { display: flex; }
        .product-modal { width: min(1140px, 100%); max-height: calc(100vh - 36px); overflow: hidden; background: white; border-radius: 7px; box-shadow: 0 20px 70px rgba(0,0,0,0.35); }
        .product-modal-header { display: flex; justify-content: space-between; align-items: center; padding: 16px 18px; background: #168957; color: white; }
        .product-modal-title { font-size: 20px; font-weight: 900; }
        .modal-close { border: 0; background: transparent; color: #0f2f22; font-size: 32px; line-height: 1; cursor: pointer; }
        .product-modal-body { padding: 16px; overflow: auto; max-height: calc(100vh - 112px); }
        .product-search-row { display: grid; grid-template-columns: minmax(0, 1fr) 270px; gap: 8px; margin-bottom: 16px; }
        .product-grid table { width: 100%; border-collapse: collapse; background: white; }
        .product-grid th, .product-grid td { padding: 10px; border: 1px solid #d8dee8; text-align: left; }
        .product-grid th { background: #f8fafc; font-weight: 900; }
        .product-grid tr:nth-child(odd) td { background: #ffffff; }
        .product-grid tr:nth-child(even) td { background: #e9e9e9; }
        .product-grid .pager td { background: white; text-align: center; padding: 12px; }
        .product-grid .pager table { width: auto; margin: 0 auto; }
        .product-grid .pager a, .product-grid .pager span { display: inline-block; min-width: 32px; padding: 7px 10px; margin: 0 3px; border: 1px solid #d8dee8; border-radius: 4px; text-decoration: none; color: #0f5132; font-weight: 700; }
        .product-grid .pager span { background: #168957; color: white; border-color: #168957; }
        .select-product-btn { padding: 7px 12px; background: white; color: #07833d; border: 1px solid #07833d; border-radius: 4px; cursor: pointer; font-weight: 700; }
        .select-product-btn:hover { background: #07833d; color: white; }
        .payment-modal-backdrop { display: none; position: fixed; inset: 0; z-index: 40; background: rgba(17, 24, 39, 0.5); align-items: center; justify-content: center; }
        .payment-modal-backdrop.is-open { display: flex; }
        .payment-modal { width: min(500px, calc(100vw - 24px)); background: white; border-radius: 6px; overflow: hidden; box-shadow: 0 20px 70px rgba(0,0,0,0.35); }
        .payment-modal-header { display: flex; align-items: center; justify-content: space-between; padding: 16px 18px; background: #1673f4; color: white; font-size: 20px; font-weight: 900; }
        .payment-modal-header.promptpay { background: #18bdd2; }
        .payment-modal-body { padding: 18px 14px 24px; text-align: center; }
        .payment-section { display: none; }
        .payment-section.is-active { display: block; }
        .payment-net-label { font-size: 24px; font-weight: 900; }
        .payment-net-amount { margin: 6px 0 12px; color: #dc3545; font-size: 40px; font-weight: 900; }
        .promptpay-net { font-size: 22px; font-weight: 900; margin-bottom: 12px; }
        .promptpay-net strong { color: #1264ff; font-size: 24px; }
        .promptpay-qr { width: 284px; height: 284px; margin: 0 auto 14px; border: 1px solid #d8dee8; display: grid; place-items: center; background: white; }
        .promptpay-qr img { width: 250px; height: 250px; object-fit: contain; }
        .promptpay-missing { display: none; padding: 16px; color: #dc3545; font-weight: 800; }
        .promptpay-account { font-size: 20px; font-weight: 900; }
        .promptpay-account span { color: #1264ff; }
        .payment-field-label { display: block; text-align: left; font-size: 20px; font-weight: 900; margin: 10px 0 6px; }
        .payment-modal input { min-height: 54px; text-align: center; font-size: 24px; border: 1px solid #9ec5fe; box-shadow: 0 0 0 4px #d8eaff; }
        .change-label { margin-top: 12px; font-size: 22px; font-weight: 900; }
        .change-amount { color: #198754; font-size: 34px; font-weight: 900; }
        .payment-modal-footer { display: flex; justify-content: flex-end; gap: 10px; padding: 18px 16px; border-top: 1px solid #dee2e6; }
        .modal-action { border: 0; border-radius: 6px; padding: 10px 16px; font-size: 18px; font-weight: 800; cursor: pointer; }
        .modal-cancel { background: #6c757d; color: white; }
        .modal-confirm { background: #1673f4; color: white; }
        .receipt-80 { display: none; width: 80mm; padding: 4mm; box-sizing: border-box; color: #111; background: white; font-family: Tahoma, Arial, sans-serif; font-size: 12px; }
        .receipt-title { text-align: center; font-size: 18px; font-weight: 900; margin-bottom: 4px; }
        .receipt-meta, .receipt-row, .receipt-line { display: flex; justify-content: space-between; gap: 8px; }
        .receipt-divider { border-top: 1px dashed #111; margin: 6px 0; }
        .receipt-name { font-weight: 700; margin-top: 4px; }
        .receipt-total { font-size: 15px; font-weight: 900; }
        .print-choice-backdrop { display: none; position: fixed; inset: 0; z-index: 60; background: rgba(17, 24, 39, 0.55); align-items: center; justify-content: center; }
        .print-choice-backdrop.is-open { display: flex; }
        .print-choice { width: min(560px, calc(100vw - 24px)); background: white; border-radius: 7px; box-shadow: 0 20px 70px rgba(0,0,0,0.35); overflow: hidden; }
        .print-choice header { padding: 16px 18px; background: #12355b; color: white; font-size: 20px; font-weight: 900; }
        .print-choice-body { padding: 18px; display: grid; gap: 10px; }
        .print-choice-button { min-height: 54px; border: 0; border-radius: 6px; font-size: 18px; font-weight: 900; cursor: pointer; }
        .print-small { background: #168957; color: white; }
        .print-a4 { background: #1673f4; color: white; }
        .print-delivery { background: #ffc107; color: #111827; }
        .print-close { background: #6c757d; color: white; }
        .document-a4 { display: none; width: 210mm; min-height: 297mm; padding: 13mm 14mm; box-sizing: border-box; color: #1f2933; background: white; font-family: Tahoma, Arial, sans-serif; font-size: 12px; line-height: 1.45; }
        .doc-header { display: grid; grid-template-columns: minmax(0, 1fr) 62mm; gap: 18px; align-items: start; border-bottom: 3px solid #12355b; padding-bottom: 10px; margin-bottom: 10px; }
        .doc-title { font-size: 30px; font-weight: 900; line-height: 1.1; color: #12355b; }
        .doc-title small { display: block; margin-top: 3px; font-size: 15px; color: #64748b; font-weight: 700; }
        .doc-company { margin-top: 10px; color: #475569; }
        .doc-company strong { display: block; color: #111827; font-size: 14px; }
        .doc-logo { justify-self: end; min-width: 48mm; padding: 8px 10px; border: 2px solid #d8dee8; border-radius: 6px; text-align: center; font-size: 28px; font-weight: 900; color: #0f6c81; letter-spacing: 0; }
        .doc-logo small { display: block; margin-top: 2px; color: #64748b; font-size: 10px; font-weight: 800; }
        .doc-info { display: grid; grid-template-columns: minmax(0, 1.25fr) minmax(0, 0.85fr); gap: 12px; margin-bottom: 12px; }
        .doc-card { border: 1px solid #cbd5e1; border-radius: 6px; overflow: hidden; background: #fff; }
        .doc-card-title { padding: 7px 10px; background: #eef4fb; color: #12355b; font-weight: 900; border-bottom: 1px solid #cbd5e1; }
        .doc-card-body { padding: 8px 10px; min-height: 28mm; }
        .doc-info-row { display: grid; grid-template-columns: 32mm minmax(0, 1fr); gap: 8px; margin: 4px 0; }
        .doc-info-row strong { color: #475569; }
        .doc-table-wrap { min-height: 128mm; border: 1px solid #94a3b8; border-radius: 6px; overflow: hidden; }
        .doc-table { width: 100%; border-collapse: collapse; }
        .doc-table th, .doc-table td { border-right: 1px solid #cbd5e1; border-bottom: 1px solid #e2e8f0; padding: 7px 8px; vertical-align: top; }
        .doc-table th:last-child, .doc-table td:last-child { border-right: 0; }
        .doc-table th { background: #12355b; color: white; text-align: left; font-weight: 900; }
        .doc-table tbody tr:nth-child(even) td { background: #f8fafc; }
        .doc-num { text-align: right !important; white-space: nowrap; }
        .doc-center { text-align: center !important; white-space: nowrap; }
        .doc-lower { display: grid; grid-template-columns: minmax(0, 1fr) 72mm; gap: 12px; align-items: start; margin-top: 10px; }
        .doc-remark { min-height: 36mm; border: 1px solid #cbd5e1; border-radius: 6px; padding: 9px 10px; color: #475569; }
        .doc-remark strong { display: block; color: #111827; margin-bottom: 5px; }
        .doc-total { border: 1px solid #94a3b8; border-radius: 6px; overflow: hidden; background: white; }
        .doc-total-row { display: grid; grid-template-columns: minmax(0, 1fr) 34mm; border-bottom: 1px solid #cbd5e1; padding: 8px 10px; }
        .doc-total-row:last-child { border-bottom: 0; }
        .doc-total-row.grand { background: #eef4fb; color: #12355b; }
        .doc-total-row strong { font-size: 16px; }
        .doc-footer { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 18px; margin-top: 22mm; text-align: center; }
        .signature-box { min-height: 26mm; display: flex; flex-direction: column; justify-content: flex-end; }
        .signature-line { border-top: 1px dotted #555; padding-top: 8px; font-weight: 800; }
        .signature-date { margin-top: 8px; color: #64748b; font-size: 11px; }
        @media print {
            @page { size: 80mm auto; margin: 0; }
            body * { visibility: hidden !important; }
            body.print-80 .receipt-80, body.print-80 .receipt-80 * { visibility: visible !important; }
            body.print-80 .receipt-80 { display: block !important; position: absolute; left: 0; top: 0; box-shadow: none; }
            body.print-a4 .document-a4, body.print-a4 .document-a4 * { visibility: visible !important; }
            body.print-delivery .delivery-a4, body.print-delivery .delivery-a4 * { visibility: visible !important; }
            body.print-a4 .document-a4, body.print-delivery .delivery-a4 { display: block !important; position: absolute; left: 0; top: 0; box-shadow: none; }
            body.print-a4, body.print-delivery { background: white; }
        }
        @media print and (min-width: 100mm) {
            @page { size: A4 portrait; margin: 0; }
        }
        .summary { min-width: 0; background: #1673f4; color: white; border-radius: 6px; overflow: hidden; text-align: center; box-shadow: 0 2px 6px rgba(15, 23, 42, 0.16); }
        .summary-top { padding: 18px 16px 8px; }
        .summary-label { font-size: 18px; font-weight: 700; }
        .summary-amount { font-size: 24px; font-weight: 800; line-height: 1; }
        .discount-box { display: grid; grid-template-columns: 86px minmax(0, 1fr); margin: 10px 16px 14px; background: white; color: #111827; border-radius: 5px; overflow: hidden; border: 1px solid #d7e4ff; }
        .discount-title { display: grid; place-items: center; font-size: 18px; font-weight: 800; border-right: 1px solid #e2e8f0; }
        .discount-box input { min-width: 0; border: 0; min-height: 54px; text-align: center; font-size: clamp(18px, 2.2vw, 26px); font-weight: 800; color: #555; }
        .discount-note { color: #ffd51a; font-weight: 800; margin-bottom: 8px; }
        .net-section { border-top: 1px solid rgba(255,255,255,0.2); padding: 10px 16px 18px; }
        .net-label { font-size: 20px; font-weight: 800; }
        .net-total { margin-top: 18px; font-size: clamp(42px, 5vw, 58px); color: #ffc400; font-weight: 900; line-height: 0.9; }
        .invoice { margin-top: 18px; font-size: 14px; font-weight: 800; }
        .pay-buttons { display: grid; gap: 8px; margin-top: 16px; }
        .pay { min-height: 64px; border: 0; border-radius: 6px; font-size: 20px; font-weight: 800; cursor: pointer; }
        .cash { background: #198b55; color: white; }
        .transfer { background: #18bdd2; color: white; }
        .credit { background: #ffc107; color: #111827; }
        .bottom-status { position: fixed; left: 0; right: 0; bottom: 0; z-index: 20; display: flex; justify-content: center; gap: 42px; padding: 10px 16px; background: #111827; color: white; box-shadow: 0 -4px 14px rgba(15, 23, 42, 0.22); font-weight: 800; }
        .bottom-status span { color: #ffc400; font-size: 20px; margin-left: 6px; }
        .message { display: block; margin-top: 12px; color: #168957; font-weight: 700; }
        .message.error { color: #dc3545; }
        @media (max-width: 1120px) {
            .pos-layout { grid-template-columns: 1fr; }
            .pay-buttons { grid-template-columns: repeat(3, minmax(0, 1fr)); }
            .pay { min-height: 56px; font-size: 18px; }
        }
        @media (max-width: 760px) {
            main { padding: 8px 8px 78px; }
            .search-panel { padding: 12px; }
            .terminal-badge { position: static; display: block; width: fit-content; min-width: 100px; margin-left: auto; margin-bottom: 10px; font-size: 20px; }
            .search-panel > .field-label { padding-right: 0; }
            .input-row { grid-template-columns: minmax(0, 1fr) 96px; width: 100%; }
            .customer-row, .product-search-row { grid-template-columns: 1fr; }
            .barcode-row { grid-template-columns: minmax(0, 1fr) 78px; }
            .barcode-row .button { grid-column: 1 / -1; }
            .pay-buttons { grid-template-columns: 1fr; }
            .discount-box { grid-template-columns: 76px minmax(0, 1fr); margin-left: 10px; margin-right: 10px; }
            .discount-title { font-size: 16px; }
            .bottom-status { gap: 18px; font-size: 14px; }
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <asp:ScriptManager ID="ScriptManager1" runat="server" />
        <asp:HiddenField ID="hidProductModalOpen" runat="server" Value="0" />
        <asp:HiddenField ID="hidPaymentType" runat="server" Value="" />
        <asp:HiddenField ID="hidCashReceived" runat="server" Value="" />
        <asp:HiddenField ID="hidNetTotal" runat="server" Value="0.00" />
        <asp:HiddenField ID="hidCustomerId" runat="server" Value="" />
        <asp:HiddenField ID="hidCustomerPriceLevel" runat="server" Value="Retail" />
        <asp:Button ID="btnConfirmCheckout" runat="server" Text="Confirm Checkout" OnClick="btnCheckout_Click" CausesValidation="false" UseSubmitBehavior="false" Style="position:absolute;left:-10000px;top:auto;width:1px;height:1px;overflow:hidden;" />
        <asp:Panel ID="pnlDefaultBarcode" runat="server">
            <main>
                <div class="pos-layout">
                    <section>
                        <div class="panel search-panel">
                            <div class="terminal-badge"><asp:Label ID="lblTerminalCode" runat="server" /></div>
                            <label class="field-label">ค้นหาลูกค้า (เบอร์โทร)</label>
                            <div class="input-row">
                                <asp:TextBox ID="txtCustomerPhone" runat="server" MaxLength="13" inputmode="numeric" placeholder="เบอร์โทร/รหัส" />
                                <asp:Button ID="btnFindCustomer" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnFindCustomer_Click" CausesValidation="false" />
                            </div>
                            <div class="customer-row">
                                <asp:TextBox ID="txtCustomerCode" runat="server" ReadOnly="true" />
                                <asp:TextBox ID="txtCustomerName" runat="server" ReadOnly="true" />
                                <asp:TextBox ID="txtCustomerNote" runat="server" ReadOnly="true" />
                            </div>
                            <div class="divider"></div>
                            <div class="barcode-label">ยิงบาร์โค้ดสินค้า (Enter)</div>
                            <div class="barcode-row">
                                <asp:TextBox ID="txtBarcodeSearch" runat="server" onkeydown="return submitBarcodeOnEnter(event);" />
                                <asp:TextBox ID="txtQty" runat="server" CssClass="qty-small" TextMode="Number" ToolTip="จำนวน" />
                                <button type="button" class="button" onclick="openProductModal()">ค้นหาสินค้า</button>
                                <asp:Button ID="btnAddByBarcode" runat="server" Text="เพิ่มสินค้า" OnClick="btnAddByBarcode_Click" CausesValidation="false" Style="display:none;" />
                            </div>
                            <div class="barcode-message">
                                <label class="field-label">จำนวน</label>
                                <asp:Label ID="lblMessage" runat="server" CssClass="message" />
                            </div>
                        </div>

                        <div class="panel cart-panel">
                            <asp:GridView ID="gvCart" runat="server" AutoGenerateColumns="False" OnRowCommand="gvCart_RowCommand" DataKeyNames="ProductUnitId">
                                <Columns>
                                    <asp:TemplateField HeaderText="ลำดับ" HeaderStyle-CssClass="cart-col-no" ItemStyle-CssClass="cart-col-no">
                                        <ItemTemplate>
                                            <%# Container.DataItemIndex + 1 %>
                                        </ItemTemplate>
                                    </asp:TemplateField>
                                    <asp:BoundField DataField="ProductName" HeaderText="สินค้า" HeaderStyle-CssClass="cart-col-product" ItemStyle-CssClass="cart-col-product" />
                                    <asp:BoundField DataField="Price" HeaderText="ราคา" DataFormatString="{0:N2}" HeaderStyle-CssClass="cart-col-price" ItemStyle-CssClass="cart-col-price" />
                                    <asp:TemplateField HeaderText="จำนวน" HeaderStyle-CssClass="cart-col-qty" ItemStyle-CssClass="cart-col-qty">
                                        <ItemTemplate>
                                            <asp:TextBox ID="txtRowQty" runat="server" Text='<%# Eval("Qty") %>' CssClass="qty-small" AutoPostBack="true" OnTextChanged="txtRowQty_TextChanged" />
                                        </ItemTemplate>
                                    </asp:TemplateField>
                                    <asp:BoundField DataField="LineTotal" HeaderText="รวม" DataFormatString="{0:N2}" HeaderStyle-CssClass="cart-col-total" ItemStyle-CssClass="cart-col-total" />
                                    <asp:TemplateField HeaderStyle-CssClass="cart-col-action" ItemStyle-CssClass="cart-col-action">
                                        <ItemTemplate>
                                            <asp:Button ID="btnRemove" runat="server" Text="ลบ" CssClass="delete-btn" CommandName="RemoveItem" CommandArgument='<%# Eval("ProductUnitId") %>' CausesValidation="false" />
                                        </ItemTemplate>
                                    </asp:TemplateField>
                                </Columns>
                                <EmptyDataTemplate>
                                    <div style="padding: 18px;">ยังไม่มีรายการสินค้า</div>
                                </EmptyDataTemplate>
                            </asp:GridView>
                        </div>
                    </section>

                    <aside>
                        <div class="summary">
                            <div class="summary-top">
                                <div class="summary-label">รวมเป็นเงิน</div>
                                <div class="summary-amount"><asp:Label ID="lblGrandTotal" runat="server" /></div>
                            </div>
                            <div class="discount-box">
                                <div class="discount-title">ส่วนลด</div>
                                <asp:TextBox ID="txtDiscount" runat="server" placeholder="เช่น 50 หรือ 10%" AutoPostBack="true" OnTextChanged="txtDiscount_TextChanged" />
                            </div>
                            <div class="discount-note">ลดไป: <asp:Label ID="lblDiscountAmount" runat="server" /> บาท</div>
                            <div class="net-section">
                                <div class="net-label">ยอดรวมสุทธิ</div>
                                <div class="net-total"><asp:Label ID="lblNetTotal" runat="server" /></div>
                                <div class="invoice">เลขที่ใบเสร็จ: <asp:Label ID="lblInvoice" runat="server" Text="-" /></div>
                            </div>
                        </div>
                        <div class="pay-buttons">
                            <asp:Button ID="btnCash" runat="server" Text="จ่ายเงินสด" CssClass="pay cash" CommandArgument="เงินสด" OnClick="btnCheckout_Click" CausesValidation="false" />
                            <asp:Button ID="btnTransfer" runat="server" Text="เงินโอน" CssClass="pay transfer" CommandArgument="เงินโอน" OnClick="btnCheckout_Click" CausesValidation="false" />
                            <asp:Button ID="btnCredit" runat="server" Text="เครดิต" CssClass="pay credit" CommandArgument="เครดิต" OnClick="btnCheckout_Click" CausesValidation="false" />
                            <asp:Button ID="btnClear" runat="server" Text="ล้างตะกร้า" CssClass="pay" OnClick="btnClear_Click" CausesValidation="false" />
                        </div>
                    </aside>
                </div>
            </main>
        </asp:Panel>

        <div id="productModal" class="product-modal-backdrop" onclick="closeProductModal(event)">
            <div class="product-modal" onclick="event.stopPropagation()">
                <div class="product-modal-header">
                    <div class="product-modal-title">ค้นหารายการสินค้า</div>
                    <button type="button" class="modal-close" onclick="closeProductModal()">×</button>
                </div>
                <div class="product-modal-body">
                    <div class="product-search-row">
                        <asp:TextBox ID="txtModalProductSearch" runat="server" placeholder="พิมพ์ชื่อหรือบาร์โค้ด..." />
                        <asp:Button ID="btnModalProductSearch" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnModalProductSearch_Click" CausesValidation="false" />
                    </div>
                    <div class="product-grid">
                        <asp:GridView ID="gvProductSearch" runat="server" AutoGenerateColumns="False" OnRowCommand="gvProductSearch_RowCommand" AllowPaging="true" PageSize="8" OnPageIndexChanging="gvProductSearch_PageIndexChanging" PagerStyle-CssClass="pager">
                            <Columns>
                                <asp:BoundField DataField="Barcode" HeaderText="บาร์โค้ด" />
                                <asp:BoundField DataField="ProductName" HeaderText="ชื่อสินค้า" />
                                <asp:BoundField DataField="UnitName" HeaderText="หน่วย" />
                                <asp:BoundField DataField="BaseQty" HeaderText="ตัวคูณ" />
                                <asp:BoundField DataField="RetailPrice" HeaderText="ราคา A" DataFormatString="{0:N2}" />
                                <asp:BoundField DataField="WholesalePrice" HeaderText="ราคา B" DataFormatString="{0:N2}" />
                                <asp:BoundField DataField="SpecialPrice" HeaderText="ราคา C" DataFormatString="{0:N2}" />
                                <asp:BoundField DataField="StockQty" HeaderText="คงเหลือ" />
                                <asp:TemplateField>
                                    <ItemTemplate>
                                        <asp:Button ID="btnSelectProduct" runat="server" Text="เลือก" CssClass="select-product-btn" CommandName="SelectProduct" CommandArgument='<%# Eval("ProductUnitId") %>' CausesValidation="false" />
                                    </ItemTemplate>
                                </asp:TemplateField>
                            </Columns>
                            <EmptyDataTemplate>
                                <div style="padding: 16px;">ไม่พบสินค้า</div>
                            </EmptyDataTemplate>
                        </asp:GridView>
                    </div>
                </div>
            </div>
        </div>
        <div id="paymentModal" class="payment-modal-backdrop" onclick="closePaymentModal(event)">
            <div class="payment-modal" onclick="event.stopPropagation()">
                <div id="paymentModalHeader" class="payment-modal-header">
                    <span id="paymentModalTitle">ชำระเงิน</span>
                    <button type="button" class="modal-close" onclick="closePaymentModal()">×</button>
                </div>
                <div class="payment-modal-body">
                    <div id="cashPaymentSection" class="payment-section">
                        <div class="payment-net-label">ยอดชำระสุทธิ:</div>
                        <div class="payment-net-amount" id="paymentNetAmount">0.00</div>
                        <label class="payment-field-label" for="txtCashReceivedClient">รับเงินมา:</label>
                        <input id="txtCashReceivedClient" type="text" inputmode="decimal" autocomplete="off" oninput="calculatePaymentChange()" />
                        <div class="change-label">เงินทอน:</div>
                        <div class="change-amount" id="paymentChangeAmount">0.00</div>
                    </div>
                    <div id="promptPaySection" class="payment-section">
                        <div class="promptpay-net">ยอดชำระสุทธิ: <strong id="promptPayNetAmount">0.00</strong> บาท</div>
                        <div class="promptpay-qr">
                            <img id="promptPayQrImage" src="" alt="PromptPay QR" onload="this.style.display='block';document.getElementById('promptPayMissing').style.display='none';" onerror="this.style.display='none';document.getElementById('promptPayMissing').style.display='block';" />
                            <div id="promptPayMissing" class="promptpay-missing">ไม่สามารถสร้าง QR PromptPay ได้</div>
                        </div>
                        <div class="promptpay-account">ชื่อบัญชี: <span>MyPOS</span></div>
                    </div>
                    <div id="creditPaymentSection" class="payment-section">
                        <div class="payment-net-label">ยอดตั้งลูกหนี้:</div>
                        <div class="payment-net-amount" id="creditNetAmount">0.00</div>
                        <div class="change-label">รูปแบบการชำระ:</div>
                        <div class="change-amount">เครดิต</div>
                    </div>
                </div>
                <div class="payment-modal-footer">
                    <button type="button" class="modal-action modal-cancel" onclick="closePaymentModal()">ยกเลิก</button>
                    <button type="button" id="btnPaymentConfirmClient" class="modal-action modal-confirm" onclick="confirmPayment()">ยืนยันบันทึกและพิมพ์</button>
                </div>
            </div>
        </div>
        <div id="receipt80" class="receipt-80">
            <div class="receipt-title">MyPOS</div>
            <div class="receipt-meta"><span>เลขที่</span><span><asp:Label ID="lblReceiptInvoice" runat="server" /></span></div>
            <div class="receipt-meta"><span>เครื่อง</span><span><asp:Label ID="lblReceiptTerminal" runat="server" /></span></div>
            <div class="receipt-meta"><span>วันที่</span><span><asp:Label ID="lblReceiptDate" runat="server" /></span></div>
            <div class="receipt-meta"><span>รูปแบบการชำระ</span><span><asp:Label ID="lblReceiptPayment" runat="server" /></span></div>
            <div class="receipt-divider"></div>
            <asp:Literal ID="litReceiptItems" runat="server" />
            <div class="receipt-divider"></div>
            <div class="receipt-row"><span>รวม</span><span><asp:Label ID="lblReceiptGross" runat="server" /></span></div>
            <div class="receipt-row"><span>ส่วนลด</span><span><asp:Label ID="lblReceiptDiscount" runat="server" /></span></div>
            <div class="receipt-row receipt-total"><span>สุทธิ</span><span><asp:Label ID="lblReceiptNet" runat="server" /></span></div>
            <div class="receipt-row"><span>รับเงิน</span><span><asp:Label ID="lblReceiptReceived" runat="server" /></span></div>
            <div class="receipt-row"><span>เงินทอน</span><span><asp:Label ID="lblReceiptChange" runat="server" /></span></div>
            <div class="receipt-divider"></div>
            <div style="text-align:center;">ขอบคุณที่ใช้บริการ</div>
        </div>
        <div id="printChoiceModal" class="print-choice-backdrop">
            <div class="print-choice">
                <header>เลือกเอกสารที่ต้องการพิมพ์</header>
                <div class="print-choice-body">
                    <button type="button" class="print-choice-button print-small" onclick="printDocument('80')">ใบบิลเล็ก 80mm</button>
                    <button type="button" class="print-choice-button print-a4" onclick="printDocument('a4')">ใบเสร็จรับเงิน A4</button>
                    <button type="button" id="btnPrintDelivery" class="print-choice-button print-delivery" onclick="printDocument('delivery')">ใบส่งของ / เครดิต</button>
                    <button type="button" class="print-choice-button print-close" onclick="closePrintChoice()">ปิด</button>
                </div>
            </div>
        </div>
        <div id="receiptA4" class="document-a4">
            <div class="doc-header">
                <div>
                    <div class="doc-title"><asp:Label ID="lblDocumentTitle" runat="server" /><small>Receipt / Original</small></div>
                    <div class="doc-company"><strong>MyPOS</strong>ระบบขายหน้าร้านและจัดการสต๊อก</div>
                </div>
                <div class="doc-logo">MyPOS<small>Official Document</small></div>
            </div>
            <div class="doc-info">
                <div class="doc-card">
                    <div class="doc-card-title">ข้อมูลลูกค้า / Customer</div>
                    <div class="doc-card-body">
                        <div class="doc-info-row"><strong>ลูกค้า</strong><span><asp:Label ID="lblDocumentCustomer" runat="server" /></span></div>
                        <div class="doc-info-row"><strong>รูปแบบชำระ</strong><span><asp:Label ID="lblDocumentPayment" runat="server" /></span></div>
                        <div class="doc-info-row"><strong>เครื่องขาย</strong><span><asp:Label ID="lblDocumentTerminal" runat="server" /></span></div>
                    </div>
                </div>
                <div class="doc-card">
                    <div class="doc-card-title">ข้อมูลเอกสาร / Document</div>
                    <div class="doc-card-body">
                        <div class="doc-info-row"><strong>เลขที่</strong><span><asp:Label ID="lblDocumentInvoice" runat="server" /></span></div>
                        <div class="doc-info-row"><strong>วันที่</strong><span><asp:Label ID="lblDocumentDate" runat="server" /></span></div>
                        <div class="doc-info-row"><strong>ผู้ออก</strong><span>MyPOS</span></div>
                    </div>
                </div>
            </div>
            <div class="doc-table-wrap">
                <table class="doc-table">
                    <thead><tr><th class="doc-center">ลำดับ</th><th>คำอธิบาย</th><th class="doc-num">จำนวน</th><th class="doc-num">ราคาต่อหน่วย</th><th class="doc-num">รวม</th></tr></thead>
                    <tbody><asp:Literal ID="litDocumentItems" runat="server" /></tbody>
                </table>
            </div>
            <div class="doc-lower">
                <div class="doc-remark"><strong>หมายเหตุ / Remarks</strong>เอกสารนี้ออกโดยระบบ MyPOS กรุณาตรวจสอบรายการสินค้าและยอดเงินก่อนออกจากร้าน</div>
                <div class="doc-total">
                    <div class="doc-total-row"><span>รวม / Subtotal</span><span class="doc-num"><asp:Label ID="lblDocumentGross" runat="server" /></span></div>
                    <div class="doc-total-row"><span>ส่วนลด / Discount</span><span class="doc-num"><asp:Label ID="lblDocumentDiscount" runat="server" /></span></div>
                    <div class="doc-total-row grand"><strong>ยอดสุทธิ / Grand Total</strong><strong class="doc-num"><asp:Label ID="lblDocumentNet" runat="server" /></strong></div>
                </div>
            </div>
            <div class="doc-footer">
                <div class="signature-box"><div class="signature-line">ผู้รับเงิน / Received by</div><div class="signature-date">วันที่ / Date</div></div>
                <div class="signature-box"><div class="signature-line">ผู้ตรวจสอบ / Checked by</div><div class="signature-date">วันที่ / Date</div></div>
                <div class="signature-box"><div class="signature-line">ผู้อนุมัติ / Approved by</div><div class="signature-date">วันที่ / Date</div></div>
            </div>
        </div>
        <div id="deliveryA4" class="document-a4 delivery-a4">
            <div class="doc-header">
                <div>
                    <div class="doc-title">ใบส่งของ<small>Delivery Note / Credit</small></div>
                    <div class="doc-company"><strong>MyPOS</strong>เอกสารส่งมอบสินค้าและตั้งลูกหนี้</div>
                </div>
                <div class="doc-logo">MyPOS<small>Delivery Document</small></div>
            </div>
            <div class="doc-info">
                <div class="doc-card">
                    <div class="doc-card-title">ผู้รับสินค้า / Customer</div>
                    <div class="doc-card-body">
                        <div class="doc-info-row"><strong>ลูกค้า</strong><span><asp:Label ID="lblDeliveryCustomer" runat="server" /></span></div>
                        <div class="doc-info-row"><strong>ที่อยู่/หมายเหตุ</strong><span><asp:Label ID="lblDeliveryAddress" runat="server" /></span></div>
                    </div>
                </div>
                <div class="doc-card">
                    <div class="doc-card-title">ข้อมูลเอกสาร / Document</div>
                    <div class="doc-card-body">
                        <div class="doc-info-row"><strong>เลขที่</strong><span><asp:Label ID="lblDeliveryInvoice" runat="server" /></span></div>
                        <div class="doc-info-row"><strong>วันที่</strong><span><asp:Label ID="lblDeliveryDate" runat="server" /></span></div>
                        <div class="doc-info-row"><strong>สถานะ</strong><span>เครดิต / ตั้งลูกหนี้</span></div>
                    </div>
                </div>
            </div>
            <div class="doc-table-wrap">
                <table class="doc-table">
                    <thead><tr><th class="doc-center">ลำดับ</th><th>รายการสินค้า</th><th class="doc-num">จำนวน</th><th class="doc-num">ราคาต่อหน่วย</th><th class="doc-num">รวม</th></tr></thead>
                    <tbody><asp:Literal ID="litDeliveryItems" runat="server" /></tbody>
                </table>
            </div>
            <div class="doc-lower">
                <div class="doc-remark"><strong>เงื่อนไข / Terms</strong>เอกสารนี้ใช้ยืนยันการส่งมอบสินค้า กรณีขายเครดิตจะถือเป็นยอดค้างชำระตามข้อตกลงของลูกค้า</div>
                <div class="doc-total">
                    <div class="doc-total-row grand"><strong>ยอดรวม / Total</strong><strong class="doc-num"><asp:Label ID="lblDeliveryNet" runat="server" /></strong></div>
                </div>
            </div>
            <div class="doc-footer">
                <div class="signature-box"><div class="signature-line">ผู้ส่งของ / Delivered by</div><div class="signature-date">วันที่ / Date</div></div>
                <div class="signature-box"><div class="signature-line">ผู้รับสินค้า / Received by</div><div class="signature-date">วันที่ / Date</div></div>
                <div class="signature-box"><div class="signature-line">ผู้อนุมัติ / Approved by</div><div class="signature-date">วันที่ / Date</div></div>
            </div>
        </div>
        <div class="bottom-status">
            <div>จำนวนรายการ <span><asp:Label ID="lblItemCount" runat="server" /></span></div>
            <div>จำนวนชิ้นสินค้า <span><asp:Label ID="lblQtyCount" runat="server" /></span></div>
        </div>
    </form>
    <script>
        function openProductModal() {
            document.getElementById('<%= hidProductModalOpen.ClientID %>').value = '1';
            document.getElementById('productModal').classList.add('is-open');
        }

        function submitBarcodeOnEnter(event) {
            if (event.key === 'Enter') {
                event.preventDefault();
                document.getElementById('<%= btnAddByBarcode.ClientID %>').click();
                return false;
            }
            return true;
        }

        function closeProductModal(event) {
            if (!event || event.target.id === 'productModal') {
                document.getElementById('<%= hidProductModalOpen.ClientID %>').value = '0';
                document.getElementById('productModal').classList.remove('is-open');
            }
        }

        function parseAmount(value) {
            var cleaned = String(value || '').replace(/,/g, '').trim();
            var amount = parseFloat(cleaned);
            return isNaN(amount) ? 0 : amount;
        }

        var promptPayId = 'xxxxxxxxxx';

        function setPromptPayQr(total) {
            var cleanTotal = Number(total || 0).toFixed(2);
            var qrImage = document.getElementById('promptPayQrImage');
            document.getElementById('promptPayMissing').style.display = 'none';
            qrImage.style.display = 'block';
            qrImage.src = 'https://promptpay.io/' + encodeURIComponent(promptPayId) + '/' + cleanTotal + '.png';
        }

        function openPaymentModal(paymentType) {
            var netTotal = parseAmount(document.getElementById('<%= hidNetTotal.ClientID %>').value);
            if (netTotal <= 0) {
                return;
            }

            document.getElementById('<%= hidPaymentType.ClientID %>').value = paymentType;
            var isTransfer = paymentType.indexOf('เงินโอน') === 0;
            var isCredit = paymentType === 'เครดิต';
            if (isCredit && !document.getElementById('<%= hidCustomerId.ClientID %>').value) {
                alert('ขายเครดิตต้องเลือกลูกค้าก่อน');
                return;
            }
            var modalHeader = document.getElementById('paymentModalHeader');
            modalHeader.classList.toggle('promptpay', isTransfer);
            document.getElementById('cashPaymentSection').classList.toggle('is-active', !isTransfer && !isCredit);
            document.getElementById('promptPaySection').classList.toggle('is-active', isTransfer);
            document.getElementById('creditPaymentSection').classList.toggle('is-active', isCredit);
            document.getElementById('paymentModalTitle').innerText = isTransfer ? 'ชำระด้วยเงินโอน (PromptPay)' : (isCredit ? 'ขายเครดิต / ตั้งลูกหนี้' : (paymentType === 'เงินสด' ? 'ชำระเงินสด' : paymentType));
            document.getElementById('paymentNetAmount').innerText = netTotal.toFixed(2);
            document.getElementById('promptPayNetAmount').innerText = netTotal.toFixed(2);
            document.getElementById('creditNetAmount').innerText = netTotal.toFixed(2);
            if (isTransfer) {
                setPromptPayQr(netTotal);
            }
            document.getElementById('btnPaymentConfirmClient').innerText = isTransfer ? 'โอนเงินเรียบร้อยแล้ว (บันทึก)' : (isCredit ? 'บันทึกเป็นลูกหนี้และพิมพ์' : 'ยืนยันบันทึกและพิมพ์');
            var receivedInput = document.getElementById('txtCashReceivedClient');
            receivedInput.value = paymentType === 'เงินสด' ? '' : netTotal.toFixed(2);
            receivedInput.readOnly = paymentType !== 'เงินสด';
            document.getElementById('paymentModal').classList.add('is-open');
            calculatePaymentChange();
            if (!isTransfer && !isCredit) {
                setTimeout(function () { receivedInput.focus(); }, 60);
            }
        }

        function calculatePaymentChange() {
            var netTotal = parseAmount(document.getElementById('<%= hidNetTotal.ClientID %>').value);
            var paymentType = document.getElementById('<%= hidPaymentType.ClientID %>').value;
            var received = parseAmount(document.getElementById('txtCashReceivedClient').value);
            if (paymentType !== 'เงินสด') {
                received = netTotal;
            }
            var change = Math.max(0, received - netTotal);
            document.getElementById('paymentChangeAmount').innerText = change.toFixed(2);
        }

        function closePaymentModal(event) {
            if (!event || event.target.id === 'paymentModal') {
                document.getElementById('paymentModal').classList.remove('is-open');
            }
        }

        function confirmPayment() {
            var paymentType = document.getElementById('<%= hidPaymentType.ClientID %>').value || 'เงินสด';
            var netTotal = parseAmount(document.getElementById('<%= hidNetTotal.ClientID %>').value);
            var received = paymentType === 'เงินสด' ? parseAmount(document.getElementById('txtCashReceivedClient').value) : (paymentType === 'เครดิต' ? 0 : netTotal);
            if (paymentType === 'เงินสด' && received < netTotal) {
                alert('รับเงินมาน้อยกว่ายอดชำระ');
                return;
            }
            document.getElementById('<%= hidCashReceived.ClientID %>').value = received.toFixed(2);
            closePaymentModal();
            if (typeof __doPostBack === 'function') {
                __doPostBack('<%= btnConfirmCheckout.UniqueID %>', '');
            } else {
                document.getElementById('<%= btnConfirmCheckout.ClientID %>').click();
            }
        }

        function bindPaymentButton(buttonId, paymentType) {
            var button = document.getElementById(buttonId);
            if (!button) {
                return;
            }
            button.onclick = function (event) {
                event.preventDefault();
                openPaymentModal(paymentType);
                return false;
            };
        }

        function showPrintChoice(isCredit) {
            var deliveryButton = document.getElementById('btnPrintDelivery');
            deliveryButton.style.display = isCredit ? 'block' : 'none';
            document.getElementById('printChoiceModal').classList.add('is-open');
        }

        function closePrintChoice() {
            document.getElementById('printChoiceModal').classList.remove('is-open');
        }

        function clearPrintMode() {
            document.body.classList.remove('print-80', 'print-a4', 'print-delivery');
        }

        function printDocument(type) {
            clearPrintMode();
            if (type === '80') {
                document.body.classList.add('print-80');
            } else if (type === 'delivery') {
                document.body.classList.add('print-delivery');
            } else {
                document.body.classList.add('print-a4');
            }
            closePrintChoice();
            window.setTimeout(function () {
                window.print();
            }, 150);
        }

        window.addEventListener('afterprint', clearPrintMode);

        window.addEventListener('load', function () {
            if (document.getElementById('<%= hidProductModalOpen.ClientID %>').value === '1') {
                document.getElementById('productModal').classList.add('is-open');
            }
            bindPaymentButton('<%= btnCash.ClientID %>', 'เงินสด');
            bindPaymentButton('<%= btnTransfer.ClientID %>', 'เงินโอน (PromptPay)');
            bindPaymentButton('<%= btnCredit.ClientID %>', 'เครดิต');
        });
    </script>
</body>
</html>




