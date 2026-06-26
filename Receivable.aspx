<%@ Page Language="VB" ResponseEncoding="utf-8" %>
<%@ Import Namespace="System.Data" %>
<%@ Import Namespace="System.Data.SqlClient" %>
<%@ Import Namespace="System.Globalization" %>
<%@ Import Namespace="System.Web.UI.WebControls" %>

<!DOCTYPE html>
<script runat="server">
    Protected Sub Page_Load(sender As Object, e As EventArgs)
        If Session("UserName") Is Nothing Then
            Response.Redirect("Login.aspx")
        End If

        If Not IsPostBack Then
            LoadCustomers()
            LoadReceivables(Nothing)
            LoadPayments(Nothing)
        End If
    End Sub

    Private Sub LoadCustomers(Optional keyword As String = "")
        Dim sql = "SELECT CustomerId, CustomerCode, CustomerName, Phone, PointsBalance FROM Customers WHERE IsActive = 1"
        If Not String.IsNullOrWhiteSpace(keyword) Then
            sql &= " AND (CustomerCode LIKE @Keyword OR CustomerName LIKE @Keyword OR Phone LIKE @Keyword)"
            gvCustomers.DataSource = Db.GetDataTable(sql & " ORDER BY CustomerName", New SqlParameter("@Keyword", "%" & keyword.Trim() & "%"))
        Else
            gvCustomers.DataSource = Db.GetDataTable(sql & " ORDER BY CustomerName")
        End If
        gvCustomers.DataBind()
    End Sub

    Private Sub LoadReceivables(customerId As Integer?)
        If customerId.HasValue Then
            gvReceivables.DataSource = Db.GetDataTable("SELECT ReceivableId, InvoiceNo, ReceivableDate, DueDate, OriginalAmount, PaidAmount, BalanceAmount, Status FROM CustomerReceivables WHERE CustomerId = @CustomerId AND Status IN (N'Open', N'Partial') ORDER BY ReceivableDate, ReceivableId",
                New SqlParameter("@CustomerId", customerId.Value))
        Else
            gvReceivables.DataSource = New DataTable()
        End If
        gvReceivables.DataBind()
        UpdateSelectedCustomerTotal()
    End Sub

    Private Sub LoadPayments(customerId As Integer?)
        If customerId.HasValue Then
            gvPayments.DataSource = Db.GetDataTable("SELECT TOP 30 p.PaymentDate, r.InvoiceNo, p.PaymentAmount, p.PaymentType, p.Remark FROM CustomerReceivablePayments p INNER JOIN CustomerReceivables r ON r.ReceivableId = p.ReceivableId WHERE p.CustomerId = @CustomerId ORDER BY p.PaymentDate DESC, p.PaymentId DESC",
                New SqlParameter("@CustomerId", customerId.Value))
        Else
            gvPayments.DataSource = New DataTable()
        End If
        gvPayments.DataBind()
    End Sub

    Protected Sub btnSearch_Click(sender As Object, e As EventArgs)
        LoadCustomers(txtSearch.Text)
    End Sub

    Protected Sub gvCustomers_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "SelectCustomer" Then
            Dim customerId = Convert.ToInt32(e.CommandArgument)
            Dim table = Db.GetDataTable("SELECT CustomerId, CustomerCode, CustomerName, Phone FROM Customers WHERE CustomerId = @CustomerId",
                New SqlParameter("@CustomerId", customerId))
            If table.Rows.Count = 0 Then
                ShowMessage("ไม่พบลูกค้า", True)
                Return
            End If

            Dim row = table.Rows(0)
            hidCustomerId.Value = customerId.ToString()
            hidReceivableId.Value = ""
            txtCustomerInfo.Text = Convert.ToString(row("CustomerCode")) & " - " & Convert.ToString(row("CustomerName")) & " " & Convert.ToString(row("Phone"))
            txtInvoiceNo.Text = ""
            txtBalanceAmount.Text = ""
            txtPaymentAmount.Text = ""
            LoadReceivables(customerId)
            LoadPayments(customerId)
            ShowMessage("", False)
        End If
    End Sub

    Protected Sub gvReceivables_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName = "SelectReceivable" Then
            Dim receivableId = Convert.ToInt32(e.CommandArgument)
            Dim table = Db.GetDataTable("SELECT ReceivableId, InvoiceNo, BalanceAmount FROM CustomerReceivables WHERE ReceivableId = @ReceivableId AND Status IN (N'Open', N'Partial')",
                New SqlParameter("@ReceivableId", receivableId))
            If table.Rows.Count = 0 Then
                ShowMessage("ไม่พบบิลค้างชำระ", True)
                Return
            End If

            Dim row = table.Rows(0)
            hidReceivableId.Value = receivableId.ToString()
            txtInvoiceNo.Text = Convert.ToString(row("InvoiceNo"))
            txtBalanceAmount.Text = Convert.ToDecimal(row("BalanceAmount")).ToString("N2")
            txtPaymentAmount.Text = Convert.ToDecimal(row("BalanceAmount")).ToString("N2")
            ShowMessage("", False)
        End If
    End Sub

    Protected Sub btnPay_Click(sender As Object, e As EventArgs)
        Dim customerId As Integer
        Dim receivableId As Integer
        Dim amount As Decimal

        If Not Integer.TryParse(hidCustomerId.Value, customerId) Then
            ShowMessage("กรุณาเลือกลูกค้าก่อน", True)
            Return
        End If

        If Not Integer.TryParse(hidReceivableId.Value, receivableId) Then
            ShowMessage("กรุณาเลือกบิลที่ต้องการรับชำระ", True)
            Return
        End If

        If Not Decimal.TryParse(txtPaymentAmount.Text, amount) OrElse amount <= 0D Then
            ShowMessage("ยอดชำระต้องเป็นตัวเลขมากกว่า 0", True)
            Return
        End If

        Using conn = Db.GetConnection()
            conn.Open()
            Using tran = conn.BeginTransaction()
                Try
                    Dim currentBalance As Decimal
                    Using cmd As New SqlCommand("SELECT BalanceAmount FROM CustomerReceivables WHERE ReceivableId = @ReceivableId AND CustomerId = @CustomerId AND Status IN (N'Open', N'Partial')", conn, tran)
                        cmd.Parameters.AddWithValue("@ReceivableId", receivableId)
                        cmd.Parameters.AddWithValue("@CustomerId", customerId)
                        Dim result = cmd.ExecuteScalar()
                        If result Is Nothing OrElse result Is DBNull.Value Then
                            Throw New ApplicationException("ไม่พบบิลค้างชำระ")
                        End If
                        currentBalance = Convert.ToDecimal(result)
                    End Using

                    If amount > currentBalance Then
                        Throw New ApplicationException("ยอดชำระมากกว่ายอดค้าง")
                    End If

                    Dim newBalance = currentBalance - amount
                    Dim newStatus = If(newBalance <= 0D, "Paid", "Partial")

                    Using cmd As New SqlCommand("INSERT INTO CustomerReceivablePayments(ReceivableId, CustomerId, PaymentAmount, PaymentType, Remark, CreatedBy) VALUES(@ReceivableId, @CustomerId, @PaymentAmount, @PaymentType, @Remark, @CreatedBy)", conn, tran)
                        cmd.Parameters.AddWithValue("@ReceivableId", receivableId)
                        cmd.Parameters.AddWithValue("@CustomerId", customerId)
                        cmd.Parameters.AddWithValue("@PaymentAmount", amount)
                        cmd.Parameters.AddWithValue("@PaymentType", ddlPaymentType.SelectedValue)
                        cmd.Parameters.AddWithValue("@Remark", NullIfBlank(txtRemark.Text))
                        cmd.Parameters.AddWithValue("@CreatedBy", Convert.ToString(Session("UserName")))
                        cmd.ExecuteNonQuery()
                    End Using

                    Using cmd As New SqlCommand("UPDATE CustomerReceivables SET PaidAmount = PaidAmount + @PaymentAmount, BalanceAmount = @BalanceAmount, Status = @Status, UpdatedAt = GETDATE() WHERE ReceivableId = @ReceivableId", conn, tran)
                        cmd.Parameters.AddWithValue("@PaymentAmount", amount)
                        cmd.Parameters.AddWithValue("@BalanceAmount", newBalance)
                        cmd.Parameters.AddWithValue("@Status", newStatus)
                        cmd.Parameters.AddWithValue("@ReceivableId", receivableId)
                        cmd.ExecuteNonQuery()
                    End Using

                    tran.Commit()
                    hidReceivableId.Value = ""
                    txtInvoiceNo.Text = ""
                    txtBalanceAmount.Text = ""
                    txtPaymentAmount.Text = ""
                    txtRemark.Text = ""
                    LoadReceivables(customerId)
                    LoadPayments(customerId)
                    ShowMessage("รับชำระหนี้เรียบร้อย", False)
                Catch ex As Exception
                    tran.Rollback()
                    ShowMessage("รับชำระไม่สำเร็จ: " & ex.Message, True)
                End Try
            End Using
        End Using
    End Sub

    Private Sub UpdateSelectedCustomerTotal()
        Dim customerId As Integer
        If Integer.TryParse(hidCustomerId.Value, customerId) Then
            Dim total = Db.Scalar("SELECT ISNULL(SUM(BalanceAmount), 0) FROM CustomerReceivables WHERE CustomerId = @CustomerId AND Status IN (N'Open', N'Partial')",
                New SqlParameter("@CustomerId", customerId))
            lblTotalBalance.Text = Convert.ToDecimal(total).ToString("N2")
        Else
            lblTotalBalance.Text = "0.00"
        End If
    End Sub

    Private Function NullIfBlank(value As String) As Object
        If String.IsNullOrWhiteSpace(value) Then
            Return DBNull.Value
        End If
        Return value.Trim()
    End Function

    Private Sub ShowMessage(message As String, isError As Boolean)
        lblMessage.Text = message
        lblMessage.CssClass = If(isError, "message error", "message")
    End Sub
</script>
<html>
<head runat="server">
    <meta charset="utf-8" />
    <title>MyPOS - Receivable</title>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
    <link href="https://fonts.googleapis.com/css2?family=Bebas+Neue&family=Kanit:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&family=Noto+Sans+Thai&family=Noto+Sans+Thai+Looped:wght@100;200;300;400;500;600;700;800;900&family=Noto+Serif+Thai&family=Pridi:wght@200;300;400;500;600;700&family=Sarabun:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800&family=Trirong:ital,wght@0,100;0,200;0,300;0,400;0,500;0,600;0,700;0,800;0,900;1,100;1,200;1,300;1,400;1,500;1,600;1,700;1,800;1,900&display=swap" rel="stylesheet">
    <style>
        body { font-family: "Noto Sans Thai", sans-serif; margin: 0; background: #f4f6f8; color: #111827; }
        main { max-width: 1240px; margin: 24px auto; padding: 0 16px 36px; }
        a { color: #0f6c81; font-weight: 700; }
        .panel { background: white; border: 1px solid #d8dee8; border-radius: 6px; padding: 18px; margin-top: 16px; box-shadow: 0 2px 6px rgba(15, 23, 42, 0.08); }
        .layout { display: grid; grid-template-columns: 430px minmax(0, 1fr); gap: 16px; align-items: start; }
        .search-row { display: grid; grid-template-columns: minmax(0, 1fr) 110px; gap: 8px; margin-bottom: 12px; }
        .pay-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; align-items: end; }
        label { display: block; font-weight: 800; margin-bottom: 6px; }
        input[type=text], select { width: 100%; min-height: 38px; padding: 8px 10px; border: 1px solid #b9c6d6; border-radius: 4px; box-sizing: border-box; font-size: 15px; }
        input[readonly] { background: #f8fafc; }
        .button { min-height: 38px; padding: 0 14px; border: 0; border-radius: 5px; background: #168957; color: white; font-weight: 800; cursor: pointer; }
        .button.secondary { background: #0f6c81; }
        .grid table { width: 100%; border-collapse: collapse; background: white; }
        .grid th, .grid td { padding: 9px; border: 1px solid #d8dee8; text-align: left; }
        .grid th { background: #f8fafc; font-weight: 900; }
        .grid tr:nth-child(even) td { background: #f3f4f6; }
        .num { text-align: right !important; white-space: nowrap; }
        .center { text-align: center !important; white-space: nowrap; }
        .summary { display: flex; justify-content: space-between; gap: 12px; align-items: center; padding: 12px 14px; background: #111827; color: white; border-radius: 6px; font-weight: 900; margin-bottom: 12px; }
        .summary span { color: #ffc400; font-size: 24px; }
        .message { display: block; margin-top: 10px; color: #168957; font-weight: 800; }
        .message.error { color: #dc3545; }
        @media (max-width: 980px) {
            .layout, .pay-grid, .search-row { grid-template-columns: 1fr; }
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <main>
            <a href="Default.aspx">กลับหน้าหลัก</a>
            <h1>รับชำระลูกหนี้</h1>
            <asp:HiddenField ID="hidCustomerId" runat="server" />
            <asp:HiddenField ID="hidReceivableId" runat="server" />

            <div class="layout">
                <section class="panel">
                    <h2>ค้นหาลูกค้า</h2>
                    <div class="search-row">
                        <asp:TextBox ID="txtSearch" runat="server" placeholder="รหัส ชื่อ หรือเบอร์โทร..." />
                        <asp:Button ID="btnSearch" runat="server" Text="ค้นหา" CssClass="button" OnClick="btnSearch_Click" CausesValidation="false" />
                    </div>
                    <div class="grid">
                        <asp:GridView ID="gvCustomers" runat="server" AutoGenerateColumns="False" OnRowCommand="gvCustomers_RowCommand">
                            <Columns>
                                <asp:BoundField DataField="CustomerCode" HeaderText="รหัส" />
                                <asp:BoundField DataField="CustomerName" HeaderText="ชื่อ" />
                                <asp:BoundField DataField="Phone" HeaderText="เบอร์โทร" />
                                <asp:TemplateField HeaderText="เลือก" ItemStyle-CssClass="center" HeaderStyle-CssClass="center">
                                    <ItemTemplate>
                                        <asp:Button ID="btnSelectCustomer" runat="server" Text="เลือก" CssClass="button secondary" CommandName="SelectCustomer" CommandArgument='<%# Eval("CustomerId") %>' CausesValidation="false" />
                                    </ItemTemplate>
                                </asp:TemplateField>
                            </Columns>
                            <EmptyDataTemplate>
                                <div style="padding: 14px;">ไม่พบลูกค้า</div>
                            </EmptyDataTemplate>
                        </asp:GridView>
                    </div>
                </section>

                <section>
                    <div class="panel">
                        <div class="summary">
                            <div>ยอดค้างรวม</div>
                            <span><asp:Label ID="lblTotalBalance" runat="server" Text="0.00" /></span>
                        </div>
                        <div class="pay-grid">
                            <div>
                                <label>ลูกค้า</label>
                                <asp:TextBox ID="txtCustomerInfo" runat="server" ReadOnly="true" />
                            </div>
                            <div>
                                <label>เลขที่บิล</label>
                                <asp:TextBox ID="txtInvoiceNo" runat="server" ReadOnly="true" />
                            </div>
                            <div>
                                <label>ยอดค้าง</label>
                                <asp:TextBox ID="txtBalanceAmount" runat="server" ReadOnly="true" />
                            </div>
                            <div>
                                <label>ยอดชำระ</label>
                                <asp:TextBox ID="txtPaymentAmount" runat="server" />
                            </div>
                            <div>
                                <label>รับชำระโดย</label>
                                <asp:DropDownList ID="ddlPaymentType" runat="server">
                                    <asp:ListItem Value="เงินสด" Text="เงินสด" />
                                    <asp:ListItem Value="เงินโอน" Text="เงินโอน" />
                                </asp:DropDownList>
                            </div>
                            <div style="grid-column: span 2;">
                                <label>หมายเหตุ</label>
                                <asp:TextBox ID="txtRemark" runat="server" />
                            </div>
                            <div>
                                <asp:Button ID="btnPay" runat="server" Text="รับชำระ" CssClass="button" OnClick="btnPay_Click" />
                            </div>
                        </div>
                        <asp:Label ID="lblMessage" runat="server" CssClass="message" />
                    </div>

                    <div class="panel grid">
                        <h2>บิลค้างชำระ</h2>
                        <asp:GridView ID="gvReceivables" runat="server" AutoGenerateColumns="False" OnRowCommand="gvReceivables_RowCommand">
                            <Columns>
                                <asp:BoundField DataField="InvoiceNo" HeaderText="เลขที่บิล" />
                                <asp:BoundField DataField="ReceivableDate" HeaderText="วันที่ขาย" DataFormatString="{0:dd/MM/yyyy}" />
                                <asp:BoundField DataField="DueDate" HeaderText="ครบกำหนด" DataFormatString="{0:dd/MM/yyyy}" />
                                <asp:BoundField DataField="OriginalAmount" HeaderText="ยอดบิล" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                                <asp:BoundField DataField="PaidAmount" HeaderText="ชำระแล้ว" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                                <asp:BoundField DataField="BalanceAmount" HeaderText="ค้าง" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                                <asp:BoundField DataField="Status" HeaderText="สถานะ" />
                                <asp:TemplateField HeaderText="รับชำระ" ItemStyle-CssClass="center" HeaderStyle-CssClass="center">
                                    <ItemTemplate>
                                        <asp:Button ID="btnSelectReceivable" runat="server" Text="เลือก" CssClass="button secondary" CommandName="SelectReceivable" CommandArgument='<%# Eval("ReceivableId") %>' CausesValidation="false" />
                                    </ItemTemplate>
                                </asp:TemplateField>
                            </Columns>
                            <EmptyDataTemplate>
                                <div style="padding: 14px;">ไม่มีบิลค้างชำระ</div>
                            </EmptyDataTemplate>
                        </asp:GridView>
                    </div>

                    <div class="panel grid">
                        <h2>ประวัติรับชำระ</h2>
                        <asp:GridView ID="gvPayments" runat="server" AutoGenerateColumns="False">
                            <Columns>
                                <asp:BoundField DataField="PaymentDate" HeaderText="วันที่" DataFormatString="{0:dd/MM/yyyy HH:mm}" />
                                <asp:BoundField DataField="InvoiceNo" HeaderText="เลขที่บิล" />
                                <asp:BoundField DataField="PaymentAmount" HeaderText="ยอดชำระ" DataFormatString="{0:N2}" ItemStyle-CssClass="num" HeaderStyle-CssClass="num" />
                                <asp:BoundField DataField="PaymentType" HeaderText="รูปแบบ" />
                                <asp:BoundField DataField="Remark" HeaderText="หมายเหตุ" />
                            </Columns>
                            <EmptyDataTemplate>
                                <div style="padding: 14px;">ยังไม่มีประวัติรับชำระ</div>
                            </EmptyDataTemplate>
                        </asp:GridView>
                    </div>
                </section>
            </div>
        </main>
    </form>
</body>
</html>


